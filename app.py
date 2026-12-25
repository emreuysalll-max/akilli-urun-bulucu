import streamlit as st
import openpyxl
from PIL import Image, ImageOps
from io import BytesIO
from pathlib import Path
import tempfile
import hashlib
import math
import numpy as np

st.set_page_config(page_title="Akıllı Ürün Bulucu", page_icon="🔎", layout="wide")
st.title("🔎 Akıllı Ürün Bulucu")
st.caption("Excel kataloğunuzdaki ürün fotoğraflarını barkod ve malzeme numarasıyla eşleştirerek görsel arama yapın.")

# ---------------------------------------------------------------------
# Görsel özellikleri: NumPy + Pillow ile ek model indirmeden benzerlik.
# pHash benzeri DCT imzası ve renk histogramı birlikte kullanılır.
# ---------------------------------------------------------------------
_DCT_CACHE = {}

def dct_matrix(n=32):
    if n not in _DCT_CACHE:
        x = np.arange(n)
        k = x.reshape((n, 1))
        mat = np.cos((math.pi / n) * (x + 0.5) * k)
        mat[0, :] *= math.sqrt(1 / n)
        mat[1:, :] *= math.sqrt(2 / n)
        _DCT_CACHE[n] = mat
    return _DCT_CACHE[n]

def image_features(image):
    image = ImageOps.exif_transpose(image).convert("RGB")
    image.thumbnail((256, 256))
    gray = ImageOps.grayscale(image).resize((32, 32))
    pixels = np.asarray(gray, dtype=np.float32)
    dct = dct_matrix(32) @ pixels @ dct_matrix(32).T
    low = dct[:8, :8].flatten()
    median = np.median(low[1:])
    bits = low > median
    phash = 0
    for bit in bits:
        phash = (phash << 1) | int(bit)

    # RGB histogramı; her kanal 8 bölmeye ayrılır.
    arr = np.asarray(image, dtype=np.uint8)
    hist_parts = []
    for channel in range(3):
        hist, _ = np.histogram(arr[:, :, channel], bins=8, range=(0, 256))
        hist_parts.append(hist.astype(np.float32))
    hist = np.concatenate(hist_parts)
    hist /= max(float(hist.sum()), 1.0)
    return phash, hist

def feature_similarity(a, b):
    hash_a, hist_a = a
    hash_b, hist_b = b
    distance = (hash_a ^ hash_b).bit_count()
    hash_score = 1.0 - distance / 64.0
    color_score = float(np.sqrt(hist_a * hist_b).sum())
    return max(0.0, min(1.0, 0.55 * hash_score + 0.45 * color_score))

def clean_value(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def is_barcode(value):
    s = clean_value(value).replace(" ", "")
    return s.isdigit() and len(s) in (8, 12, 13, 14)

def choose_barcode_and_material(ws, row, first_col, second_col):
    """Yeni kataloglarda barkod ve malzeme sütunlarının sırası değişebiliyor."""
    v1 = ws.cell(row, first_col).value
    v2 = ws.cell(row, second_col).value
    s1, s2 = clean_value(v1), clean_value(v2)

    b1, b2 = is_barcode(v1), is_barcode(v2)
    if b1 and not b2:
        return s1, s2
    if b2 and not b1:
        return s2, s1
    if b1 and b2:
        # EAN-13/14 genellikle barkoddur; eşitlikte 13/14 haneyi tercih et.
        score1 = 2 if len(s1) in (13, 14) else 1
        score2 = 2 if len(s2) in (13, 14) else 1
        return (s1, s2) if score1 >= score2 else (s2, s1)
    # Tanınan bir barkod yoksa boş olmayan ilk alanı barkod adayı yap.
    if s1:
        return s1, s2
    return s2, s1

def sheet_layout(sheet_name):
    try:
        year = int("".join(ch for ch in sheet_name if ch.isdigit())[:4])
    except Exception:
        year = 0
    if year and year <= 2022:
        return "old"
    return "new"

def extract_catalog(uploaded_file, progress_callback=None):
    """Excel resimlerini anchor satırına göre ürün bilgileriyle eşleştirir."""
    suffix = Path(uploaded_file.name).suffix.lower()
    records = []
    errors = []
    image_count = 0
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(uploaded_file.getbuffer())
            temp_path = tmp.name
        try:
            keep_vba = suffix == ".xlsm"
            wb = openpyxl.load_workbook(
                temp_path, data_only=True, read_only=False, keep_vba=keep_vba
            )
            total_images = sum(len(getattr(ws, "_images", [])) for ws in wb.worksheets)
            done = 0

            for ws in wb.worksheets:
                layout = sheet_layout(ws.title)
                for xl_image in getattr(ws, "_images", []):
                    done += 1
                    if progress_callback and total_images:
                        progress_callback(min(done / total_images, 1.0))

                    anchor = getattr(xl_image, "anchor", None)
                    if not hasattr(anchor, "_from"):
                        continue
                    row = anchor._from.row + 1
                    image_col = anchor._from.col + 1

                    # Dekoratif/başlık görsellerini atla; ürün fotoğrafları bu sütunlarda.
                    if layout == "old":
                        if image_col == 3:
                            barcode = clean_value(ws.cell(row, 1).value)
                            material = ""
                            color = clean_value(ws.cell(row, 2).value)
                        elif image_col == 7:
                            barcode = clean_value(ws.cell(row, 5).value)
                            material = ""
                            color = clean_value(ws.cell(row, 6).value)
                        else:
                            continue
                    else:
                        if image_col == 3:
                            barcode, material = choose_barcode_and_material(ws, row, 1, 2)
                            color = clean_value(ws.cell(row, 4).value)
                        elif image_col == 8:
                            barcode, material = choose_barcode_and_material(ws, row, 6, 7)
                            color = clean_value(ws.cell(row, 9).value)
                        else:
                            continue

                    if not barcode and not material:
                        continue

                    try:
                        raw = xl_image._data()
                        with Image.open(BytesIO(raw)) as opened:
                            img = ImageOps.exif_transpose(opened).convert("RGB")
                            img.thumbnail((220, 220))
                            features = image_features(img)
                            preview = BytesIO()
                            img.save(preview, format="JPEG", quality=82, optimize=True)
                            preview_bytes = preview.getvalue()
                    except Exception as exc:
                        errors.append(f"{ws.title} / satır {row}: görsel okunamadı ({exc})")
                        continue

                    # Ürün üst bilgileri: desen, mal grubu, ebat, kalite ve fiyat.
                    header_values = {}
                    for label_row, label, value_col in [
                        (1, "Desen", 2 if image_col in (3, 7) else (2 if image_col == 3 else 7)),
                        (2, "Mal grubu", 2 if image_col in (3, 7) else (2 if image_col == 3 else 7)),
                        (3, "Ebat", 2 if image_col in (3, 7) else (2 if image_col == 3 else 7)),
                        (4, "Kalite", 2 if image_col in (3, 7) else (2 if image_col == 3 else 7)),
                        (5, "Fiyat", 2 if image_col in (3, 7) else (2 if image_col == 3 else 7)),
                    ]:
                        try:
                            header_values[label] = clean_value(ws.cell(label_row, value_col).value)
                        except Exception:
                            pass

                    records.append({
                        "sheet": ws.title,
                        "row": row,
                        "barcode": barcode,
                        "material": material,
                        "color": color,
                        "features": features,
                        "preview": preview_bytes,
                        "pattern": clean_value(ws.cell(1, 2 if image_col in (3, 7) else (7 if image_col == 8 else 2)).value),
                    })
                    image_count += 1
            wb.close()
        finally:
            Path(temp_path).unlink(missing_ok=True)
    except Exception as exc:
        raise RuntimeError(f"Excel dosyası okunamadı: {exc}") from exc

    return records, image_count, errors

def file_fingerprint(uploaded_file):
    view = uploaded_file.getbuffer()
    return hashlib.sha256(view).hexdigest()

# ---------------------------------------------------------------------
# Excel yükleme ve katalog hazırlama
# ---------------------------------------------------------------------
with st.expander("📘 Nasıl kullanılır?", expanded=False):
    st.markdown(
        "1. Excel kataloğunuzu yükleyin ve **Kataloğu tara** düğmesine basın.  \n"
        "2. Sistem, sayfalardaki ürün fotoğraflarını satırdaki barkod/malzeme bilgileriyle eşleştirir.  \n"
        "3. Aramak istediğiniz ürün fotoğrafını yükleyin.  \n"
        "4. En benzer ürünler puanlarına göre listelenir."
    )

excel_files = st.file_uploader(
    "Excel ürün kataloğunu yükleyin (.xlsx veya .xlsm)",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True,
    help="Büyük dosyalar için Streamlit yükleme sınırı .streamlit/config.toml içinde artırılmalıdır."
)

if excel_files:
    if st.button("🔍 Kataloğu tara ve görselleri hazırla", type="primary"):
        all_records = []
        all_errors = []
        total_seen = 0
        progress = st.progress(0.0, text="Excel dosyaları hazırlanıyor...")
        status = st.empty()
        for file_index, uploaded in enumerate(excel_files):
            status.write(f"İşleniyor: **{uploaded.name}**")
            try:
                records, seen, errors = extract_catalog(
                    uploaded,
                    progress_callback=lambda p, i=file_index: progress.progress(
                        min((i + p) / len(excel_files), 1.0),
                        text=f"{uploaded.name}: ürün görselleri çıkarılıyor..."
                    )
                )
                all_records.extend(records)
                total_seen += seen
                all_errors.extend(errors)
            except Exception as exc:
                st.error(f"{uploaded.name}: {exc}")
        st.session_state["product_catalog"] = all_records
        st.session_state["catalog_errors"] = all_errors
        st.session_state["catalog_files"] = [f.name for f in excel_files]
        progress.progress(1.0, text="Tarama tamamlandı.")
        status.empty()
        st.success(f"Tarama tamamlandı: {len(all_records):,} ürün görseli eşleştirildi.")
        if total_seen > len(all_records):
            st.warning(f"{total_seen - len(all_records):,} görsel ürün satırıyla eşleştirilemedi veya okunamadı.")

catalog = st.session_state.get("product_catalog", [])
if catalog:
    st.divider()
    st.subheader("📚 Hazır ürün kataloğu")
    c1, c2, c3 = st.columns(3)
    c1.metric("Eşleştirilen ürün görseli", f"{len(catalog):,}")
    c2.metric("Excel sayfası", len(set(x["sheet"] for x in catalog)))
    c3.metric("Kaynak dosya", len(st.session_state.get("catalog_files", [])))

    with st.expander("Katalogdan örnek kayıtları görüntüle"):
        for item in catalog[:8]:
            left, right = st.columns([1, 3])
            with left:
                st.image(item["preview"], width=110)
            with right:
                st.write(
                    f"**Barkod:** {item['barcode'] or '—'}  \n"
                    f"**Malzeme no:** {item['material'] or '—'}  \n"
                    f"**Renk:** {item['color'] or '—'}  \n"
                    f"**Sayfa / satır:** {item['sheet']} / {item['row']}"
                )

    st.divider()
    st.subheader("🖼️ Ürün fotoğrafıyla arama")
    query_file = st.file_uploader(
        "Aramak istediğiniz ürünün fotoğrafını seçin",
        type=["png", "jpg", "jpeg", "webp"],
        key="query_image"
    )
    if query_file:
        try:
            query_img = Image.open(query_file)
            query_img = ImageOps.exif_transpose(query_img).convert("RGB")
            st.image(query_img, caption="Aranacak ürün", width=240)
            query_features = image_features(query_img)
            max_results = st.slider("Gösterilecek sonuç sayısı", 5, 30, 10)
            min_score = st.slider("Minimum benzerlik (%)", 0, 95, 20, 5)

            if st.button("✨ Benzer ürünleri bul", type="primary"):
                scored = []
                search_progress = st.progress(0.0, text="Ürün fotoğrafları karşılaştırılıyor...")
                for idx, item in enumerate(catalog):
                    score = feature_similarity(query_features, item["features"])
                    if score * 100 >= min_score:
                        scored.append((score, item))
                    if idx % 100 == 0 or idx == len(catalog) - 1:
                        search_progress.progress((idx + 1) / len(catalog))
                search_progress.empty()
                scored.sort(key=lambda x: x[0], reverse=True)
                st.session_state["last_search_results"] = scored[:max_results]
                st.session_state["last_search_total"] = len(scored)

            results = st.session_state.get("last_search_results")
            if results is not None:
                st.write(f"**{st.session_state.get('last_search_total', len(results)):,}** olası eşleşme bulundu. En iyi {len(results)} sonuç:")
                if not results:
                    st.warning("Bu eşik üzerinde eşleşme bulunamadı. Minimum benzerlik oranını düşürmeyi deneyin.")
                cols = st.columns(2)
                for index, (score, item) in enumerate(results):
                    with cols[index % 2]:
                        st.image(item["preview"], use_container_width=True)
                        st.markdown(f"**Benzerlik: %{score * 100:.1f}**")
                        st.write(
                            f"**Barkod:** {item['barcode'] or '—'}  \n"
                            f"**Malzeme no:** {item['material'] or '—'}  \n"
                            f"**Renk:** {item['color'] or '—'}  \n"
                            f"**Katalog:** {item['sheet']} · Satır {item['row']}"
                        )
                        st.divider()
        except Exception as exc:
            st.error(f"Fotoğraf işlenemedi: {exc}")
else:
    st.info("Başlamak için yukarıdan Excel kataloğunuzu yükleyip **Kataloğu tara** düğmesine basın.")

errors = st.session_state.get("catalog_errors", [])
if errors:
    with st.expander(f"⚠️ Okunamayan görseller ({len(errors)})"):
        st.write("Bazı Excel görsel biçimleri (ör. WMF) Pillow/openpyxl tarafından okunamayabilir.")
        for error in errors[:100]:
            st.write(f"- {error}")

st.caption("Akıllı Ürün Bulucu · Görsel benzerlik prototipi")
