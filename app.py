import streamlit as st
import pandas as pd
from PIL import Image
from io import BytesIO
import openpyxl
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Akıllı Ürün Bulucu", page_icon="🔎", layout="wide")

st.title("🔎 Akıllı Ürün Bulucu")
st.caption("Excel ürün kataloğunuzdan görsel, barkod ve malzeme numarası bulma")

st.info("Bu ilk sürüm Excel dosyalarını yükler ve tablo verilerini gösterir. Excel hücrelerine gömülü ürün görselleri ile fotoğraftan benzerlik araması bir sonraki geliştirme aşamasında eklenecek.")

files = st.file_uploader(
    "Excel dosyalarını yükleyin (.xlsx veya .xlsm)",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True
)

if files:
    for uploaded in files:
        st.divider()
        st.subheader(f"📄 {uploaded.name}")
        try:
            xls = pd.ExcelFile(uploaded)
            sheet = st.selectbox(
                "Sayfa seçin",
                xls.sheet_names,
                key=f"sheet_{uploaded.name}"
            )
            df = pd.read_excel(uploaded, sheet_name=sheet, dtype=str)
            st.write(f"Satır: {len(df)} · Sütun: {len(df.columns)}")
            st.dataframe(df.head(100), use_container_width=True)

            cols = list(df.columns)
            c1, c2 = st.columns(2)
            with c1:
                barcode_col = st.selectbox(
                    "Barkod sütunu",
                    ["— Seçin —"] + cols,
                    key=f"barcode_{uploaded.name}"
                )
            with c2:
                material_col = st.selectbox(
                    "Malzeme numarası sütunu",
                    ["— Seçin —"] + cols,
                    key=f"material_{uploaded.name}"
                )

            if barcode_col != "— Seçin —" or material_col != "— Seçin —":
                st.success("Sütun seçiminiz alındı. Sonraki sürümde görsellerle eşleştirilecek.")
        except Exception as e:
            st.error(f"Dosya okunamadı: {e}")

st.divider()
st.subheader("🖼️ Ürün fotoğrafıyla arama")
query_image = st.file_uploader(
    "Aramak istediğiniz ürünün fotoğrafını seçin",
    type=["png", "jpg", "jpeg", "webp"],
    key="query_image"
)
if query_image:
    try:
        img = Image.open(query_image)
        st.image(img, caption="Aranacak ürün", width=300)
        st.warning("Fotoğraf yüklendi. Excel görselleriyle otomatik karşılaştırma bir sonraki sürümde etkinleştirilecek.")
    except Exception:
        st.error("Görsel açılamadı.")

st.caption("Akıllı Ürün Bulucu · İlk prototip")
