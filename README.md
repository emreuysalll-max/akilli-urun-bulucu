# Akıllı Ürün Bulucu - güncelleme

## Dosyalar
- `app.py`: Güncellenmiş Streamlit uygulaması
- `requirements.txt`: Python paketleri
- `.streamlit/config.toml`: Yükleme sınırını 500 MB yapar

## GitHub / Streamlit Cloud
1. Depodaki eski `app.py` dosyasını bu paketteki `app.py` ile değiştirin.
2. `requirements.txt` dosyasını depoya ekleyin veya güncelleyin.
3. `.streamlit/config.toml` dosyasını aynı klasör yapısıyla ekleyin.
4. Streamlit Cloud uygulamasını yeniden başlatın.

## Kullanım
1. Uygulamayı açın.
2. `All liste.xlsx` dosyasını yükleyin.
3. `Kataloğu tara ve görselleri hazırla` düğmesine basın.
4. Ürün fotoğrafını yükleyip `Benzer ürünleri bul` düğmesine basın.

## Önemli teknik notlar
- Kod, 2020-2022 sayfalarında C/G; 2023-2025 sayfalarında C/H görsel konumlarını dikkate alır.
- 2023 sonrası sayfalarda barkod ve malzeme numarasının yeri değişebildiği için hücre değerlerinden otomatik seçim yapar.
- Görsel arama ilk prototipte pHash benzeri DCT imzası ve renk histogramı kullanır. Yüzde, kesin yapay zekâ güven skoru değil, sıralama amaçlı benzerlik puanıdır.
- Bazı WMF/EMF görselleri Excel kitaplığından çıkarılamayabilir. Özellikle 2025 Yaz sayfasındaki görsellerin çoğu bu nedenle eksik kalabilir.
- 298 MB civarındaki katalog, Streamlit Cloud'un bellek sınırına takılabilir. Yükleme sınırı 500 MB olarak ayarlanmıştır; bu ayar sunucunun RAM kapasitesini artırmaz. İlk tam tarama için yeterli RAM'i olan yerel bilgisayar veya daha yüksek kaynaklı barındırma gerekebilir.
