# 🪑 MobiQA — Mobilya Fabrikası Kalite Takip & SSH Raporlama Sistemi

## Klasör Yapısı

```
mobilya_kalite_app/
│
├── app.py                  # Ana Streamlit arayüzü
├── presentation_maker.py   # PowerPoint oluşturma modülü
├── data_manager.py         # Veri kaydetme/okuma işlemleri
├── config.py               # Sabit değerler ve konfigürasyon
├── requirements.txt        # Gerekli kütüphaneler
├── README.md               # Bu dosya
│
├── uploads/                # Yüklenen fotoğraflar (otomatik oluşur)
├── output/                 # Oluşturulan .pptx dosyaları (otomatik oluşur)
└── veriler.csv             # Hata kayıtları (otomatik oluşur)
```

## Kurulum

```bash
# 1. Sanal ortam oluştur (önerilir)
python -m venv venv
source venv/bin/activate        # Linux/Mac
venv\Scripts\activate           # Windows

# 2. Bağımlılıkları yükle
pip install -r requirements.txt

# 3. Uygulamayı başlat
streamlit run app.py
```

Tek satır kurulum:
```bash
pip install streamlit pandas python-pptx Pillow openpyxl lxml
```

## Özellikler

- **Hata Kaydı Formu**: Tarih, ürün kodu, hata kategorisi, not ve fotoğraf
- **Otomatik Fotoğraf Adlandırma**: `UrunKodu_Tarih_UUID.jpg` formatı
- **Kayıt Görüntüleme**: Filtreleme, istatistikler ve CSV indirme
- **PowerPoint Otomasyonu**: Tek tuşla kurumsal sunum oluşturma
- **Kapak Slaytı**: Toplam hata sayısı ve hafta bilgisi
- **Detay Slaytları**: Sol fotoğraf + sağ bilgi kartları düzeni

## 171 Ürün Kodu Eklemek

`config.py` dosyasındaki `URUN_KODLARI` listesini genişletin:

```python
URUN_KODLARI = [
    "Noira", "Model_X", "Model_Y",
    # ... 171 kodu buraya ekleyin
]
```
