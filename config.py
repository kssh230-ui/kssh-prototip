# =============================================================================
# config.py — Uygulama genelinde kullanılan sabit değerler
# =============================================================================

import os

# -----------------------------------------------------------------------------
# Klasör yolları
# -----------------------------------------------------------------------------
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
UPLOADS_DIR = os.path.join(BASE_DIR, "uploads")   # Fotoğrafların kaydedileceği klasör
OUTPUT_DIR  = os.path.join(BASE_DIR, "output")    # Oluşturulan .pptx dosyalarının klasörü
CSV_PATH    = os.path.join(BASE_DIR, "veriler.csv")  # Ana veri dosyası

# Klasörler yoksa oluştur
os.makedirs(UPLOADS_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR,  exist_ok=True)

# -----------------------------------------------------------------------------
# Ürün kodları  (171 adet olacak; şimdilik örnek veriler)
# -----------------------------------------------------------------------------
URUN_KODLARI = [
    "Angelic",
    "Angelic Dark",
    "Armin",
    "Bohemia",
    "Calina",
    "Capy",
    "Grıd",
    "Hardy",
    "Juno",
    "Lidya",
    "Lime",
    "Lionte",
    "Lovisa",
    "Lucenta",
    "Maren",
    "Martha",
    "Natural",
    "Noira",
    "Piena",
    "Redoro",
    "Senta",
    "Soho",
    "Vanensi",
    "Viena",
]

# -----------------------------------------------------------------------------
# Hata kategorileri
# -----------------------------------------------------------------------------
HATA_KATEGORILERI = [
    "Ahşap Tabla Çizik",
    "Ahşap Tabla Kırık",
    "Ambalaj İçinde Kırık",
    "Ambalaj İçinde Eksik Parça",
    "Aksesuar Arızası",
    "Kesim Kırığı",
    "Ahşap İskelette Delik Hata",
    "Ambalaj İçinde Yanlış Parça",
    "Kenar Bantlama Hatası",
    "Aksesuar Arızası Sonucu Hasar",
]

# -----------------------------------------------------------------------------
# CSV sütun adları
# -----------------------------------------------------------------------------
CSV_SUTUNLAR = ["tarih", "urun_kodu", "hata_kategorisi", "usta_notu", "fotograf_yolu"]

# -----------------------------------------------------------------------------
# Sunum renk paleti  (Koyu lacivert + beyaz + altın)
# -----------------------------------------------------------------------------
RENK_KOYU   = "1B2A4A"   # Arka plan / başlık bloğu
RENK_ACIK   = "F0F4FA"   # İçerik arka planı
RENK_ALTIN  = "C9A84C"   # Vurgu rengi
RENK_BEYAZ  = "FFFFFF"
RENK_METIN  = "1B2A4A"   # Koyu metin
