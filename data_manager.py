# =============================================================================
# data_manager.py — CSV okuma/yazma ve fotoğraf kaydetme işlemleri
# =============================================================================

import os
import uuid
import pandas as pd
from datetime import date
from PIL import Image

from config import CSV_PATH, CSV_SUTUNLAR, UPLOADS_DIR


# -----------------------------------------------------------------------------
# Yeni bir hata kaydı CSV'ye ekler
# -----------------------------------------------------------------------------
def kaydi_kaydet(urun_kodu: str, hata_kategorisi: str, usta_notu: str, fotograf_yolu: str) -> None:
    """
    Verilen bilgileri CSV dosyasına yeni bir satır olarak ekler.
    Dosya yoksa başlık satırıyla birlikte oluşturur.
    """
    yeni_satir = {
        "tarih"           : date.today().isoformat(),
        "urun_kodu"       : urun_kodu,
        "hata_kategorisi" : hata_kategorisi,
        "usta_notu"       : usta_notu,
        "fotograf_yolu"   : fotograf_yolu,
    }

    # Mevcut CSV varsa oku, yoksa boş DataFrame oluştur
    if os.path.exists(CSV_PATH):
        df = pd.read_csv(CSV_PATH)
    else:
        df = pd.DataFrame(columns=CSV_SUTUNLAR)

    # Yeni satırı ekle ve kaydet
    yeni_df = pd.concat([df, pd.DataFrame([yeni_satir])], ignore_index=True)
    yeni_df.to_csv(CSV_PATH, index=False)


# -----------------------------------------------------------------------------
# Tüm kayıtları DataFrame olarak döndürür
# -----------------------------------------------------------------------------
def kayitlari_yukle() -> pd.DataFrame:
    """
    veriler.csv dosyasını okur ve döndürür.
    Dosya yoksa ya da boşsa boş bir DataFrame döndürür.
    """
    if not os.path.exists(CSV_PATH):
        return pd.DataFrame(columns=CSV_SUTUNLAR)

    df = pd.read_csv(CSV_PATH)
    if df.empty:
        return pd.DataFrame(columns=CSV_SUTUNLAR)

    return df


# -----------------------------------------------------------------------------
# Yüklenen fotoğrafı /uploads klasörüne kaydeder
# -----------------------------------------------------------------------------
def fotografi_kaydet(yuklenen_dosya, urun_kodu: str) -> str:
    """
    Streamlit'in UploadedFile nesnesini alır,
    benzersiz bir isimle /uploads klasörüne kaydeder.
    Kaydedilen dosyanın tam yolunu döndürür.
    """
    # Dosya uzantısını al (.jpg veya .png)
    uzanti = os.path.splitext(yuklenen_dosya.name)[-1].lower()

    # Benzersiz dosya adı oluştur: UrunKodu_UUID.jpg
    benzersiz_id  = uuid.uuid4().hex[:8]          # 8 karakterlik kısa UUID
    dosya_adi     = f"{urun_kodu}_{date.today().isoformat()}_{benzersiz_id}{uzanti}"
    hedef_yol     = os.path.join(UPLOADS_DIR, dosya_adi)

    # Pillow ile aç ve kaydet (format tutarlılığı için)
    img = Image.open(yuklenen_dosya)
    img.save(hedef_yol)

    return hedef_yol


# -----------------------------------------------------------------------------
# Bu haftanın kayıtlarını filtrele (isteğe bağlı kullanım)
# -----------------------------------------------------------------------------
def bu_haftanin_kayitlari() -> pd.DataFrame:
    """
    Tüm kayıtlar içinden yalnızca bu ISO haftasına ait olanları döndürür.
    """
    df = kayitlari_yukle()
    if df.empty:
        return df

    df["tarih"] = pd.to_datetime(df["tarih"])
    bugun       = pd.Timestamp.today()
    hafta_basi  = bugun - pd.Timedelta(days=bugun.dayofweek)   # Pazartesi
    hafta_sonu  = hafta_basi + pd.Timedelta(days=6)             # Pazar

    return df[(df["tarih"] >= hafta_basi) & (df["tarih"] <= hafta_sonu)].reset_index(drop=True)
