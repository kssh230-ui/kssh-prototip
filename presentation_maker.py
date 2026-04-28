# =============================================================================
# presentation_maker.py — python-pptx ile otomatik sunum oluşturma modülü
# =============================================================================

import os
from datetime import date
from io import BytesIO

import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from config import RENK_KOYU, RENK_ACIK, RENK_ALTIN, RENK_BEYAZ, RENK_METIN, OUTPUT_DIR


# =============================================================================
# Yardımcı fonksiyonlar
# =============================================================================

def _hex_rgb(hex_str: str) -> RGBColor:
    """'1B2A4A' formatındaki hex rengini RGBColor nesnesine çevirir."""
    r = int(hex_str[0:2], 16)
    g = int(hex_str[2:4], 16)
    b = int(hex_str[4:6], 16)
    return RGBColor(r, g, b)


def _arka_plan_rengi_ayarla(slayt, hex_renk: str) -> None:
    """Verilen slaytın arka plan rengini düz renk olarak ayarlar."""
    from pptx.oxml.ns import qn
    from lxml import etree

    bg = slayt.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _hex_rgb(hex_renk)


def _metin_kutusu_ekle(
    slayt,
    metin: str,
    sol: float, ust: float, genislik: float, yukseklik: float,
    font_boyutu: int = 14,
    kalin: bool = False,
    italik: bool = False,
    renk: str = RENK_METIN,
    hizalama=PP_ALIGN.LEFT,
    satirlara_bol: bool = False,
) -> None:
    """
    Slayta metin kutusu ekler. Tüm pozisyonlar inç cinsindendir.
    satirlara_bol=True ise '\n' karakterlerine göre paragraf ekler.
    """
    tf_kutu = slayt.shapes.add_textbox(
        Inches(sol), Inches(ust), Inches(genislik), Inches(yukseklik)
    )
    tf = tf_kutu.text_frame
    tf.word_wrap = True

    guvenli_metin = "" if str(metin) == "nan" else str(metin)
    satirlar = guvenli_metin.split("\n") if satirlara_bol else [guvenli_metin]

    for idx, satir in enumerate(satirlar):
        # İlk paragraf: doğrudan tf.paragraphs[0]
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = hizalama

        run = p.add_run()
        run.text = satir
        run.font.size   = Pt(font_boyutu)
        run.font.bold   = kalin
        run.font.italic = italik
        run.font.color.rgb = _hex_rgb(renk)


def _dikdortgen_ekle(slayt, sol, ust, genislik, yukseklik, dolgu_renk: str, kenar_renk: str = None) -> None:
    """Slayta dolu dikdörtgen şekli ekler."""
    from pptx.util import Inches
    sekil = slayt.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE = 1
        Inches(sol), Inches(ust), Inches(genislik), Inches(yukseklik)
    )
    sekil.fill.solid()
    sekil.fill.fore_color.rgb = _hex_rgb(dolgu_renk)

    if kenar_renk:
        sekil.line.color.rgb = _hex_rgb(kenar_renk)
        sekil.line.width = Pt(0.75)
    else:
        sekil.line.fill.background()   # Kenarsız


# =============================================================================
# Slayt 1 — Kapak
# =============================================================================

def _kapak_slayt_olustur(prs: Presentation, toplam_hata: int, hafta_etiketi: str) -> None:
    """
    İlk slaytı (kapak) oluşturur:
      - Koyu lacivert arka plan
      - Büyük başlık metni
      - Altın renkli alt bilgi şeridi
      - Toplam hata sayısı istatistiği
    """
    slayt_duzeni = prs.slide_layouts[6]  # Boş düzen
    slayt = prs.slides.add_slide(slayt_duzeni)

    # Arka plan
    _arka_plan_rengi_ayarla(slayt, RENK_KOYU)

    # Üst dekoratif şerit (altın)
    _dikdortgen_ekle(slayt, 0, 0, 10, 0.12, RENK_ALTIN)

    # Logo / Şirket adı alanı (sol üst)
    _metin_kutusu_ekle(
        slayt, "🪑 MobiQA",
        sol=0.4, ust=0.25, genislik=4, yukseklik=0.6,
        font_boyutu=18, kalin=True, renk=RENK_ALTIN,
    )

    # Ana başlık
    _metin_kutusu_ekle(
        slayt,
        "Haftalık SSH ve\nKalite Raporu",
        sol=0.5, ust=1.5, genislik=9, yukseklik=2.2,
        font_boyutu=44, kalin=True, renk=RENK_BEYAZ,
        hizalama=PP_ALIGN.CENTER, satirlara_bol=True,
    )

    # Alt bilgi şerit arka planı
    _dikdortgen_ekle(slayt, 0, 5.0, 10, 1.5, "0D1A30")

    # İstatistik — Toplam Hata
    _metin_kutusu_ekle(
        slayt, str(toplam_hata),
        sol=1.5, ust=5.1, genislik=3, yukseklik=0.9,
        font_boyutu=52, kalin=True, renk=RENK_ALTIN,
        hizalama=PP_ALIGN.CENTER,
    )
    _metin_kutusu_ekle(
        slayt, "Toplam\nHata Kaydı",
        sol=1.5, ust=5.95, genislik=3, yukseklik=0.5,
        font_boyutu=12, renk="A8BED4",
        hizalama=PP_ALIGN.CENTER, satirlara_bol=True,
    )

    # İstatistik — Hafta
    _metin_kutusu_ekle(
        slayt, hafta_etiketi,
        sol=5.5, ust=5.1, genislik=4, yukseklik=0.9,
        font_boyutu=22, kalin=True, renk=RENK_BEYAZ,
        hizalama=PP_ALIGN.CENTER,
    )
    _metin_kutusu_ekle(
        slayt, "Rapor Dönemi",
        sol=5.5, ust=5.95, genislik=4, yukseklik=0.5,
        font_boyutu=12, renk="A8BED4",
        hizalama=PP_ALIGN.CENTER,
    )

    # Alt dekoratif şerit (altın)
    _dikdortgen_ekle(slayt, 0, 7.37, 10, 0.12, RENK_ALTIN)


# =============================================================================
# Slayt 2+ — Her kayıt için ürün detay slaytı
# =============================================================================

def _detay_slayt_olustur(prs: Presentation, kayit: dict, slayt_no: int) -> None:
    """
    Her bir hata kaydı için ayrı bir slayt oluşturur:
      - Sol %55: hasar fotoğrafı (varsa)
      - Sağ %45: ürün kodu, hata kategorisi, usta notu, tarih
    """
    slayt_duzeni = prs.slide_layouts[6]  # Boş düzen
    slayt = prs.slides.add_slide(slayt_duzeni)

    # Açık arka plan
    _arka_plan_rengi_ayarla(slayt, RENK_ACIK)

    # Üst başlık şeridi (lacivert)
    _dikdortgen_ekle(slayt, 0, 0, 10, 1.0, RENK_KOYU)

    # Başlık metni
    baslik = f"#{slayt_no:02d}  |  {kayit.get('urun_kodu', '-')}  —  {kayit.get('hata_kategorisi', '-')}"
    _metin_kutusu_ekle(
        slayt, baslik,
        sol=0.2, ust=0.1, genislik=9.6, yukseklik=0.8,
        font_boyutu=18, kalin=True, renk=RENK_BEYAZ,
    )

    # ----------------------------------------------------------------
    # SOL PANEL — Fotoğraf
    # ----------------------------------------------------------------
    foto_yolu = kayit.get("fotograf_yolu", "")
    foto_alani_sol    = 0.2
    foto_alani_ust    = 1.1
    foto_alani_genislik = 5.3
    foto_alani_yukseklik = 5.8

    if foto_yolu and os.path.exists(str(foto_yolu)):
        try:
            slayt.shapes.add_picture(
                str(foto_yolu),
                Inches(foto_alani_sol), Inches(foto_alani_ust),
                Inches(foto_alani_genislik), Inches(foto_alani_yukseklik),
            )
        except Exception:
            # Fotoğraf açılamazsa yer tutucu dikdörtgen göster
            _dikdortgen_ekle(slayt, foto_alani_sol, foto_alani_ust,
                             foto_alani_genislik, foto_alani_yukseklik, "D0D8E4")
            _metin_kutusu_ekle(
                slayt, "Fotoğraf\nyüklenemedi",
                sol=foto_alani_sol + 1.5, ust=foto_alani_ust + 2.5,
                genislik=2.5, yukseklik=0.8,
                font_boyutu=13, italik=True, renk="888888",
                hizalama=PP_ALIGN.CENTER, satirlara_bol=True,
            )
    else:
        # Fotoğraf yoksa gri yer tutucu
        _dikdortgen_ekle(slayt, foto_alani_sol, foto_alani_ust,
                         foto_alani_genislik, foto_alani_yukseklik, "D0D8E4")
        _metin_kutusu_ekle(
            slayt, "📷\nFotoğraf\nyüklenmedi",
            sol=foto_alani_sol + 1.5, ust=foto_alani_ust + 2.2,
            genislik=2.5, yukseklik=1.2,
            font_boyutu=14, italik=True, renk="888888",
            hizalama=PP_ALIGN.CENTER, satirlara_bol=True,
        )

    # ----------------------------------------------------------------
    # SAĞ PANEL — Bilgi kartları
    # ----------------------------------------------------------------
    sag_sol  = 5.8
    kart_gen = 3.9

    # Ürün Kodu kartı
    _dikdortgen_ekle(slayt, sag_sol, 1.1, kart_gen, 1.1, RENK_KOYU)
    _metin_kutusu_ekle(
        slayt, "ÜRÜN KODU",
        sol=sag_sol + 0.15, ust=1.15, genislik=kart_gen - 0.2, yukseklik=0.3,
        font_boyutu=9, kalin=True, renk=RENK_ALTIN,
    )
    _metin_kutusu_ekle(
        slayt, kayit.get("urun_kodu", "—"),
        sol=sag_sol + 0.15, ust=1.45, genislik=kart_gen - 0.2, yukseklik=0.65,
        font_boyutu=22, kalin=True, renk=RENK_BEYAZ,
    )

    # Hata Kategorisi kartı
    _dikdortgen_ekle(slayt, sag_sol, 2.3, kart_gen, 1.1, "2A3F6B")
    _metin_kutusu_ekle(
        slayt, "HATA KATEGORİSİ",
        sol=sag_sol + 0.15, ust=2.35, genislik=kart_gen - 0.2, yukseklik=0.3,
        font_boyutu=9, kalin=True, renk=RENK_ALTIN,
    )
    _metin_kutusu_ekle(
        slayt, kayit.get("hata_kategorisi", "—"),
        sol=sag_sol + 0.15, ust=2.65, genislik=kart_gen - 0.2, yukseklik=0.65,
        font_boyutu=18, kalin=True, renk=RENK_BEYAZ,
    )

    # Tarih kartı
    _dikdortgen_ekle(slayt, sag_sol, 3.5, kart_gen, 0.75, "EAF0FB")
    _metin_kutusu_ekle(
        slayt, "TARİH",
        sol=sag_sol + 0.15, ust=3.55, genislik=kart_gen - 0.2, yukseklik=0.28,
        font_boyutu=9, kalin=True, renk="5A6E8C",
    )
    _metin_kutusu_ekle(
        slayt, str(kayit.get("tarih", "—")),
        sol=sag_sol + 0.15, ust=3.82, genislik=kart_gen - 0.2, yukseklik=0.38,
        font_boyutu=14, renk=RENK_METIN,
    )

    # Usta Notu (serbest alan)
    _dikdortgen_ekle(slayt, sag_sol, 4.35, kart_gen, 2.55, RENK_BEYAZ, "C9A84C")
    _metin_kutusu_ekle(
        slayt, "USTA NOTU",
        sol=sag_sol + 0.15, ust=4.4, genislik=kart_gen - 0.2, yukseklik=0.3,
        font_boyutu=9, kalin=True, renk=RENK_ALTIN,
    )
    not_metni = kayit.get("usta_notu", "Not girilmedi.") or "Not girilmedi."
    _metin_kutusu_ekle(
        slayt, not_metni,
        sol=sag_sol + 0.15, ust=4.72, genislik=kart_gen - 0.3, yukseklik=2.05,
        font_boyutu=12, renk=RENK_METIN, italik=True, satirlara_bol=True,
    )

    # Alt ince şerit
    _dikdortgen_ekle(slayt, 0, 7.37, 10, 0.12, RENK_ALTIN)


# =============================================================================
# Ana fonksiyon — Sunumu oluştur ve BytesIO olarak döndür
# =============================================================================

def sunum_olustur(df: pd.DataFrame) -> BytesIO:
    """
    Verilen DataFrame'den tam bir PowerPoint sunumu oluşturur.

    Parametreler:
        df (pd.DataFrame): veriler.csv içeriği

    Döndürür:
        BytesIO: Sunum verisini taşıyan bellek tamponu
                 (Streamlit download_button ile doğrudan kullanılabilir)
    """
    prs = Presentation()

    # Slayt boyutu — 16:9 Geniş Ekran (33.867 cm x 19.05 cm)
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    # --- Kapak slaytı ---
    toplam_hata   = len(df)
    bugun         = date.today()
    hafta_no      = bugun.isocalendar()[1]
    hafta_etiketi = f"{bugun.year} — Hafta {hafta_no}"

    _kapak_slayt_olustur(prs, toplam_hata, hafta_etiketi)

    # --- Her kayıt için detay slaytı ---
    for sira, (_, satir) in enumerate(df.iterrows(), start=1):
        _detay_slayt_olustur(prs, satir.to_dict(), sira)

    # --- Sunumu BytesIO nesnesine kaydet ---
    tampon = BytesIO()
    prs.save(tampon)
    tampon.seek(0)

    return tampon
