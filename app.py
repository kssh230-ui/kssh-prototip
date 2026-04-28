# =============================================================================
# app.py — Mobilya Fabrikası Kalite Takip & Raporlama Uygulaması
#           Streamlit tabanlı ana arayüz dosyası
#
# Çalıştırmak için:  streamlit run app.py
# =============================================================================

import os
from datetime import date

import pandas as pd
import streamlit as st

from config import URUN_KODLARI, HATA_KATEGORILERI, CSV_PATH
from data_manager import kaydi_kaydet, kayitlari_yukle, fotografi_kaydet
from presentation_maker import sunum_olustur


# =============================================================================
# Sayfa konfigürasyonu (en üstte olmalı)
# =============================================================================
st.set_page_config(
    page_title  = "KSSH — Kalite Takip",
    page_icon   = "🦋",
    layout      = "wide",
    initial_sidebar_state = "expanded",
)


# =============================================================================
# Genel CSS — Mobil uyumlu sade görünüm
# =============================================================================
st.markdown("""
<style>
    /* Ana arka plan */
    .stApp { background-color: #F0F4FA; }

    /* Başlık alanı */
    .baslik-kutu {
        background: linear-gradient(135deg, #A50021 60%, #7A0018);
        color: white;
        padding: 1.2rem 1.5rem;
        border-radius: 10px;
        margin-bottom: 1.5rem;
    }
    .baslik-kutu h1 { color: #C9A84C; margin: 0; font-size: 1.8rem; }
    .baslik-kutu p  { color: #A8BED4; margin: 0.2rem 0 0 0; font-size: 0.9rem; }

    /* Kart görünümü */
    .bilgi-karti {
        background: white;
        border-radius: 8px;
        padding: 1rem;
        border-left: 4px solid #C9A84C;
        margin: 0.5rem 0;
        box-shadow: 0 2px 6px rgba(0,0,0,0.08);
    }

    /* Buton renkleri */
    .stButton > button {
        background-color: #1B2A4A;
        color: white;
        border: none;
        border-radius: 6px;
        font-weight: 600;
        transition: background 0.2s;
    }
    .stButton > button:hover {
        background-color: #2A3F6B;
    }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background: #1B2A4A;
    }
    section[data-testid="stSidebar"] * {
        color: #ECEFF4 !important;
    }
    section[data-testid="stSidebar"] .stSelectbox label,
    section[data-testid="stSidebar"] .stMetric label {
        color: #A8BED4 !important;
    }/* Yan Menüyü Kırmızı Yapar */
    [data-testid="stSidebar"] {
        background-color: #A50021 !important;
    }
    
    /* Yan Menüdeki Yazıları Beyaz Yapar */
    [data-testid="stSidebar"] * {
        color: white !important;
    }

    /* Tüm Butonları Kırmızı Yapar */
    .stButton > button {
        background-color: #A50021 !important;
        color: white !important;
        border: 1px solid #7a0018 !important;
    }
</style>
""", unsafe_allow_html=True)


# =============================================================================
# Sidebar — Yönetici paneli
# =============================================================================
with st.sidebar:
    st.markdown("## 🛠️ Yönetici Paneli")
    st.markdown("---")

    # Mevcut kayıt sayısı
    df_mevcut = kayitlari_yukle()
    st.metric("📋 Toplam Kayıt", len(df_mevcut))

    st.markdown("---")
    st.markdown("### 📊 Haftalık Sunum")
    st.markdown("Tüm kayıtları PowerPoint formatında indirin.")

    if st.button("📥 Haftalık Sunumu Hazırla", use_container_width=True):
        if df_mevcut.empty:
            st.warning("⚠️ Henüz hiç kayıt bulunmuyor. Sunum oluşturulamaz.")
        else:
            with st.spinner("Sunum hazırlanıyor..."):
                try:
                    pptx_tampon = sunum_olustur(df_mevcut)
                    dosya_adi   = f"SSH_Kalite_Raporu_{date.today().isoformat()}.pptx"

                    st.download_button(
                        label      = "⬇️ Sunumu İndir (.pptx)",
                        data       = pptx_tampon,
                        file_name  = dosya_adi,
                        mime       = "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width = True,
                    )
                    st.success(f"✅ Sunum hazır! {len(df_mevcut)} kayıt işlendi.")
                except Exception as e:
                    st.error(f"❌ Sunum oluşturulurken hata: {e}")

    st.markdown("---")
    st.markdown("### 🗑️ Veri Yönetimi")

# Yeni Akıllı Silme Sistemi
if os.path.exists(CSV_PATH):
    df_silme = pd.read_csv(CSV_PATH)
    if not df_silme.empty:
        st.write("Silmek istediğiniz spesifik kayıtları aşağıdan seçebilirsiniz:")
        
        # Ustaya kayıtları listele (Tarih - Ürün - Hata şeklinde)
        secilen_indexler = st.multiselect("Silinecek Kayıtlar:", options=df_silme.index, format_func=lambda x: f"Satır {x+1} -> {df_silme.iloc[x, 0]} | {df_silme.iloc[x, 1]} | {df_silme.iloc[x, 2]}")
        
        # Seçilileri Sil ve Tümünü Sil butonlarını yan yana şık bir şekilde dizelim
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("❌ Seçilileri Sil", use_container_width=True):
                if len(secilen_indexler) > 0:
                    df_silme = df_silme.drop(secilen_indexler)
                    df_silme.to_csv(CSV_PATH, index=False)
                    st.success(f"{len(secilen_indexler)} adet kayıt imha edildi!")
                    st.rerun()
                else:
                    st.warning("Önce yukarıdan silinecek bir kayıt seçin.")
                    
        with col2:
            if st.button("🚫 Tüm Verileri Sıfırla", use_container_width=True):
                os.remove(CSV_PATH)
                st.success("Tüm veritabanı sıfırlandı!")
                st.rerun()
    else:
        st.info("Sistemde silinecek veri bulunmuyor.")
else:
    st.info("Henüz veri tabanı oluşturulmamış.")


# =============================================================================
# Ana içerik — Sekmeler
# =============================================================================
st.markdown("""
<div class="baslik-kutu">
    <h1>🦋KSSH</h1>
    <p>Mobilya Fabrikası Kalite Takip & SSH Raporlama Sistemi</p>
</div>
""", unsafe_allow_html=True)

sekme_giris, sekme_kayitlar = st.tabs(["➕ Hata Kaydı Gir", "📋 Mevcut Kayıtlar"])


# =============================================================================
# SEKME 1 — Hata Kaydı Giriş Formu
# =============================================================================
with sekme_giris:
    st.markdown("### Yeni Hata Kaydı Oluştur")
    st.markdown("Aşağıdaki alanları doldurarak hata kaydını sisteme ekleyin.")

    # Form — Streamlit'in st.form bileşeni, kaydet butonuna basılana kadar
    # hiçbir input'un yeniden render tetiklememesini sağlar (performans + UX)
    with st.form("hata_kaydi_formu", clear_on_submit=True):
        col1, col2 = st.columns(2)

        with col1:
            # Tarih — Varsayılan olarak bugün
            tarih = st.date_input(
                "📅 Tarih",
                value      = date.today(),
                help       = "Kaydın tarihi. Varsayılan olarak bugünün tarihi gelir.",
            )

            # Ürün kodu — Açılır menü
            urun_kodu = st.selectbox(
                "📦 Ürün Kodu",
                options    = URUN_KODLARI,
                help       = "Sisteme tanımlı ürün kodlarından seçin.",
            )

        with col2:
            # Hata kategorisi — Açılır menü
            hata_kategorisi = st.selectbox(
                "⚠️ Hata Kategorisi",
                options    = HATA_KATEGORILERI,
                help       = "Tespit edilen hatanın türünü seçin.",
            )

            # Fotoğraf yükleme
            yuklenen_foto = st.file_uploader(
                "📷 Hasar Fotoğrafı Yükle",
                type       = ["jpg", "jpeg", "png"],
                help       = "Ürünün hasar görmüş kısmının fotoğrafını yükleyin.",
            )

        # Yüklenen fotoğrafı önizle
        if yuklenen_foto is not None:
            st.image(yuklenen_foto, caption="Yüklenen Fotoğraf Önizleme", width=300)

        # Usta notu — Serbest metin
        usta_notu = st.text_area(
            "📝 Usta Notu / Açıklama",
            placeholder = "Hatanın nasıl oluştuğunu, nereden geldiğini veya önemli bilgileri buraya yazın...",
            height      = 120,
            help        = "Serbest metin. Usta tarafından gözlemlenen detayları yazın.",
        )

        # Kaydet butonu
        gonderildi = st.form_submit_button(
            "💾 Kaydı Sisteme Ekle",
            use_container_width = True,
        )

    # Form gönderildiğinde işle
    if gonderildi:
        # Fotoğrafı kaydet (varsa)
        foto_yolu = ""
        if yuklenen_foto is not None:
            try:
                foto_yolu = fotografi_kaydet(yuklenen_foto, urun_kodu)
            except Exception as e:
                st.warning(f"⚠️ Fotoğraf kaydedilemedi: {e}")

        # Metin verilerini CSV'ye kaydet
        try:
            kaydi_kaydet(
                urun_kodu        = urun_kodu,
                hata_kategorisi  = hata_kategorisi,
                usta_notu        = usta_notu,
                fotograf_yolu    = foto_yolu,
            )
            st.success(f"✅ Kayıt başarıyla eklendi! Ürün: **{urun_kodu}** | Hata: **{hata_kategorisi}**")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Kayıt sırasında hata oluştu: {e}")


# =============================================================================
# SEKME 2 — Mevcut Kayıtlar Tablosu
# =============================================================================
with sekme_kayitlar:
    st.markdown("### Sistemdeki Tüm Hata Kayıtları")

    df_goster = kayitlari_yukle()

    if df_goster.empty:
        st.info("ℹ️ Henüz hiç kayıt girilmemiş. İlk kaydı eklemek için 'Hata Kaydı Gir' sekmesini kullanın.")
    else:
        # Özet istatistikler
        col_a, col_b, col_c = st.columns(3)
        with col_a:
            st.metric("Toplam Kayıt", len(df_goster))
        with col_b:
            en_cok_hata = df_goster["hata_kategorisi"].value_counts().idxmax()
            st.metric("En Sık Hata", en_cok_hata)
        with col_c:
            en_cok_urun = df_goster["urun_kodu"].value_counts().idxmax()
            st.metric("En Çok Hata Alan Ürün", en_cok_urun)

        st.markdown("---")

        # Filtre — Ürün koduna göre
        filtre_urun = st.multiselect(
            "🔍 Ürün Koduna Göre Filtrele",
            options  = df_goster["urun_kodu"].unique().tolist(),
            default  = [],
            help     = "Boş bırakırsanız tüm kayıtlar gösterilir.",
        )

        if filtre_urun:
            df_goster = df_goster[df_goster["urun_kodu"].isin(filtre_urun)]

        # Sütun başlıklarını Türkçeleştir
        df_goster_gosterim = df_goster.rename(columns={
            "tarih"           : "Tarih",
            "urun_kodu"       : "Ürün Kodu",
            "hata_kategorisi" : "Hata Kategorisi",
            "usta_notu"       : "Usta Notu",
            "fotograf_yolu"   : "Fotoğraf Yolu",
        })

        # Tabloyu göster (fotoğraf yolunu kısalt)
        df_gosterim_kisa = df_goster_gosterim.copy()
        df_gosterim_kisa["Fotoğraf Yolu"] = df_gosterim_kisa["Fotoğraf Yolu"].apply(
            lambda x: os.path.basename(str(x)) if pd.notna(x) and str(x) else "—"
        )

        st.dataframe(
            df_gosterim_kisa,
            use_container_width = True,
            hide_index          = True,
        )

        # CSV olarak indirme
        csv_verisi = df_goster.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label      = "⬇️ Kayıtları CSV Olarak İndir",
            data       = csv_verisi,
            file_name  = f"kalite_kayitlari_{date.today().isoformat()}.csv",
            mime       = "text/csv",
        )

        # Hata dağılımı grafiği
        st.markdown("---")
        st.markdown("#### 📊 Hata Kategorisi Dağılımı")
        hata_dagilim = df_goster["hata_kategorisi"].value_counts().reset_index()
        hata_dagilim.columns = ["Hata Kategorisi", "Adet"]
        st.bar_chart(hata_dagilim.set_index("Hata Kategorisi"))
