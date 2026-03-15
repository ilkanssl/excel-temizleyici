"""
Excel Temizleme Aracı — Streamlit Web Arayüzü
===============================================
Çalıştırma:
    streamlit run app.py
"""

import io
from collections import OrderedDict

import streamlit as st
import pandas as pd
import numpy as np

# ─── Temizleme fonksiyonlarını mevcut modülden al ───
from excel_cleaner import (
    bos_satirlari_temizle,
    gereksiz_sutunlari_temizle,
    sutun_isimlerini_duzenle,
    tarihleri_standartlastir,
    sayilari_standartlastir,
    metinleri_temizle,
    yinelenen_kayitlari_kaldir,
    eksik_verileri_raporla,
)

# ──────────────────────────────────────────────
# SAYFA AYARLARI
# ──────────────────────────────────────────────
st.set_page_config(
    page_title="Excel Temizleyici",
    page_icon="🧹",
    layout="wide",
)

# ──────────────────────────────────────────────
# CUSTOM CSS
# ──────────────────────────────────────────────
st.markdown("""
<style>
    /* Metrik kartları */
    div[data-testid="stMetric"] {
        background: linear-gradient(135deg, #667eea11, #764ba211);
        border: 1px solid #e0e0e0;
        border-radius: 12px;
        padding: 16px;
    }
    div[data-testid="stMetric"] label {
        font-size: 0.85rem !important;
    }
    /* Başarı kutuları */
    .step-done {
        background: #d4edda;
        border-left: 4px solid #28a745;
        padding: 8px 14px;
        margin: 4px 0;
        border-radius: 0 8px 8px 0;
        font-size: 0.9rem;
    }
    .step-skip {
        background: #fff3cd;
        border-left: 4px solid #ffc107;
        padding: 8px 14px;
        margin: 4px 0;
        border-radius: 0 8px 8px 0;
        font-size: 0.9rem;
    }
</style>
""", unsafe_allow_html=True)


# ──────────────────────────────────────────────
# YARDIMCI FONKSİYONLAR
# ──────────────────────────────────────────────
def dosya_oku_upload(uploaded_file) -> pd.DataFrame:
    """Streamlit UploadedFile nesnesinden DataFrame okur."""
    isim = uploaded_file.name.lower()
    if isim.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file, engine="openpyxl")
    elif isim.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    else:
        st.error(f"Desteklenmeyen dosya formatı: {isim}")
        st.stop()


def df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    """DataFrame'i Excel dosyası olarak byte'lara dönüştürür."""
    buffer = io.BytesIO()
    df.to_excel(buffer, index=False, engine="openpyxl")
    return buffer.getvalue()


def adim_log(mesaj: str, basarili: bool = True):
    """Temizleme adımını arayüze yazar."""
    css_class = "step-done" if basarili else "step-skip"
    ikon = "✅" if basarili else "⚠️"
    st.markdown(f'<div class="{css_class}">{ikon} {mesaj}</div>', unsafe_allow_html=True)


# ──────────────────────────────────────────────
# ANA ARAYÜZ
# ──────────────────────────────────────────────
st.title("🧹 Excel Dosya Temizleyici")
st.caption("Dosyanızı yükleyin, ayarları seçin, tek tıkla temizlenmiş halini indirin.")

# ─── Dosya Yükleme ───
uploaded = st.file_uploader(
    "Excel veya CSV dosyanızı sürükleyin",
    type=["xlsx", "xls", "csv"],
    help="Desteklenen formatlar: .xlsx, .xls, .csv",
)

if uploaded is None:
    # Dosya yüklenmemişken bilgilendirme göster
    st.info("👆 Başlamak için bir dosya yükleyin.")

    with st.expander("Bu araç ne yapar?"):
        st.markdown("""
        | Adım | Açıklama |
        |---|---|
        | **Boş satırlar** | Tamamen boş satırları kaldırır |
        | **Gereksiz sütunlar** | Çoğunluğu boş veya isimsiz sütunları siler |
        | **Sütun isimleri** | Küçük harf + alt çizgi formatına dönüştürür |
        | **Tarih formatları** | Karışık tarih formatlarını `YYYY-MM-DD`'ye çevirir |
        | **Para/Sayı** | `1.250,00 ₺` gibi değerleri sayısal formata çevirir |
        | **Metin temizliği** | Baş/son boşlukları temizler |
        | **Yinelenenler** | Tekrar eden satırları kaldırır |
        | **Eksik veriler** | Raporlar, sayısal eksikleri medyan ile doldurur |
        """)
    st.stop()


# ──────────────────────────────────────────────
# DOSYA OKUNDU — AYARLAR VE ÖNİZLEME
# ──────────────────────────────────────────────
df_orijinal = dosya_oku_upload(uploaded)

st.divider()
st.subheader("📄 Orijinal Veri Önizleme")

col_info1, col_info2, col_info3 = st.columns(3)
col_info1.metric("Satır Sayısı", f"{len(df_orijinal):,}")
col_info2.metric("Sütun Sayısı", f"{len(df_orijinal.columns):,}")
eksik_toplam = int(df_orijinal.isna().sum().sum())
col_info3.metric("Toplam Eksik Hücre", f"{eksik_toplam:,}")

with st.expander("Orijinal veriyi göster", expanded=False):
    st.dataframe(df_orijinal, use_container_width=True, height=300)

# ─── Yan Panel: Temizleme Ayarları ───
st.divider()
st.subheader("⚙️ Temizleme Ayarları")

col_ayar1, col_ayar2 = st.columns(2)

with col_ayar1:
    opt_bos_satir = st.checkbox("Boş satırları temizle", value=True)
    opt_gereksiz_sutun = st.checkbox("Gereksiz sütunları temizle", value=True)
    opt_sutun_isimleri = st.checkbox("Sütun isimlerini standartlaştır", value=True)
    opt_metin = st.checkbox("Metin temizliği", value=True)

with col_ayar2:
    opt_tarih = st.checkbox("Tarih formatlarını düzelt", value=True)
    opt_para = st.checkbox("Para/sayı formatlarını düzelt", value=True)
    opt_yinelenen = st.checkbox("Yinelenen kayıtları kaldır", value=True)
    opt_eksik = st.checkbox("Eksik verileri raporla ve doldur", value=True)

if opt_gereksiz_sutun:
    esik_deger = st.slider(
        "Sütun boşluk eşiği (bu orandan fazla boş olan sütunlar silinir)",
        min_value=0.5, max_value=1.0, value=0.9, step=0.05,
        format="%.0f%%",
    )
else:
    esik_deger = 0.9

if opt_tarih:
    tarih_formati = st.selectbox(
        "Hedef tarih formatı",
        options=["%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%Y/%m/%d"],
        index=0,
    )
else:
    tarih_formati = "%Y-%m-%d"

# ──────────────────────────────────────────────
# TEMİZLEME İŞLEMİ
# ──────────────────────────────────────────────
st.divider()

if st.button("🚀 Temizlemeyi Başlat", type="primary", use_container_width=True):

    df = df_orijinal.copy()
    log = OrderedDict()  # adım adı → (mesaj, başarılı_mı)

    progress = st.progress(0, text="Temizleme başlıyor...")
    adimlar = []

    # Hangi adımlar aktif?
    if opt_bos_satir:
        adimlar.append("bos_satir")
    if opt_gereksiz_sutun:
        adimlar.append("gereksiz_sutun")
    if opt_sutun_isimleri:
        adimlar.append("sutun_isimleri")
    if opt_tarih:
        adimlar.append("tarih")
    if opt_para:
        adimlar.append("para")
    if opt_metin:
        adimlar.append("metin")
    if opt_yinelenen:
        adimlar.append("yinelenen")
    if opt_eksik:
        adimlar.append("eksik")

    toplam = len(adimlar)

    for i, adim in enumerate(adimlar):
        ilerleme = (i + 1) / toplam
        onceki_len = len(df)
        onceki_col = len(df.columns)

        if adim == "bos_satir":
            progress.progress(ilerleme, text="Boş satırlar temizleniyor...")
            df = bos_satirlari_temizle(df)
            fark = onceki_len - len(df)
            log["Boş Satırlar"] = (f"{fark} boş satır silindi", fark > 0)

        elif adim == "gereksiz_sutun":
            progress.progress(ilerleme, text="Gereksiz sütunlar temizleniyor...")
            df = gereksiz_sutunlari_temizle(df, esik=esik_deger)
            fark = onceki_col - len(df.columns)
            log["Gereksiz Sütunlar"] = (f"{fark} sütun silindi", fark > 0)

        elif adim == "sutun_isimleri":
            progress.progress(ilerleme, text="Sütun isimleri düzenleniyor...")
            df = sutun_isimlerini_duzenle(df)
            log["Sütun İsimleri"] = ("Standartlaştırıldı", True)

        elif adim == "tarih":
            progress.progress(ilerleme, text="Tarih formatları düzeltiliyor...")
            df = tarihleri_standartlastir(df, format_cikti=tarih_formati)
            log["Tarih Formatları"] = (f"Hedef format: {tarih_formati}", True)

        elif adim == "para":
            progress.progress(ilerleme, text="Sayı/para formatları düzeltiliyor...")
            df = sayilari_standartlastir(df)
            log["Para/Sayı"] = ("Sayısal formata dönüştürüldü", True)

        elif adim == "metin":
            progress.progress(ilerleme, text="Metin temizliği yapılıyor...")
            df = metinleri_temizle(df)
            log["Metin Temizliği"] = ("Boşluklar temizlendi", True)

        elif adim == "yinelenen":
            progress.progress(ilerleme, text="Yinelenen kayıtlar kaldırılıyor...")
            df = yinelenen_kayitlari_kaldir(df)
            fark = onceki_len - len(df)
            log["Yinelenenler"] = (f"{fark} tekrar silindi", fark > 0)

        elif adim == "eksik":
            progress.progress(ilerleme, text="Eksik veriler kontrol ediliyor...")
            df = eksik_verileri_raporla(df)
            eksik_kalan = int(df.isna().sum().sum())
            log["Eksik Veriler"] = (f"{eksik_kalan} eksik hücre kaldı", True)

    progress.progress(1.0, text="Tamamlandı!")

    # ─── Sonuç Logları ───
    st.subheader("📋 Temizleme Raporu")
    for adim_adi, (mesaj, basarili) in log.items():
        adim_log(f"**{adim_adi}:** {mesaj}", basarili)

    # ─── Karşılaştırma Metrikleri ───
    st.subheader("📊 Önce / Sonra Karşılaştırma")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Satır", f"{len(df):,}", delta=f"{len(df) - len(df_orijinal):,}")
    m2.metric("Sütun", f"{len(df.columns):,}", delta=f"{len(df.columns) - len(df_orijinal.columns):,}")
    yeni_eksik = int(df.isna().sum().sum())
    m3.metric("Eksik Hücre", f"{yeni_eksik:,}", delta=f"{yeni_eksik - eksik_toplam:,}")
    m4.metric("Yinelenen", "0", delta=f"-{len(df_orijinal) - len(df_orijinal.drop_duplicates()):,}")

    # ─── Temizlenmiş Veri Önizleme ───
    st.subheader("✨ Temizlenmiş Veri")
    st.dataframe(df, use_container_width=True, height=400)

    # ─── Eksik Veri Detay Tablosu ───
    eksik_detay = df.isna().sum()
    eksik_detay = eksik_detay[eksik_detay > 0]
    if len(eksik_detay) > 0:
        st.subheader("⚠️ Kalan Eksik Veriler")
        eksik_df = pd.DataFrame({
            "Sütun": eksik_detay.index,
            "Eksik Sayısı": eksik_detay.values,
            "Oran (%)": (eksik_detay.values / len(df) * 100).round(1),
        })
        st.dataframe(eksik_df, use_container_width=True, hide_index=True)

    # ─── İndirme Butonu ───
    st.divider()
    dosya_adi = uploaded.name.rsplit(".", 1)[0] + "_temiz.xlsx"
    excel_bytes = df_to_excel_bytes(df)

    st.download_button(
        label=f"📥 Temizlenmiş Dosyayı İndir ({dosya_adi})",
        data=excel_bytes,
        file_name=dosya_adi,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
