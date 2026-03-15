"""
Excel Dosya Temizleme ve Standartlaştırma Aracı
================================================
Kullanım:
    python excel_cleaner.py dosya.xlsx
    python excel_cleaner.py dosya.xlsx --output temiz.xlsx
"""

import sys
import argparse
from pathlib import Path
from typing import Optional

import pandas as pd
import numpy as np


# ──────────────────────────────────────────────
# 1. DOSYA OKUMA
# ──────────────────────────────────────────────
def dosya_oku(dosya_yolu: str) -> pd.DataFrame:
    """Excel veya CSV dosyasını okur."""
    yol = Path(dosya_yolu)
    if not yol.exists():
        raise FileNotFoundError(f"Dosya bulunamadı: {dosya_yolu}")

    uzanti = yol.suffix.lower()
    if uzanti in (".xlsx", ".xls"):
        df = pd.read_excel(dosya_yolu, engine="openpyxl")
    elif uzanti == ".csv":
        df = pd.read_csv(dosya_yolu)
    else:
        raise ValueError(f"Desteklenmeyen dosya formatı: {uzanti}")

    print(f"[✓] Dosya okundu: {len(df)} satır, {len(df.columns)} sütun")
    return df


# ──────────────────────────────────────────────
# 2. BOŞ SATIRLARI VE GEREKSIZ SÜTUNLARI TEMİZLE
# ──────────────────────────────────────────────
def bos_satirlari_temizle(df: pd.DataFrame) -> pd.DataFrame:
    """Tamamen boş olan satırları kaldırır."""
    onceki = len(df)
    df = df.dropna(how="all").reset_index(drop=True)
    silinen = onceki - len(df)
    if silinen:
        print(f"[✓] {silinen} boş satır silindi")
    return df


def gereksiz_sutunlari_temizle(df: pd.DataFrame, esik: float = 0.90) -> pd.DataFrame:
    """
    Değerlerinin %90'ından fazlası boş olan sütunları kaldırır.
    'Unnamed' ile başlayan isimsiz sütunları da kaldırır.
    """
    silinecek = []

    for sutun in df.columns:
        # İsimsiz sütunları kaldır
        if str(sutun).startswith("Unnamed"):
            silinecek.append(sutun)
            continue
        # Çoğunluğu boş olan sütunları kaldır
        bos_oran = df[sutun].isna().mean()
        if bos_oran >= esik:
            silinecek.append(sutun)

    if silinecek:
        df = df.drop(columns=silinecek)
        print(f"[✓] {len(silinecek)} gereksiz sütun silindi: {silinecek}")

    return df


# ──────────────────────────────────────────────
# 3. SUTUN İSİMLERİNİ STANDARTLAŞTIR
# ──────────────────────────────────────────────
def sutun_isimlerini_duzenle(df: pd.DataFrame) -> pd.DataFrame:
    """
    Sütun isimlerini küçük harfe çevirir, boşlukları alt çizgiyle değiştirir
    ve özel karakterleri temizler.
    """
    yeni_isimler = {}
    for sutun in df.columns:
        yeni = str(sutun).strip().lower()
        yeni = yeni.replace(" ", "_").replace("-", "_")
        # Birden fazla alt çizgiyi tek alt çizgiye indir
        while "__" in yeni:
            yeni = yeni.replace("__", "_")
        yeni_isimler[sutun] = yeni

    df = df.rename(columns=yeni_isimler)
    print(f"[✓] Sütun isimleri standartlaştırıldı")
    return df


# ──────────────────────────────────────────────
# 4. TARİH FORMATLARINI STANDARTLAŞTIR
# ──────────────────────────────────────────────
TARIH_ANAHTAR_KELIMELER = ("tarih", "date", "zaman", "time", "gun", "gün", "ay", "yil", "yıl")


def tarih_sutunlarini_bul(df: pd.DataFrame) -> list:
    """İsmine veya içeriğine göre tarih sütunlarını tespit eder."""
    tarih_sutunlari = []
    for sutun in df.columns:
        # İsimden tahmin
        if any(k in sutun.lower() for k in TARIH_ANAHTAR_KELIMELER):
            tarih_sutunlari.append(sutun)
            continue
        # İçerikten tahmin: object tipindeki sütunlarda tarih parse etmeyi dene
        if df[sutun].dtype == "object":
            ornek = df[sutun].dropna().head(20)
            if len(ornek) == 0:
                continue
            try:
                pd.to_datetime(ornek, dayfirst=True)
                tarih_sutunlari.append(sutun)
            except (ValueError, TypeError):
                pass
    return tarih_sutunlari


def tarihleri_standartlastir(df: pd.DataFrame, format_cikti: str = "%Y-%m-%d") -> pd.DataFrame:
    """Tarih sütunlarını bulur ve tek bir formata (YYYY-MM-DD) dönüştürür."""
    tarih_sutunlari = tarih_sutunlarini_bul(df)

    # Türkçe ay isimleri → İngilizce karşılıkları
    TR_AYLAR = {
        "ocak": "January", "şubat": "February", "mart": "March",
        "nisan": "April", "mayıs": "May", "haziran": "June",
        "temmuz": "July", "ağustos": "August", "eylül": "September",
        "ekim": "October", "kasım": "November", "aralık": "December",
    }

    for sutun in tarih_sutunlari:
        try:
            # Önce Türkçe ay isimlerini İngilizce'ye çevir
            def turkce_tarih_cevir(deger):
                if pd.isna(deger) or str(deger).strip() == "":
                    return None
                metin = str(deger).strip()
                for tr, en in TR_AYLAR.items():
                    metin = metin.replace(tr.capitalize(), en).replace(tr, en)
                return metin

            df[sutun] = df[sutun].apply(turkce_tarih_cevir)
            df[sutun] = pd.to_datetime(df[sutun], dayfirst=True, errors="coerce", format="mixed")
            df[sutun] = df[sutun].dt.strftime(format_cikti)
            # strftime NaT'ları "NaT" stringine çevirir, bunları None yap
            df[sutun] = df[sutun].replace("NaT", None)
            print(f"[✓] Tarih standardize edildi: '{sutun}' → {format_cikti}")
        except Exception as e:
            print(f"[!] Tarih dönüştürme hatası ({sutun}): {e}")

    return df


# ──────────────────────────────────────────────
# 5. SAYI VE PARA FORMATLARINI STANDARTLAŞTIR
# ──────────────────────────────────────────────
PARA_SEMBOLLERI = ("₺", "$", "€", "£", "TL", "USD", "EUR", "GBP")


def sayilari_standartlastir(df: pd.DataFrame) -> pd.DataFrame:
    """
    Para birimi sembolleri ve binlik ayracı içeren sütunları
    sayısal değere dönüştürür.
    """
    for sutun in df.select_dtypes(include=["object"]).columns:
        ornek = df[sutun].dropna().astype(str).head(30)
        if len(ornek) == 0:
            continue

        # Para birimi sembolü içeriyor mu kontrol et
        para_mi = ornek.apply(
            lambda x: any(s in str(x) for s in PARA_SEMBOLLERI)
        ).mean() > 0.3

        if not para_mi:
            # Genel sayısal dönüşüm denemesi (1.234,56 veya 1,234.56 gibi)
            continue

        # Temizle: sembolleri kaldır, Türkçe format (1.234,56) → 1234.56
        def para_temizle(deger):
            if pd.isna(deger):
                return np.nan
            metin = str(deger).strip()
            for sembol in PARA_SEMBOLLERI:
                metin = metin.replace(sembol, "")
            metin = metin.strip()

            # Türkçe format: nokta binlik ayraç, virgül ondalık
            if "," in metin and "." in metin:
                son_virgul = metin.rfind(",")
                son_nokta = metin.rfind(".")
                if son_virgul > son_nokta:
                    # Türkçe format: 1.234,56
                    metin = metin.replace(".", "").replace(",", ".")
                # else: İngilizce format: 1,234.56 → nokta ondalık
                else:
                    metin = metin.replace(",", "")
            elif "," in metin:
                # Sadece virgül var: ondalık ayraç olarak kabul et
                metin = metin.replace(",", ".")
            elif "." in metin:
                # Sadece nokta var: binlik ayraç mı ondalık mı?
                # Noktadan sonra tam 3 rakam varsa binlik ayraç kabul et
                parcalar = metin.split(".")
                if len(parcalar) == 2 and len(parcalar[1]) == 3:
                    metin = metin.replace(".", "")  # 1.100 → 1100

            try:
                return float(metin)
            except ValueError:
                return np.nan

        df[sutun] = df[sutun].apply(para_temizle)
        print(f"[✓] Para/sayı standardize edildi: '{sutun}'")

    return df


# ──────────────────────────────────────────────
# 6. METİN TEMİZLİĞİ
# ──────────────────────────────────────────────
def metinleri_temizle(df: pd.DataFrame) -> pd.DataFrame:
    """Metin sütunlarındaki baş/son boşlukları temizler, tutarlı hale getirir."""
    for sutun in df.select_dtypes(include=["object"]).columns:
        df[sutun] = df[sutun].apply(
            lambda x: str(x).strip() if pd.notna(x) else x
        )
    print(f"[✓] Metin alanları temizlendi")
    return df


# ──────────────────────────────────────────────
# 7. YİNELENEN KAYITLARI KALDIR
# ──────────────────────────────────────────────
def yinelenen_kayitlari_kaldir(df: pd.DataFrame) -> pd.DataFrame:
    """Tamamen aynı olan satırları kaldırır, ilkini tutar."""
    onceki = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    silinen = onceki - len(df)
    if silinen:
        print(f"[✓] {silinen} yinelenen kayıt silindi")
    return df


# ──────────────────────────────────────────────
# 8. EKSİK VERİLERİ İŞARETLE
# ──────────────────────────────────────────────
def eksik_verileri_raporla(df: pd.DataFrame) -> pd.DataFrame:
    """
    Eksik veri içeren sütunları raporlar.
    Sayısal sütunlarda medyan ile doldurma seçeneği sunar.
    """
    eksik = df.isna().sum()
    eksik = eksik[eksik > 0]

    if len(eksik) == 0:
        print(f"[✓] Eksik veri yok")
        return df

    print(f"\n[i] Eksik veri raporu:")
    print(f"    {'Sütun':<30} {'Eksik':>8} {'Oran':>8}")
    print(f"    {'─' * 48}")
    for sutun, sayi in eksik.items():
        oran = sayi / len(df) * 100
        print(f"    {str(sutun):<30} {sayi:>8} {oran:>7.1f}%")

    # Sayısal sütunlardaki eksikleri medyan ile doldur
    for sutun in df.select_dtypes(include=["number"]).columns:
        eksik_sayi = df[sutun].isna().sum()
        if eksik_sayi > 0:
            medyan = df[sutun].median()
            df[sutun] = df[sutun].fillna(medyan)
            print(f"    → '{sutun}' eksikleri medyan ({medyan:.2f}) ile dolduruldu")

    print()
    return df


# ──────────────────────────────────────────────
# 9. ANA TEMİZLEME FONKSİYONU
# ──────────────────────────────────────────────
def excel_temizle(girdi_yolu: str, cikti_yolu: Optional[str] = None) -> pd.DataFrame:
    """Tüm temizleme adımlarını sırayla uygular."""

    print("=" * 55)
    print("  Excel Dosya Temizleme Aracı")
    print("=" * 55)
    print()

    # 1. Oku
    df = dosya_oku(girdi_yolu)
    print(f"    Orijinal boyut: {df.shape[0]} satır × {df.shape[1]} sütun\n")

    # 2. Boş satır ve gereksiz sütun temizliği
    df = bos_satirlari_temizle(df)
    df = gereksiz_sutunlari_temizle(df)

    # 3. Sütun isimlerini düzenle
    df = sutun_isimlerini_duzenle(df)

    # 4. Tarih formatlarını standartlaştır
    df = tarihleri_standartlastir(df)

    # 5. Sayı ve para formatlarını standartlaştır
    df = sayilari_standartlastir(df)

    # 6. Metin temizliği
    df = metinleri_temizle(df)

    # 7. Yinelenen kayıtları kaldır
    df = yinelenen_kayitlari_kaldir(df)

    # 8. Eksik verileri raporla ve doldur
    df = eksik_verileri_raporla(df)

    # 9. Çıktıyı kaydet
    if cikti_yolu is None:
        yol = Path(girdi_yolu)
        cikti_yolu = str(yol.parent / f"{yol.stem}_temiz.xlsx")

    df.to_excel(cikti_yolu, index=False, engine="openpyxl")

    print(f"    Son boyut: {df.shape[0]} satır × {df.shape[1]} sütun")
    print(f"[✓] Temizlenmiş dosya kaydedildi: {cikti_yolu}")
    print("=" * 55)

    return df


# ──────────────────────────────────────────────
# CLI GİRİŞ NOKTASI
# ──────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Excel dosyalarını temizleyip standart formata dönüştürür."
    )
    parser.add_argument("dosya", help="Temizlenecek Excel/CSV dosyasının yolu")
    parser.add_argument(
        "--output", "-o",
        help="Çıktı dosyasının yolu (varsayılan: dosya_adi_temiz.xlsx)",
        default=None,
    )
    args = parser.parse_args()

    excel_temizle(args.dosya, args.output)


if __name__ == "__main__":
    main()
