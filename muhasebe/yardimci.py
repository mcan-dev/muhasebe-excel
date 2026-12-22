"""Türkçe metin ve sayı yardımcıları."""
from __future__ import annotations

import difflib
import re

import pandas as pd


class AracHatasi(Exception):
    """Kullanıcıya/modele gösterilecek, anlaşılır hata."""


def metin_mi(seri: pd.Series) -> bool:
    """Metin (object veya pandas string) sütunu mu?"""
    return pd.api.types.is_object_dtype(seri) or pd.api.types.is_string_dtype(seri)

_BUYUK = str.maketrans({"i": "İ", "ı": "I"})
_KUCUK = str.maketrans({"I": "ı", "İ": "i"})
_ASCII = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")


def tr_buyuk(metin: str) -> str:
    return str(metin).translate(_BUYUK).upper()


def tr_kucuk(metin: str) -> str:
    return str(metin).translate(_KUCUK).lower()


def ascii_anahtar(metin: str) -> str:
    """Karşılaştırma anahtarı: Türkçe karakter, büyük/küçük harf, boşluk ve alt çizgi farkı yok sayılır."""
    return re.sub(r"[\s_]+", "", tr_kucuk(metin).translate(_ASCII))


_BINLIK_NOKTA = re.compile(r"^-?\d{1,3}(\.\d{3})+$")


def _tek_sayi(v) -> float | None:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).strip().replace("₺", "").replace("TL", "").replace("TRY", "").replace(" ", "").replace(" ", "")
    if s in ("", "-", "nan", "None"):
        return None
    negatif = s.startswith("(") and s.endswith(")")
    if negatif:
        s = s[1:-1]
    if "," in s and "." in s:
        # Son görülen ayraç ondalıktır: 1.234,56 (TR) veya 1,234.56 (EN)
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".") if s.count(",") == 1 else s.replace(",", "")
    elif _BINLIK_NOKTA.match(s):
        s = s.replace(".", "")
    s = s.replace("%", "")
    try:
        sayi = float(s)
    except ValueError:
        return None
    return -sayi if negatif else sayi


def sayiya_cevir(seri: pd.Series) -> pd.Series:
    """'1.234,56', '1,234.56', '1234.56', '(500)' ve '₺' içeren yazımları sayıya çevirir."""
    if pd.api.types.is_bool_dtype(seri):
        return seri.astype(float)
    if pd.api.types.is_numeric_dtype(seri):
        return seri
    return pd.to_numeric(seri.map(_tek_sayi), errors="coerce")


def sayisal_mi(seri: pd.Series, oran: float = 0.8) -> bool:
    """Metin sütunu büyük ölçüde sayıdan mı oluşuyor?"""
    if pd.api.types.is_numeric_dtype(seri):
        return True
    dolu = seri.dropna()
    dolu = dolu[dolu.astype(str).str.strip() != ""]
    if dolu.empty:
        return False
    return sayiya_cevir(dolu).notna().mean() >= oran


def tarihe_cevir(seri: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(seri):
        return seri
    return pd.to_datetime(seri, dayfirst=True, errors="coerce")


def anahtar_metni(seri: pd.Series) -> pd.Series:
    """Eşleştirme anahtarı: boşluk/harf farkı, 1001.0 ve 0001001 → 1001."""
    if pd.api.types.is_float_dtype(seri):
        seri = seri.map(lambda v: None if pd.isna(v) else (str(int(v)) if float(v).is_integer() else str(v)))
    metin = seri.astype(str).where(seri.notna(), "")
    metin = metin.map(tr_buyuk).str.replace(r"\s+", "", regex=True)
    metin = metin.where(~metin.isin(["NAN", "NONE", "NAT"]), "")
    sadece_rakam = metin.str.fullmatch(r"\d+")
    return metin.where(~sadece_rakam, metin.str.lstrip("0").replace("", "0"))


def birlesik_anahtar(df: pd.DataFrame, sutunlar: list[str]) -> pd.Series:
    parcalar = [anahtar_metni(df[s]) for s in sutunlar]
    anahtar = parcalar[0]
    for p in parcalar[1:]:
        anahtar = anahtar + "|" + p
    bos = pd.concat(parcalar, axis=1).eq("").all(axis=1)
    return anahtar.where(~bos, "")


AY_ADLARI = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül",
             "Ekim", "Kasım", "Aralık"]


def _es(*adlar: str) -> frozenset[str]:
    return frozenset(ascii_anahtar(a) for a in adlar)


ES_ANLAMLI_SUTUNLAR = [
    _es("Gider Türü", "Gider Tipi", "Masraf Tipi", "Masraf Türü", "Harcama Türü", "Harcama Tipi", "Gider Çeşidi",
        "Gider Kalemi", "Masraf Kalemi"),
    _es("Proje", "Proje Kodu", "Proje No", "Proje Adı"),
    _es("Tedarikçi", "Firma", "Firma Adı", "Firma Ünvanı", "Satıcı", "Cari", "Cari Adı", "Yüklenici"),
    _es("Fatura No", "Belge No", "Fiş No", "Evrak No", "Fatura Numarası", "Belge Numarası"),
    _es("Matrah", "KDV Hariç Tutar", "Tutar (KDV Hariç)", "Tutar", "Net Tutar", "KDV Hariç"),
    _es("KDV Oranı", "KDV %", "KDV Yüzdesi", "Vergi Oranı"),
    _es("KDV", "KDV Tutarı", "Hesaplanan KDV"),
    _es("Toplam", "Genel Toplam", "KDV Dahil Tutar", "Tutar (KDV Dahil)", "Brüt Tutar"),
    _es("Tarih", "İşlem Tarihi", "Fatura Tarihi", "Belge Tarihi"),
]


def sutun_bul(df: pd.DataFrame, ad, sayfa: str | None = None, es_anlamli: bool = True) -> str:
    """Sütun adını çözer: birebir, yoksa harf/boşluk/Türkçe karakter farkını yok sayarak."""
    if ad in df.columns:
        return ad
    hedef = ascii_anahtar(ad)
    adaylar = [s for s in df.columns if ascii_anahtar(s) == hedef]
    if len(adaylar) == 1:
        return adaylar[0]
    # Kelime kümesi aynıysa (ör. "KDV Hariç Tutar" ↔ "Tutar (KDV Hariç)")
    hedef_k = kelimeler(ad)
    if hedef_k:
        adaylar = [s for s in df.columns if kelimeler(s) == hedef_k]
        if len(adaylar) == 1:
            return adaylar[0]
    # Muhasebede aynı anlama gelen sütun adları (ör. Gider Türü ↔ Masraf Tipi): tek karşılık varsa onu kullan
    grup = next((g for g in ES_ANLAMLI_SUTUNLAR if hedef in g), None) if es_anlamli else None
    if grup:
        adaylar = [s for s in df.columns if ascii_anahtar(s) in grup]
        if len(adaylar) == 1:
            return adaylar[0]
    yer = f"'{sayfa}' sayfasında" if sayfa else "Tabloda"
    yakin = difflib.get_close_matches(str(ad), [str(s) for s in df.columns], n=3, cutoff=0.5)
    ipucu = f" Bunu mu demek istediniz: {', '.join(yakin)}?" if yakin else ""
    raise AracHatasi(f"{yer} '{ad}' sütunu yok.{ipucu} Mevcut sütunlar: {', '.join(map(str, df.columns))}")


def sutunlari_bul(df: pd.DataFrame, adlar, sayfa: str | None = None) -> list[str]:
    if adlar is None:
        return []
    if isinstance(adlar, str):
        adlar = [adlar]
    return [sutun_bul(df, a, sayfa) for a in adlar]


_TR_ALFABE = "0123456789aâbcçdefgğhıiîjklmnoöprsştuüûvyz"
_TR_SIRA = {ch: chr(0x100 + i) for i, ch in enumerate(_TR_ALFABE)}


def tr_sira(deger) -> str:
    """Tek bir değerin Türkçe sıralama anahtarı ('03.2', 'Çelik')."""
    return "".join(_TR_SIRA.get(ch, ch) for ch in tr_kucuk(str(deger)))


def tr_sira_anahtari(seri: pd.Series) -> pd.Series:
    """sort_values(key=...) için Türkçe alfabetik sıralama anahtarı (Ç, Ğ, İ, Ö, Ş, Ü doğru yerde)."""
    if not metin_mi(seri):
        return seri
    return seri.map(lambda v: tr_sira(v) if isinstance(v, str) else v)


_KOD_KELIMELERI = {"no", "nu", "numara", "numarasi", "kod", "kodu", "vkn", "tckn", "tc", "iban", "sicil", "telefon",
                   "tel", "yil", "sira", "posta", "kimlik", "vergi", "hesap"}
_KOD_PARCALARI = ("vkn", "tckn", "iban", "kodu", "numara")


def kod_sutunu_mu(sutun) -> bool:
    """Adına bakarak kod/numara sütunu mu (VKN, Fiş No, Hesap Kodu, Yıl...)? Bunlar sayıya çevrilmez, toplanmaz."""
    kelimeler = re.findall(r"[a-z0-9]+", tr_kucuk(str(sutun)).translate(_ASCII))
    if any(k in _KOD_KELIMELERI for k in kelimeler):
        return True
    return any(p in k for k in kelimeler for p in _KOD_PARCALARI)


def kelimeler(metin) -> frozenset:
    return frozenset(re.findall(r"[a-z0-9]+", tr_kucuk(str(metin)).translate(_ASCII)))


def tr_sayi(v, basamak: int = 2) -> str:
    """1234567.891 → '1.234.567,89'"""
    try:
        return f"{float(v):,.{basamak}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return str(v)
