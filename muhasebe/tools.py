"""Excel üzerinde çalışan deterministik araçlar.

Yapay zeka hesap yapmaz; yalnızca bu araçları seçip parametre verir.
Her araç `Oturum` üzerindeki tabloyu değiştirir ve Türkçe bir sonuç mesajı döner.
Yeni araç eklemek için: fonksiyonu yazıp `@arac(...)` ile kaydetmek yeterli.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Callable

import pandas as pd


class AracHatasi(Exception):
    """Kullanıcıya/modele gösterilecek, anlaşılır hata."""


MUTABAKAT_DURUMLARI = ["Eşleşti", "Tarih farkı", "Tutar farkı", "Sadece bizde", "Sadece karşı tarafta"]


@dataclass
class Oturum:
    df: pd.DataFrame
    # sütun adı -> "para" | "tarih" | "yuzde" | "sayi"
    bicimler: dict[str, str] = field(default_factory=dict)
    # Uygulanan adımlar; tarif olarak kaydedilebilir.
    adimlar: list[dict[str, Any]] = field(default_factory=list)
    # Toplam satırı tabloda saklanmaz; {"sutunlar": [...], "etiket": "TOPLAM"} olarak tutulur ve
    # her gösterimde güncel veriden yeniden hesaplanır. Böylece sıralama/filtre onu bozamaz.
    toplam: dict[str, Any] | None = None
    # Karşılaştırma için yüklenen diğer dosyalar: "dosya2" -> tablo
    ekler: dict[str, pd.DataFrame] = field(default_factory=dict)
    # "dosya2" -> "banka_ekstresi.xlsx" (kullanıcıya göstermek için)
    ek_adlari: dict[str, str] = field(default_factory=dict)
    # Son mutabakatın sütun bilgileri (Özet sayfası için)
    mutabakat: dict[str, str] | None = None

    def toplam_satiri(self) -> dict[str, Any] | None:
        if not self.toplam:
            return None
        sutunlar = [s for s in self.toplam["sutunlar"] if s in self.df.columns]
        if not sutunlar:
            return None
        satir: dict[str, Any] = {s: round(float(_sayiya_cevir(self.df[s]).sum()), 6) for s in sutunlar}
        etiket_sutunu = next((s for s in self.df.columns if s not in sutunlar), None)
        if etiket_sutunu is not None:
            satir[etiket_sutunu] = self.toplam.get("etiket") or "TOPLAM"
        return satir

    def cikti(self) -> pd.DataFrame:
        """Gösterilecek/indirilecek tablo: veri + (varsa) güncel toplam satırı."""
        satir = self.toplam_satiri()
        if satir is None:
            return self.df
        return pd.concat([self.df, pd.DataFrame([satir])], ignore_index=True)

    def sayfalar(self) -> dict[str, pd.DataFrame]:
        """Excel'e yazılacak sayfalar. Mutabakat yapıldıysa Özet ve durum sayfaları eklenir."""
        sayfalar = {"Sonuç": self.cikti()}
        if self.mutabakat and "Durum" in self.df.columns:
            sayfalar["Özet"] = self.mutabakat_ozeti()
            for durum in MUTABAKAT_DURUMLARI:
                parca = self.df[self.df["Durum"] == durum]
                if len(parca):
                    sayfalar[durum[:31]] = parca.reset_index(drop=True)
        return sayfalar

    def mutabakat_ozeti(self) -> pd.DataFrame:
        m = self.mutabakat or {}
        satirlar = []
        for durum in MUTABAKAT_DURUMLARI:
            parca = self.df[self.df["Durum"] == durum]
            satir = {"Durum": durum, "Kayıt sayısı": len(parca)}
            for etiket, sutun in (("Bizdeki tutar", m.get("tutar")), ("Karşıdaki tutar", m.get("karsi_tutar")),
                                  ("Fark", "Fark")):
                if sutun in parca.columns:
                    satir[etiket] = round(float(_sayiya_cevir(parca[sutun]).sum()), 2)
            satirlar.append(satir)
        return pd.DataFrame(satirlar)


@dataclass
class Arac:
    ad: str
    aciklama: str
    parametreler: dict[str, Any]  # JSON şeması "properties"
    zorunlu: list[str]
    fonk: Callable[..., str]
    degistirir: bool = True  # False ise sadece bilgi verir, tarife yazılmaz

    def sema(self) -> dict[str, Any]:
        return {
            "type": "function",
            "function": {
                "name": self.ad,
                "description": self.aciklama,
                "parameters": {
                    "type": "object",
                    "properties": self.parametreler,
                    "required": self.zorunlu,
                },
            },
        }


ARACLAR: dict[str, Arac] = {}


def arac(ad, aciklama, parametreler=None, zorunlu=None, degistirir=True):
    def kaydet(fonk):
        ARACLAR[ad] = Arac(ad, aciklama, parametreler or {}, zorunlu or [], fonk, degistirir)
        return fonk
    return kaydet


def calistir(oturum: Oturum, ad: str, parametreler: dict[str, Any] | None = None) -> str:
    """Bir aracı çalıştırır; başarılıysa adımı oturuma kaydeder."""
    if ad not in ARACLAR:
        raise AracHatasi(f"'{ad}' adında bir araç yok. Mevcut araçlar: {', '.join(ARACLAR)}")
    a = ARACLAR[ad]
    parametreler = dict(parametreler or {})
    eksik = [p for p in a.zorunlu if p not in parametreler]
    if eksik:
        raise AracHatasi(f"'{ad}' için eksik parametre: {', '.join(eksik)}")
    try:
        mesaj = a.fonk(oturum, **parametreler)
    except AracHatasi:
        raise
    except TypeError as e:
        raise AracHatasi(f"'{ad}' parametreleri hatalı: {e}") from e
    except Exception as e:  # noqa: BLE001 - modele anlaşılır hata dönmek için
        raise AracHatasi(f"'{ad}' çalışırken hata: {e}") from e
    if a.degistirir:
        oturum.adimlar.append({"arac": ad, "parametreler": parametreler})
    return mesaj


# --------------------------------------------------------------------------- #
# Yardımcılar
# --------------------------------------------------------------------------- #
_STR = {"type": "string"}
_STR_LISTE = {"type": "array", "items": {"type": "string"}}


def _sutun_kontrol(df: pd.DataFrame, sutunlar) -> None:
    if isinstance(sutunlar, str):
        sutunlar = [sutunlar]
    yok = [s for s in sutunlar if s not in df.columns]
    if yok:
        raise AracHatasi(
            f"Bulunamayan sütun(lar): {', '.join(yok)}. Mevcut sütunlar: {', '.join(map(str, df.columns))}"
        )


def _sayiya_cevir(seri: pd.Series) -> pd.Series:
    """'1.234,56' gibi Türkçe yazılmış sayıları da çevirir."""
    if pd.api.types.is_numeric_dtype(seri):
        return seri
    temiz = (
        seri.astype(str)
        .str.replace("₺", "", regex=False)
        .str.replace("TL", "", regex=False)
        .str.strip()
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )
    return pd.to_numeric(temiz, errors="coerce")


# --------------------------------------------------------------------------- #
# Bilgi araçları (tabloyu değiştirmez)
# --------------------------------------------------------------------------- #
@arac("tablo_bilgisi", "Tablodaki sütunları, veri tiplerini ve satır sayısını listeler.", degistirir=False)
def tablo_bilgisi(o: Oturum) -> str:
    satirlar = [f"{len(o.df)} satır, {len(o.df.columns)} sütun."]
    for s in o.df.columns:
        ornek = o.df[s].dropna().head(3).tolist()
        satirlar.append(f"- {s} ({o.df[s].dtype}): örnek {ornek}")
    if o.toplam:
        satirlar.append(f"En altta toplam satırı var ({', '.join(o.toplam['sutunlar'])}); otomatik güncellenir.")
    if o.ekler:
        satirlar.append("Karşılaştırma için diğer dosyalar var; `tablolari_listele` ile görebilirsin.")
    return "\n".join(satirlar)


@arac(
    "onizle",
    "Tablonun ilk satırlarını gösterir.",
    {"satir_sayisi": {"type": "integer", "description": "Kaç satır (varsayılan 5)"}},
    degistirir=False,
)
def onizle(o: Oturum, satir_sayisi: int = 5) -> str:
    return o.df.head(int(satir_sayisi)).to_string()


# --------------------------------------------------------------------------- #
# Sütun işlemleri
# --------------------------------------------------------------------------- #
@arac("sutun_sil", "Bir veya birden fazla sütunu siler.", {"sutunlar": _STR_LISTE}, ["sutunlar"])
def sutun_sil(o: Oturum, sutunlar: list[str]) -> str:
    _sutun_kontrol(o.df, sutunlar)
    o.df = o.df.drop(columns=sutunlar)
    return f"Silindi: {', '.join(sutunlar)}"


@arac(
    "sutunlari_tut",
    "Yalnızca verilen sütunları verilen sırada bırakır, diğerlerini siler.",
    {"sutunlar": _STR_LISTE},
    ["sutunlar"],
)
def sutunlari_tut(o: Oturum, sutunlar: list[str]) -> str:
    _sutun_kontrol(o.df, sutunlar)
    o.df = o.df[sutunlar]
    return f"Kalan sütunlar: {', '.join(sutunlar)}"


@arac(
    "sutun_yeniden_adlandir",
    "Sütunların adını değiştirir.",
    {"eslesme": {"type": "object", "description": "Eski ad -> yeni ad, örn. {\"Tutar\": \"Net Tutar\"}"}},
    ["eslesme"],
)
def sutun_yeniden_adlandir(o: Oturum, eslesme: dict[str, str]) -> str:
    _sutun_kontrol(o.df, list(eslesme))
    o.df = o.df.rename(columns=eslesme)
    o.bicimler = {eslesme.get(k, k): v for k, v in o.bicimler.items()}
    return "Yeniden adlandırıldı: " + ", ".join(f"{k} → {v}" for k, v in eslesme.items())


_GUVENSIZ = re.compile(r"__|@|import|lambda|[A-Za-z_]\s*\(|[A-Za-z_]\.")


@arac(
    "hesaplanan_sutun_ekle",
    "Formülle yeni sütun ekler. Sütun adlarını ters tırnakla yaz: `Tutar` * 0.20 veya "
    "`Tutar` + `KDV`. Sadece + - * / ve parantez kullanılabilir.",
    {"yeni_sutun": _STR, "formul": _STR},
    ["yeni_sutun", "formul"],
)
def hesaplanan_sutun_ekle(o: Oturum, yeni_sutun: str, formul: str) -> str:
    if _GUVENSIZ.search(_gecici_temizle(formul)):
        raise AracHatasi("Formülde izin verilmeyen ifade var. Sadece sütunlar, sayılar ve + - * / ( ) kullanın.")
    kullanilan = re.findall(r"`([^`]+)`", formul)
    _sutun_kontrol(o.df, kullanilan)
    gecici = o.df.copy()
    for s in kullanilan:
        gecici[s] = _sayiya_cevir(gecici[s])
    o.df[yeni_sutun] = gecici.eval(formul)
    return f"'{yeni_sutun}' sütunu eklendi ({formul})."


def _gecici_temizle(formul: str) -> str:
    """Ters tırnak içindeki sütun adlarını güvenlik kontrolünden çıkarır."""
    return re.sub(r"`[^`]+`", "X", formul)


# --------------------------------------------------------------------------- #
# Satır işlemleri
# --------------------------------------------------------------------------- #
_OPERATORLER = ["==", "!=", ">", "<", ">=", "<=", "icerir", "icermez", "bos", "bos_degil"]


@arac(
    "filtrele",
    "Koşula uyan satırları bırakır, diğerlerini atar.",
    {
        "sutun": _STR,
        "operator": {"type": "string", "enum": _OPERATORLER},
        "deger": {"description": "Karşılaştırma değeri (bos/bos_degil için gerekmez)"},
    },
    ["sutun", "operator"],
)
def filtrele(o: Oturum, sutun: str, operator: str, deger: Any = None) -> str:
    _sutun_kontrol(o.df, sutun)
    s = o.df[sutun]
    if operator == "bos":
        maske = s.isna() | (s.astype(str).str.strip() == "")
    elif operator == "bos_degil":
        maske = ~(s.isna() | (s.astype(str).str.strip() == ""))
    elif operator in ("icerir", "icermez"):
        maske = s.astype(str).str.contains(str(deger), case=False, na=False, regex=False)
        if operator == "icermez":
            maske = ~maske
    elif operator in _OPERATORLER:
        if pd.api.types.is_datetime64_any_dtype(s):
            deger = pd.to_datetime(deger, dayfirst=True)
        elif isinstance(deger, (int, float)) or operator not in ("==", "!="):
            s = _sayiya_cevir(s)
            deger = float(deger)
        maske = {
            "==": s == deger, "!=": s != deger, ">": s > deger,
            "<": s < deger, ">=": s >= deger, "<=": s <= deger,
        }[operator]
    else:
        raise AracHatasi(f"Bilinmeyen operatör: {operator}. Geçerli: {', '.join(_OPERATORLER)}")
    once = len(o.df)
    o.df = o.df[maske].reset_index(drop=True)
    return f"{once} satırdan {len(o.df)} satır kaldı."


@arac(
    "sirala",
    "Tabloyu bir veya birden fazla sütuna göre sıralar.",
    {"sutunlar": _STR_LISTE, "artan": {"type": "boolean", "description": "true: küçükten büyüğe"}},
    ["sutunlar"],
)
def sirala(o: Oturum, sutunlar: list[str], artan: bool = True) -> str:
    _sutun_kontrol(o.df, sutunlar)
    o.df = o.df.sort_values(sutunlar, ascending=artan).reset_index(drop=True)
    return f"{', '.join(sutunlar)} sütun(lar)ına göre {'artan' if artan else 'azalan'} sıralandı."


@arac("bos_satirlari_temizle", "Tamamen boş olan satırları siler.")
def bos_satirlari_temizle(o: Oturum) -> str:
    once = len(o.df)
    o.df = o.df.dropna(how="all").reset_index(drop=True)
    return f"{once - len(o.df)} boş satır silindi."


@arac(
    "tekrarlari_temizle",
    "Tekrar eden satırları siler. Sütun verilmezse tüm sütunlara bakar.",
    {"sutunlar": _STR_LISTE},
)
def tekrarlari_temizle(o: Oturum, sutunlar: list[str] | None = None) -> str:
    if sutunlar:
        _sutun_kontrol(o.df, sutunlar)
    once = len(o.df)
    o.df = o.df.drop_duplicates(subset=sutunlar or None).reset_index(drop=True)
    return f"{once - len(o.df)} tekrar eden satır silindi."


# --------------------------------------------------------------------------- #
# Özetleme
# --------------------------------------------------------------------------- #
@arac(
    "grupla_topla",
    "Satırları bir veya birden fazla sütuna göre gruplar ve sayısal sütunları toplar.",
    {"grup_sutunlari": _STR_LISTE, "toplanacak_sutunlar": _STR_LISTE},
    ["grup_sutunlari", "toplanacak_sutunlar"],
)
def grupla_topla(o: Oturum, grup_sutunlari: list[str], toplanacak_sutunlar: list[str]) -> str:
    _sutun_kontrol(o.df, grup_sutunlari + toplanacak_sutunlar)
    gecici = o.df.copy()
    for s in toplanacak_sutunlar:
        gecici[s] = _sayiya_cevir(gecici[s])
    # Grup sütunları tamamen boş olan satırlar (boş satır, alt toplam vb.) gruba katılmaz.
    anahtarsiz = gecici[grup_sutunlari].isna().all(axis=1)
    atlanan = int(anahtarsiz.sum())
    gecici = gecici[~anahtarsiz]
    o.df = gecici.groupby(grup_sutunlari, as_index=False, dropna=False)[toplanacak_sutunlar].sum()
    mesaj = f"{', '.join(grup_sutunlari)} bazında gruplandı; {len(o.df)} grup."
    if atlanan:
        mesaj += f" Grup bilgisi boş olan {atlanan} satır dahil edilmedi."
    return mesaj


@arac(
    "toplam_satiri_ekle",
    "Tablonun sonuna verilen sütunların toplamını içeren bir satır ekler.",
    {"sutunlar": _STR_LISTE, "etiket": {"type": "string", "description": "Varsayılan 'TOPLAM'"}},
    ["sutunlar"],
)
def toplam_satiri_ekle(o: Oturum, sutunlar: list[str], etiket: str = "TOPLAM") -> str:
    _sutun_kontrol(o.df, sutunlar)
    o.toplam = {"sutunlar": list(sutunlar), "etiket": etiket}
    satir = o.toplam_satiri() or {}
    return (
        "Toplam satırı eklendi (tablonun en altında durur, sonraki işlemlerde otomatik güncellenir): "
        + ", ".join(f"{k}={v:,.2f}" for k, v in satir.items() if k in sutunlar)
    )


@arac("toplam_satirini_kaldir", "Tablonun altındaki toplam satırını kaldırır.")
def toplam_satirini_kaldir(o: Oturum) -> str:
    if not o.toplam:
        return "Tabloda toplam satırı yok."
    o.toplam = None
    return "Toplam satırı kaldırıldı."


# --------------------------------------------------------------------------- #
# Biçimlendirme
# --------------------------------------------------------------------------- #
@arac(
    "yuvarla",
    "Sayısal sütunları belirtilen basamağa yuvarlar.",
    {"sutunlar": _STR_LISTE, "basamak": {"type": "integer"}},
    ["sutunlar", "basamak"],
)
def yuvarla(o: Oturum, sutunlar: list[str], basamak: int) -> str:
    _sutun_kontrol(o.df, sutunlar)
    for s in sutunlar:
        o.df[s] = _sayiya_cevir(o.df[s]).round(int(basamak))
    return f"{', '.join(sutunlar)} {basamak} basamağa yuvarlandı."


@arac(
    "bicim_ayarla",
    "Excel'e yazarken sütunun görünümünü ayarlar: para (₺ 1.234,56), tarih (gg.aa.yyyy), yuzde, sayi.",
    {"sutunlar": _STR_LISTE, "bicim": {"type": "string", "enum": ["para", "tarih", "yuzde", "sayi"]}},
    ["sutunlar", "bicim"],
)
def bicim_ayarla(o: Oturum, sutunlar: list[str], bicim: str) -> str:
    _sutun_kontrol(o.df, sutunlar)
    for s in sutunlar:
        if bicim == "tarih":
            o.df[s] = pd.to_datetime(o.df[s], dayfirst=True, errors="coerce")
        else:
            o.df[s] = _sayiya_cevir(o.df[s])
        o.bicimler[s] = bicim
    return f"{', '.join(sutunlar)} → {bicim} biçimi."


# Çoklu dosya araçlarını kaydet (döngüsel içe aktarma olmasın diye en sonda).
from . import coklu  # noqa: E402,F401
