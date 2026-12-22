"""Çalışma kitabı üzerinde çalışan deterministik araçlar.

Yapay zeka hesap yapmaz; yalnızca bu araçları seçip parametre verir. Her araç `Calisma`
üzerindeki sayfaları değiştirir (veya bilgi verir) ve Türkçe bir sonuç mesajı döner.
Yeni araç eklemek için: fonksiyonu yazıp `@arac(...)` ile kaydetmek yeterli.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable

import inspect
from datetime import datetime

import numpy as np
import pandas as pd

from . import ifade, kod
from .calisma import Calisma, sutun_listesi
from .yardimci import (
    ascii_anahtar,
    AracHatasi,
    birlesik_anahtar,
    metin_mi,
    sayiya_cevir,
    sayisal_mi,
    sutun_bul,
    sutunlari_bul,
    tarihe_cevir,
    tr_buyuk,
    tr_sayi,
    tr_sira_anahtari,
)

__all__ = ["ARACLAR", "AracHatasi", "Calisma", "SoruGerekli", "calistir"]


class SoruGerekli(AracHatasi):
    """Araç, kullanıcıdan bir bilgi (ör. oran) gelmeden çalışamaz. Asistan tahmin etmez, bu soruyu sorar."""

    def __init__(self, soru: str):
        super().__init__(soru)
        self.soru = soru


# İşlem kaydında ve arayüzde görünen Türkçe işlem adları
ETIKETLER = {
    "kitap_bilgisi": "Sayfalar incelendi", "sayfa_onizle": "Tablo incelendi", "deger_dagilimi": "Değerler incelendi",
    "belge_oku": "Belge okundu", "belge_tablosunu_aktar": "Belgedeki tablo aktarıldı",
    "sayfa_olustur": "Sayfa oluşturuldu", "sayfa_sil": "Sayfa silindi", "sayfa_yeniden_adlandir": "Sayfa adı değişti",
    "sayfa_sirasi": "Sayfa sırası ayarlandı", "sutunlari_duzenle": "Sütunlar düzenlendi",
    "hesaplanan_sutun": "Hesaplama yapıldı", "kosullu_sutun": "Sınıflandırma yapıldı",
    "bul_degistir": "Değerler değiştirildi", "veri_temizle": "Veri temizlendi", "filtrele": "Süzme yapıldı",
    "satir_sil": "Satırlar silindi", "sirala": "Sıralandı", "satir_ekle": "Satır eklendi",
    "genisten_uzuna": "Tablo dönüştürüldü", "ara_toplam_ekle": "Ara toplamlar eklendi",
    "toplam_satiri": "Toplam satırı", "sayfalari_birlestir": "Sayfalar eşleştirildi",
    "alt_alta_birlestir": "Sayfalar birleştirildi", "sayfalara_bol": "Sayfalara bölündü",
    "bicim_ayarla": "Biçim ayarlandı", "yuvarla": "Yuvarlandı", "geri_al": "Geri alındı", "ozel_islem": "Özel işlem",
    "rapor_olustur": "Tablo hazırlandı", "sorgula": "Veri sorgulandı", "mukerrer_sil": "Mükerrer kayıtlar silindi",
    "mukerrer_bul": "Mükerrer kayıtlar arandı", "satirlari_tasi": "Satırlar taşındı",
    "oransal_dagit": "Oransal dağıtım yapıldı", "icmal_olustur": "İcmal hazırlandı",
    "tevkifat_hesapla": "Tevkifat hesaplandı", "hakedis_hesapla": "Hakediş hesaplandı",
    "tablo_karsilastir": "İki tablo karşılaştırıldı", "donem_karsilastir": "Dönem karşılaştırması yapıldı",
    "yazi_plani": "İş listesi çıkarıldı", "dosyaya_ozetle": "Diğer dosyaya özetlendi",
}
# Bu oranın üstünde satır etkileyen işlemlerde onay metnine ayrıca uyarı eklenir
TOPLU_UYARI_ORANI = 0.20


@dataclass
class Arac:
    ad: str
    aciklama: str
    parametreler: dict[str, Any]  # JSON şeması "properties"
    zorunlu: list[str]
    fonk: Callable[..., str]
    degistirir: bool = True  # False ise sadece bilgi verir

    def sema(self) -> dict[str, Any]:
        return {"type": "function", "function": {
            "name": self.ad, "description": self.aciklama,
            "parameters": {"type": "object", "properties": self.parametreler, "required": self.zorunlu},
        }}


ARACLAR: dict[str, Arac] = {}


def arac(ad, aciklama, parametreler=None, zorunlu=None, degistirir=True):
    def kaydet(fonk):
        ARACLAR[ad] = Arac(ad, aciklama, parametreler or {}, zorunlu or [], fonk, degistirir)
        return fonk
    return kaydet


def calistir(c: Calisma, ad: str, parametreler: dict[str, Any] | None = None, onayli: bool = False) -> str:
    """Bir aracı çalıştırır. Hata olursa çalışma kitabı değişmeden kalır.

    Satır silen veya mevcut değerleri değiştiren işlemler önce bir kopya üzerinde denenir; kullanıcı onayı yoksa
    (onayli=False) hiçbir şey değiştirilmez, `c.bekleyen` doldurulur ve önizleme metni döner.
    """
    if ad not in ARACLAR:
        raise AracHatasi(f"'{ad}' adında bir araç yok. Mevcut araçlar: {', '.join(ARACLAR)}")
    a = ARACLAR[ad]
    parametreler = {k: _tirnak_temizle(k, v) for k, v in dict(parametreler or {}).items() if v is not None}
    eksik = [p for p in a.zorunlu if p not in parametreler]
    if eksik:
        raise AracHatasi(f"'{ad}' için eksik parametre: {', '.join(eksik)}")
    imza = inspect.signature(a.fonk).parameters
    bilinmeyen = [k for k in parametreler if k not in imza]
    for k in bilinmeyen:
        parametreler.pop(k)
    ek = f"\n(Bilinmeyen parametre yok sayıldı: {', '.join(bilinmeyen)})" if bilinmeyen else ""
    if not a.degistirir:
        return _guvenli(a, c, parametreler) + ek
    # Değiştiren araçlar bir kopya üzerinde çalışır; başarılı olursa kopya asıl durum olur.
    from .onay import degisiklik_ozeti

    deneme = c.kopya()
    kimlikler = deneme.anlik()
    mesaj = _guvenli(a, deneme, parametreler) + ek
    _koruma_kontrol(c, deneme, kimlikler)
    for degisen in deneme.degisenler(kimlikler):
        deneme.formulleri_hesapla(degisen)
    if ad != "sayfa_olustur":
        _bos_sonuc_kontrol(c, deneme, deneme.degisenler(kimlikler))
    ozet = degisiklik_ozeti(c, deneme)
    if ozet.onay_gerekli and not onayli and ad != "geri_al":
        metin = ozet.metin(deneme.onizleme)
        c.bekleyen = {"arac": ad, "parametreler": dict(parametreler), "ozet": metin, "madde": c.madde}
        return f"ONAY BEKLENİYOR – henüz hiçbir şey değişmedi.\n{metin}"
    c.degisiklik_oncesi()
    kayit = {"Zaman": datetime.now().strftime("%d.%m.%Y %H:%M"), "Madde": c.madde or "",
             "İşlem": ETIKETLER.get(ad, ad), "Sayfa": ", ".join(deneme.degisenler(kimlikler)),
             "Etkilenen Satır": ozet.etkilenen, "Açıklama": ozet.kisa() or mesaj.splitlines()[0][:300]}
    kayit.update(deneme.kayit or {})
    deneme.islem_kaydi.append(kayit)
    deneme.onizleme = deneme.kayit = None
    c.durumu_al(deneme)
    c.bekleyen = None
    return mesaj


def _bos_sonuc_kontrol(c: Calisma, deneme: Calisma, degisen: list[str]) -> None:
    """Çok adımlı işlerde boş sayfa üretilmesin (H4) ve hiçbir işlem bir tabloyu tamamen silmesin (H1)."""
    for ad in degisen:
        if ad in deneme.sayfalar and deneme.sayfalar[ad].empty and ad in c.sayfalar and len(c.sayfalar[ad]):
            raise AracHatasi(f"Bu işlem '{ad}' sayfasındaki satırların TAMAMINI ({len(c.sayfalar[ad])} satır) "
                             "silerdi; uygulanmadı. Koşul büyük ihtimalle yanlış: silinecek satırları seçen koşulu "
                             "kontrol et (mükerrer kayıtlar için mukerrer_sil aracını kullan).")
        if ad in deneme.sayfalar and deneme.sayfalar[ad].empty and len(deneme.sayfalar[ad].columns):
            raise AracHatasi(f"İşlem sonucunda '{ad}' sayfası boş kaldı: koşula uyan satır yok. Koşulu ve sütun "
                             "değerlerini kontrol et (deger_dagilimi ile gerçek değerlere bakabilirsin).")


_FORMUL_PARAMETRELERI = {"kosul", "formul", "anahtar_kosul", "kod", "ifade"}


def _tirnak_temizle(ad: str, v):
    """Modelin değerleri fazladan tırnakla göndermesi ("'Giderler'", "`Matrah`") sık görülür; formül olmayan
    parametrelerde dıştaki tırnaklar atılır."""
    if ad in _FORMUL_PARAMETRELERI:
        return v
    if isinstance(v, str):
        s = v.strip()
        while len(s) >= 2 and s[0] == s[-1] and s[0] in "'\"`" and s[0] not in s[1:-1]:
            s = s[1:-1].strip()
        return s
    if isinstance(v, list):
        return [_tirnak_temizle(ad, x) for x in v]
    if isinstance(v, dict):
        return {k: _tirnak_temizle(k, x) for k, x in v.items()}
    return v


def _koruma_kontrol(c: Calisma, deneme: Calisma, kimlikler: dict[str, int]) -> None:
    for ad in c.korunan:
        if ad not in kimlikler:
            continue
        degisti = ad not in deneme.sayfalar or ad in deneme.degisenler(kimlikler)
        if degisti:
            raise AracHatasi(
                f"'{ad}' sayfası korunuyor: kullanıcı bu mesajda o sayfanın değişmesini istemedi. Kaynak verileri ve "
                "önceki çıktıları kendiliğinden değiştirme. Sonucu yeni bir sayfaya yaz (hedef_sayfa) ya da bu sayfanın "
                "değişmesi gerçekten gerekiyorsa kullanıcıya sor.")


def _guvenli(a: Arac, c: Calisma, parametreler: dict) -> str:
    try:
        return a.fonk(c, **parametreler)
    except AracHatasi:
        raise
    except TypeError as e:
        raise AracHatasi(f"'{a.ad}' parametreleri hatalı: {_turkce_hata(e)}") from e
    except Exception as e:  # noqa: BLE001 - modele ve kullanıcıya anlaşılır hata dönmek için
        raise AracHatasi(f"İşlem yapılamadı: {_turkce_hata(e)}") from e


def _turkce_hata(e: Exception) -> str:
    """Python/pandas hata metinlerini sade Türkçeye çevirir (teknik metin kullanıcıya gitmesin)."""
    import re as _re

    metin = str(e)
    if "already exists" in metin:
        ad = _re.search(r"insert (.+?), already", metin)
        return (f"'{ad.group(1) if ad else 'bir sütun'}' sütunu iki kez oluşuyor; aynı sütun hem gruplama hem değer "
                "olarak ya da iki kez seçilmiş olabilir.")
    if "1-dimensional" in metin or "Grouper" in metin:
        return "Aynı adlı birden fazla sütun var; aynı sütunu iki kez seçme."
    if isinstance(e, KeyError):
        return f"{metin.strip(chr(39))} adlı sütun veya değer bulunamadı."
    if "unexpected keyword argument" in metin:
        ad = _re.search(r"argument '(\w+)'", metin)
        return f"'{ad.group(1) if ad else ''}' diye bir ayar yok."
    if "missing" in metin and "required" in metin:
        return "Gerekli bir ayar eksik."
    if isinstance(e, (ValueError, TypeError)) and ("convert" in metin or "could not" in metin):
        return "Sayıya çevrilemeyen değerler var; sütunda metin olabilir."
    if isinstance(e, ZeroDivisionError):
        return "Sıfıra bölme oluştu."
    return "beklenmeyen bir durum oluştu; isteği farklı biçimde tekrar deneyin."


# --------------------------------------------------------------------------- #
# Şema parçaları
# --------------------------------------------------------------------------- #
_STR = {"type": "string"}
_STR_LISTE = {"type": "array", "items": {"type": "string"}}
_SAYFA = {"type": "string", "description": "Sayfa adı. Verilmezse aktif sayfa kullanılır."}
_HEDEF = {"type": "string", "description": "Sonucun yazılacağı YENİ sayfa adı (en fazla 31 karakter). "
          "Verilmezse kaynak sayfanın üzerine yazılır."}
_KOSUL = {"type": "string", "description": "Formül dilinde koşul, örn. `Tutar` > 10000 and `İl` == 'Konya'"}


def _ozet(df: pd.DataFrame, satir: int = 5) -> str:
    if df.empty:
        return "(boş tablo)"
    with pd.option_context("display.max_columns", 30, "display.width", 250, "display.max_colwidth", 40,
                           "display.float_format", tr_sayi):
        return df.head(satir).to_string(index=False)


def _sonuc(c: Calisma, ad: str, mesaj: str, onizleme: int = 3) -> str:
    df = c.sayfalar[ad]
    return f"{mesaj}\n'{ad}' sayfası: {len(df)} satır. Sütunlar: {', '.join(map(str, df.columns))}\n" \
           f"İlk satırlar:\n{_ozet(df, onizleme)}"


def _sayisallastir(df: pd.DataFrame, sutunlar: list[str]) -> pd.DataFrame:
    df = df.copy()
    for s in sutunlar:
        df[s] = sayiya_cevir(df[s])
    return df


# --------------------------------------------------------------------------- #
# Bilgi araçları (değiştirmez)
# --------------------------------------------------------------------------- #
@arac("kitap_bilgisi", "Tüm sayfaları, satır sayılarını, sütunları ve örnek değerleri listeler.", degistirir=False)
def kitap_bilgisi(c: Calisma) -> str:
    if not c.sayfalar:
        return "Çalışma kitabında sayfa yok."
    satirlar = []
    for ad, df in c.sayfalar.items():
        satirlar.append(f"'{ad}': {len(df)} satır")
        for s in df.columns:
            ornek = [str(v)[:30] for v in df[s].dropna().unique()[:3]]
            satirlar.append(f"   - {s} [{sutun_listesi(df[[s]]).split('[')[-1]} örnek: {ornek}")
    return "\n".join(satirlar)


@arac(
    "sayfa_onizle",
    "Bir sayfanın satırlarını gösterir; hiçbir şeyi değiştirmez. Koşul, sütun seçimi ve sıralama alır. "
    "'En yüksek/en düşük hangisi?' sorularında kullan: ör. sayfa='Harcama İcmali', siralama='Kasım', azalan=true, "
    "satir_sayisi=3.",
    {"sayfa": _SAYFA, "satir_sayisi": {"type": "integer", "description": "Varsayılan 10, en fazla 50"},
     "kosul": _KOSUL, "sutunlar": _STR_LISTE,
     "siralama": {"type": "string", "description": "Sıralanacak sütun"},
     "azalan": {"type": "boolean", "description": "Büyükten küçüğe (en yüksekler önce)"}},
    degistirir=False,
)
def sayfa_onizle(c: Calisma, sayfa: str | None = None, satir_sayisi: int = 10, kosul: str | None = None,
                 sutunlar: list[str] | None = None, siralama: str | None = None, azalan: bool = False) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    m = ifade.maske(df, kosul, ad)
    secili = df[m]
    if siralama:
        s = sutun_bul(df, siralama, ad)
        anahtar = sayiya_cevir(secili[s]) if sayisal_mi(secili[s]) else secili[s].map(tr_sira_anahtari)
        secili = secili.iloc[anahtar.reset_index(drop=True).sort_values(ascending=not azalan,
                                                                        na_position="last").index]
        if sutunlar and s not in sutunlari_bul(df, sutunlar, ad):
            sutunlar = list(sutunlar) + [s]
    if sutunlar:
        secili = secili[sutunlari_bul(df, sutunlar, ad)]
    n = max(1, min(int(satir_sayisi), 50))
    return f"'{ad}': koşula uyan {int(m.sum())} / {len(df)} satır. İlk {min(n, len(secili))}:\n{_ozet(secili, n)}"


@arac(
    "deger_dagilimi",
    "Bir sütundaki farklı değerleri ve kaç kez geçtiklerini (sayısal sütunda toplam/ortalama/min/maks) gösterir. "
    "Kategori adlarını (il, birim, kod) birebir öğrenmek için kullan.",
    {"sayfa": _SAYFA, "sutun": _STR, "en_fazla": {"type": "integer", "description": "Varsayılan 30"}},
    ["sutun"],
    degistirir=False,
)
def deger_dagilimi(c: Calisma, sutun: str, sayfa: str | None = None, en_fazla: int = 30) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    s = sutun_bul(df, sutun, ad)
    seri = df[s]
    satirlar = [f"'{ad}' / {s}: {seri.notna().sum()} dolu, {seri.isna().sum()} boş, {seri.nunique()} farklı değer."]
    if sayisal_mi(seri) and not pd.api.types.is_datetime64_any_dtype(seri):
        x = sayiya_cevir(seri)
        satirlar.append(f"Toplam {tr_sayi(x.sum())} | Ortalama {tr_sayi(x.mean())} | En küçük {tr_sayi(x.min())} | "
                        f"En büyük {tr_sayi(x.max())}")
    if pd.api.types.is_datetime64_any_dtype(seri):
        satirlar.append(f"Tarih aralığı: {seri.min():%d.%m.%Y} – {seri.max():%d.%m.%Y}")
    sayim = seri.value_counts(dropna=True).head(int(en_fazla))
    satirlar += [f"  {k!s}: {v}" for k, v in sayim.items()]
    return "\n".join(satirlar)


@arac(
    "belge_oku",
    "Yüklenen PDF/Word belgesini okur. tablo_no verilirse o tablonun içeriğini (satırlarıyla) gösterir. 'arama' "
    "verilirse sadece o kelimeyi içeren bölümleri getirir. Aksi halde metni ve tablo listesini gösterir; uzun "
    "belgede devamı için baslangic kullan.",
    {"belge": {"type": "string", "description": "Belge adı (dosya adı)"},
     "tablo_no": {"type": "integer", "description": "İçeriği gösterilecek tablo (1'den başlar)"},
     "arama": {"type": "string", "description": "Aranacak kelime (isteğe bağlı)"},
     "baslangic": {"type": "integer", "description": "Kaçıncı karakterden itibaren okunacak (varsayılan 0)"}},
    [],
    degistirir=False,
)
def belge_oku(c: Calisma, belge: str | None = None, tablo_no: int | None = None, arama: str | None = None,
              baslangic: int = 0) -> str:
    if not belge:
        if len(c.belgeler) != 1:
            raise AracHatasi("Hangi belge? Yüklü belgeler: " + (", ".join(c.belgeler) or "yok"))
        belge = next(iter(c.belgeler))
    b = _belge_bul(c, belge)
    if tablo_no:
        if not 1 <= int(tablo_no) <= len(b.tablolar):
            raise AracHatasi(f"{b.ad} içinde {len(b.tablolar)} tablo var; tablo_no 1–{len(b.tablolar)} olmalı.")
        t = b.tablolar[int(tablo_no) - 1]
        return (f"{b.ad} / Tablo {tablo_no}: {len(t)} satır × {len(t.columns)} sütun "
                f"(ilk {min(len(t), 40)} satır):\n{_ozet(t, 40)}")
    tablolar = belge_tablo_listesi(b, en_fazla=25)
    if arama:
        from .yardimci import tr_kucuk
        aranan = tr_kucuk(arama)
        paragraflar = [p for p in b.metin.split("\n") if aranan in tr_kucuk(p)]
        govde = "\n".join(paragraflar[:40]) or f"'{arama}' geçen bölüm bulunamadı."
    else:
        bas = max(0, int(baslangic))
        govde = b.metin[bas: bas + 8000]
        if len(b.metin) > bas + 8000:
            govde += f"\n[...devamı var: baslangic={bas + 8000} ile oku]"
    return f"{b.ozet()}\nTablolar:\n{tablolar}\n\n{govde}"


def belge_tablo_listesi(b, en_fazla: int = 25, sutun_karakter: int = 120) -> str:
    satirlar = []
    for i, t in enumerate(b.tablolar[:en_fazla], start=1):
        sutunlar = ", ".join(map(str, t.columns))
        if len(sutunlar) > sutun_karakter:
            sutunlar = sutunlar[:sutun_karakter] + "…"
        satirlar.append(f"  Tablo {i}: {len(t)} satır, sütunlar: {sutunlar}")
    if len(b.tablolar) > en_fazla:
        satirlar.append(f"  … toplam {len(b.tablolar)} tablo; diğerleri için belge_oku(tablo_no=…) kullan.")
    return "\n".join(satirlar) or "  (tablo yok)"


def _belge_bul(c: Calisma, ad: str):
    if ad in c.belgeler:
        return c.belgeler[ad]
    from .yardimci import ascii_anahtar
    for k, b in c.belgeler.items():
        if ascii_anahtar(k) == ascii_anahtar(ad) or ascii_anahtar(ad) in ascii_anahtar(k):
            return b
    raise AracHatasi(f"'{ad}' adında belge yok. Belgeler: {', '.join(c.belgeler) or 'yok'}")


# --------------------------------------------------------------------------- #
# Sayfa işlemleri
# --------------------------------------------------------------------------- #
@arac(
    "belge_tablosunu_aktar",
    "PDF/Word belgesindeki bir tabloyu yeni bir sayfaya aktarır (ör. yazıdaki istenen tablo şablonu).",
    {"belge": _STR, "tablo_no": {"type": "integer", "description": "1'den başlar"}, "hedef_sayfa": _STR},
    ["belge", "tablo_no", "hedef_sayfa"],
)
def belge_tablosunu_aktar(c: Calisma, belge: str, tablo_no: int, hedef_sayfa: str) -> str:
    b = _belge_bul(c, belge)
    if not 1 <= int(tablo_no) <= len(b.tablolar):
        raise AracHatasi(f"{b.ad} içinde {len(b.tablolar)} tablo var; tablo_no 1–{len(b.tablolar)} olmalı.")
    df = b.tablolar[int(tablo_no) - 1].copy()
    for s in df.columns:
        if sayisal_mi(df[s], 0.9) and df[s].notna().any():
            df[s] = sayiya_cevir(df[s])
    ad = c.yaz(hedef_sayfa, df)
    return _sonuc(c, ad, f"{b.ad} / Tablo {tablo_no} aktarıldı.")


@arac(
    "sayfa_olustur",
    "Boş sayfa (verilen sütun başlıklarıyla) veya bir sayfanın kopyasını oluşturur. Rapor hazırlamak için "
    "bunu değil rapor_olustur aracını kullan.",
    {"ad": _STR, "sutunlar": {**_STR_LISTE, "description": "Boş sayfa için sütun başlıkları"},
     "kaynak_sayfa": {"type": "string", "description": "Kopyalanacak sayfa (isteğe bağlı)"}},
    ["ad"],
)
def sayfa_olustur(c: Calisma, ad: str, sutunlar: list[str] | None = None, kaynak_sayfa: str | None = None) -> str:
    if kaynak_sayfa and sutunlar:
        raise AracHatasi("kaynak_sayfa ile sutunlar birlikte verilemez. Kaynaktan istenen sütunlarla tablo hazırlamak "
                         "için rapor_olustur aracını kullan.")
    if kaynak_sayfa:
        kaynak = c.sayfa_adi(kaynak_sayfa)
        df = c.sayfalar[kaynak].copy()
        ad = c.yaz(ad, df)
        c.bicimler[ad] = dict(c.bicimler.get(kaynak, {}))
        return _sonuc(c, ad, f"'{kaynak}' sayfası '{ad}' olarak kopyalandı.")
    ad = c.yaz(ad, pd.DataFrame(columns=list(sutunlar or [])))
    return f"'{ad}' sayfası oluşturuldu. Sütunlar: {', '.join(sutunlar or []) or '(yok)'}"


@arac("sayfa_sil", "Bir veya birden fazla sayfayı siler.", {"sayfalar": _STR_LISTE}, ["sayfalar"])
def sayfa_sil(c: Calisma, sayfalar: list[str]) -> str:
    if isinstance(sayfalar, str):
        sayfalar = [sayfalar]
    adlar = [c.sayfa_adi(s) for s in sayfalar]
    for ad in adlar:
        c.sil(ad)
    return f"Silindi: {', '.join(adlar)}. Kalan sayfalar: {', '.join(c.sayfalar) or 'yok'}"


@arac("sayfa_yeniden_adlandir", "Sayfanın adını değiştirir.", {"sayfa": _STR, "yeni_ad": _STR},
      ["sayfa", "yeni_ad"])
def sayfa_yeniden_adlandir(c: Calisma, sayfa: str, yeni_ad: str) -> str:
    eski = c.sayfa_adi(sayfa)
    yeni = c.yeniden_adlandir(eski, yeni_ad)
    return f"'{eski}' → '{yeni}'"


@arac("sayfa_sirasi", "Sayfaların Excel'deki sırasını belirler. Verilmeyen sayfalar sona eklenir.",
      {"sira": _STR_LISTE}, ["sira"])
def sayfa_sirasi(c: Calisma, sira: list[str]) -> str:
    adlar = [c.sayfa_adi(s) for s in sira]
    adlar += [s for s in c.sayfalar if s not in adlar]
    c.sayfalar = {s: c.sayfalar[s] for s in adlar}
    return f"Sayfa sırası: {', '.join(adlar)}"


# --------------------------------------------------------------------------- #
# Sütun işlemleri
# --------------------------------------------------------------------------- #
@arac(
    "sutunlari_duzenle",
    "Sütunları siler, yeniden adlandırır ve/veya sıralar (sil → yeniden_adlandir → sira). 'sira' verilirse sadece "
    "o sütunlar o sırada kalır; olmayan ad boş sütun olarak eklenir.",
    {"sayfa": _SAYFA, "sil": _STR_LISTE,
     "yeniden_adlandir": {"type": "object", "description": "Eski ad -> yeni ad, örn. {\"Tutar\": \"Net Tutar\"}"},
     "sira": {**_STR_LISTE, "description": "Son sütun listesi ve sırası (yeni adlarla)"},
     "hedef_sayfa": _HEDEF},
)
def sutunlari_duzenle(c: Calisma, sayfa: str | None = None, sil: list[str] | None = None,
                      yeniden_adlandir: dict[str, str] | None = None, sira: list[str] | None = None,
                      hedef_sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    bicim = dict(c.bicimler.get(ad, {}))
    notlar = []
    if sil:
        silinecek = sutunlari_bul(df, sil, ad)
        df = df.drop(columns=silinecek)
        notlar.append(f"silindi: {', '.join(silinecek)}")
    if yeniden_adlandir:
        eslesme = {}
        for k, v in yeniden_adlandir.items():
            if k == v:
                continue
            if k not in df.columns and v in df.columns:
                notlar.append(f"'{v}' sütunu zaten var, '{k}' yeniden adlandırması atlandı")
                continue
            eslesme[sutun_bul(df, k, ad)] = v
        df = df.rename(columns=eslesme)
        bicim = {eslesme.get(k, k): v for k, v in bicim.items()}
        notlar.append("yeniden adlandırıldı: " + ", ".join(f"{k} → {v}" for k, v in eslesme.items()))
    if sira:
        yeni_sira, eklenen = [], []
        for s in sira:
            try:
                yeni_sira.append(sutun_bul(df, s, ad))
            except AracHatasi:
                df[s] = None
                yeni_sira.append(s)
                eklenen.append(s)
        df = df[yeni_sira]
        notlar.append(f"sütun sırası ayarlandı ({len(yeni_sira)} sütun)")
        if eklenen:
            notlar.append(f"boş eklenen sütunlar: {', '.join(eklenen)}")
    hedef = c.yaz(hedef_sayfa or ad, df)
    c.bicimler[hedef] = {k: v for k, v in bicim.items() if k in df.columns}
    return _sonuc(c, hedef, "; ".join(notlar) or "Değişiklik yok.")


@arac(
    "hesaplanan_sutun",
    "Formülle yeni sütun ekler veya mevcut sütunu yeniden hesaplar (formül dili). "
    "Örn. `Tutar` * 0.20 | EGER(`Tutar` > 10000, 'Büyük', 'Küçük') | BIRLESTIR(`Kod`, ' - ', `Ad`)",
    {"sayfa": _SAYFA, "sutun": {"type": "string", "description": "Yeni (veya güncellenecek) sütun adı"},
     "formul": _STR,
     "kosul": {"type": "string", "description": "Verilirse formül sadece bu koşula uyan satırlara uygulanır; "
               "diğer satırlar mevcut değerini korur"},
     "konum": {"type": "string", "description": "Yeni sütun bu sütunun hemen sağına konur (isteğe bağlı)"}},
    ["sutun", "formul"],
)
def hesaplanan_sutun(c: Calisma, sutun: str, formul: str, sayfa: str | None = None, kosul: str | None = None,
                     konum: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    deger = ifade.sutun_yap(df, ifade.hesapla(df, formul, ad))
    try:
        hedef_sutun = sutun_bul(df, sutun, ad)
    except AracHatasi:
        hedef_sutun = sutun
    if kosul:
        m = ifade.maske(df, kosul, ad)
        mevcut = df[hedef_sutun] if hedef_sutun in df.columns else pd.Series([None] * len(df), index=df.index)
        deger = mevcut.where(~m, deger)
        etkilenen = int(m.sum())
    else:
        etkilenen = len(df)
    df[hedef_sutun] = deger.values
    sol = sutun_bul(df, konum, ad) if konum and hedef_sutun not in c.sayfalar[ad].columns else None
    if sol is not None and sol != hedef_sutun:  # model bazen konum olarak yeni sütunun kendisini yazıyor
        sutunlar = [s for s in df.columns if s != hedef_sutun]
        sutunlar.insert(sutunlar.index(sol) + 1, hedef_sutun)
        df = df[sutunlar]
    c.yaz(ad, df)
    return _sonuc(c, ad, f"'{hedef_sutun}' hesaplandı ({etkilenen} satır): {formul}")


@arac(
    "kosullu_sutun",
    "Kurallara göre değer atayan sütun ekler (sınıflandırma). Kurallar sırayla denenir, ilk uyan kazanır. "
    "Örn. kurallar=[{\"kosul\": \"`Tutar` >= 100000\", \"deger\": \"Büyük\"}, "
    "{\"kosul\": \"`Tutar` >= 10000\", \"deger\": \"Orta\"}], varsayilan=\"Küçük\". "
    "Değer bir formül olabilir: deger_formul_mu=true.",
    {"sayfa": _SAYFA, "sutun": _STR,
     "kurallar": {"type": "array", "items": {"type": "object", "properties": {
         "kosul": {"type": "string"}, "deger": {}}, "required": ["kosul", "deger"]}},
     "varsayilan": {"description": "Hiçbir kurala uymayanlar için değer"},
     "deger_formul_mu": {"type": "boolean"}},
    ["sutun", "kurallar"],
)
def kosullu_sutun(c: Calisma, sutun: str, kurallar: list[dict], sayfa: str | None = None,
                  varsayilan: Any = None, deger_formul_mu: bool = False) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    sonuc = pd.Series([varsayilan] * len(df), index=df.index, dtype=object)
    atanmis = pd.Series(False, index=df.index)
    sayimlar = []
    for kural in kurallar:
        m = ifade.maske(df, kural.get("kosul"), ad) & ~atanmis
        deger = kural.get("deger")
        if deger_formul_mu and isinstance(deger, str):
            deger = ifade.sutun_yap(df, ifade.hesapla(df, deger, ad))
            sonuc[m] = deger[m]
        else:
            sonuc[m] = deger
        atanmis |= m
        sayimlar.append(f"{kural.get('deger')}: {int(m.sum())}")
    df[sutun] = pd.Series(sonuc.values).infer_objects().values
    c.yaz(ad, df)
    return _sonuc(c, ad, f"'{sutun}' oluşturuldu. " + ", ".join(sayimlar)
                  + f", varsayılan ({varsayilan}): {int((~atanmis).sum())}")


@arac(
    "bul_degistir",
    "Sütunlardaki değerleri eşleme tablosuna göre değiştirir (ör. kod → ad, kısaltma → tam ad). "
    "tam_eslesme=false ise metnin içinde geçen parçalar değiştirilir.",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE,
     "eslesme": {"type": "object", "description": "Eski değer -> yeni değer"},
     "tam_eslesme": {"type": "boolean", "description": "Varsayılan true"}},
    ["sutunlar", "eslesme"],
)
def bul_degistir(c: Calisma, sutunlar: list[str], eslesme: dict, sayfa: str | None = None,
                 tam_eslesme: bool = True) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    toplam = 0
    for s in sutunlari_bul(df, sutunlar, ad):
        once = df[s].copy()
        if tam_eslesme:
            anahtarlar = {tr_buyuk(str(k)).strip(): v for k, v in eslesme.items()}
            df[s] = df[s].map(lambda v: anahtarlar.get(tr_buyuk(str(v)).strip(), v) if pd.notna(v) else v)
        else:
            metin = df[s].astype(str).where(df[s].notna())
            for k, v in eslesme.items():
                metin = metin.str.replace(str(k), str(v), regex=False)
            df[s] = metin
        toplam += int((once.astype(str) != df[s].astype(str)).sum())
    c.yaz(ad, df)
    return _sonuc(c, ad, f"{toplam} hücre değiştirildi.")


@arac(
    "veri_temizle",
    "Veri temizliği: bos_satirlari_sil | tekrarlari_sil | bosluklari_kirp | sayiya_cevir (metin '1.234,56' → sayı) "
    "| tarihe_cevir | buyuk_harf | bos_doldur ('deger' ile) | ustteki_ile_doldur (birleştirilmiş hücre boşlukları).",
    {"sayfa": _SAYFA, "islem": {"type": "string", "enum": [
        "bos_satirlari_sil", "tekrarlari_sil", "bosluklari_kirp", "sayiya_cevir", "tarihe_cevir", "buyuk_harf",
        "bos_doldur", "ustteki_ile_doldur"]},
     "sutunlar": {**_STR_LISTE, "description": "Verilmezse uygun tüm sütunlar"},
     "deger": {"description": "bos_doldur için"}},
    ["islem"],
)
def veri_temizle(c: Calisma, islem: str, sayfa: str | None = None, sutunlar: list[str] | None = None,
                 deger: Any = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    secili = sutunlari_bul(df, sutunlar, ad) if sutunlar else list(df.columns)
    once = len(df)
    if islem == "bos_satirlari_sil":
        df = df.dropna(how="all", subset=secili)
        df = df[~df[secili].astype(str).apply(lambda s: s.str.strip()).isin(["", "nan", "None"]).all(axis=1)]
        mesaj = f"{once - len(df)} boş satır silindi."
    elif islem == "tekrarlari_sil":
        df = df.drop_duplicates(subset=secili)
        mesaj = f"{once - len(df)} tekrar eden satır silindi."
    elif islem == "bosluklari_kirp":
        for s in secili:
            if metin_mi(df[s]):
                df[s] = df[s].map(lambda v: " ".join(v.split()) if isinstance(v, str) else v)
        mesaj = "Fazla boşluklar temizlendi."
    elif islem == "sayiya_cevir":
        cevrilen = []
        for s in secili:
            if metin_mi(df[s]) and (sutunlar or sayisal_mi(df[s])):
                df[s] = sayiya_cevir(df[s])
                cevrilen.append(s)
        mesaj = f"Sayıya çevrildi: {', '.join(cevrilen) or 'uygun sütun yok'}"
    elif islem == "tarihe_cevir":
        for s in secili:
            df[s] = tarihe_cevir(df[s])
        mesaj = f"Tarihe çevrildi: {', '.join(secili)}"
    elif islem == "buyuk_harf":
        for s in secili:
            df[s] = df[s].map(lambda v: tr_buyuk(v) if isinstance(v, str) else v)
        mesaj = "Büyük harfe çevrildi."
    elif islem == "bos_doldur":
        df[secili] = df[secili].fillna(deger)
        mesaj = f"Boş hücreler '{deger}' ile dolduruldu."
    elif islem == "ustteki_ile_doldur":
        df[secili] = df[secili].ffill()
        mesaj = "Boş hücreler üstteki değerle dolduruldu."
    else:
        raise AracHatasi(f"Bilinmeyen işlem: {islem}")
    c.yaz(ad, df)
    return _sonuc(c, ad, mesaj)


# --------------------------------------------------------------------------- #
# Satır işlemleri
# --------------------------------------------------------------------------- #
@arac(
    "filtrele",
    "TEK sayfada koşula uyan satırları bırakır; hedef_sayfa verilirse kaynak değişmez. Birden fazla sayfadan "
    "liste veya belirli sütunlarla liste için rapor_olustur kullan. "
    "Örn. `Tutar` > 10000 | ICERIR(`Açıklama`, 'kira') | BOS(`VKN`)",
    {"sayfa": _SAYFA, "kosul": _STR, "hedef_sayfa": _HEDEF},
    ["kosul"],
)
def filtrele(c: Calisma, kosul: str, sayfa: str | None = None, hedef_sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    m = ifade.maske(df, kosul, ad)
    hedef = c.yaz(hedef_sayfa or ad, df[m].copy())
    if hedef != ad:
        c.bicimler[hedef] = dict(c.bicimler.get(ad, {}))
    return _sonuc(c, hedef, f"{len(df)} satırdan {int(m.sum())} satır koşula uydu.")


@arac(
    "satir_sil",
    "Koşula uyan satırları siler (filtrelemenin tersi).",
    {"sayfa": _SAYFA, "kosul": _STR},
    ["kosul"],
)
def satir_sil(c: Calisma, kosul: str, sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    m = ifade.maske(df, kosul, ad)
    c.yaz(ad, df[~m].copy())
    return _sonuc(c, ad, f"{int(m.sum())} satır silindi.")


@arac(
    "sirala",
    "Sayfayı bir veya birden fazla sütuna göre sıralar.",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE,
     "azalan": {"type": "array", "items": {"type": "boolean"},
                "description": "Her sütun için true=büyükten küçüğe. Tek değer de verilebilir."}},
    ["sutunlar"],
)
def sirala(c: Calisma, sutunlar: list[str], sayfa: str | None = None, azalan: Any = False) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    secili = sutunlari_bul(df, sutunlar, ad)
    if not isinstance(azalan, list):
        azalan = [bool(azalan)] * len(secili)
    azalan = (azalan + [azalan[-1] if azalan else False] * len(secili))[:len(secili)]
    anahtar = df.copy()
    for s in secili:
        if metin_mi(anahtar[s]) and sayisal_mi(anahtar[s]):
            anahtar[s] = sayiya_cevir(anahtar[s])
    sira = anahtar.sort_values(secili, ascending=[not a for a in azalan], kind="stable",
                               key=tr_sira_anahtari).index
    c.yaz(ad, df.loc[sira])
    return _sonuc(c, ad, "Sıralandı: " + ", ".join(f"{s} ({'azalan' if a else 'artan'})"
                                                   for s, a in zip(secili, azalan)))


@arac(
    "satir_ekle",
    "Sayfanın sonuna (veya başına) elle satır ekler. satirlar: [{\"Sütun\": değer, ...}]",
    {"sayfa": _SAYFA, "satirlar": {"type": "array", "items": {"type": "object"}},
     "basa": {"type": "boolean", "description": "true ise başa ekler"}},
    ["satirlar"],
)
def satir_ekle(c: Calisma, satirlar: list[dict], sayfa: str | None = None, basa: bool = False) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    def coz(k):
        try:
            return sutun_bul(df, k, ad)
        except AracHatasi:
            return k

    yeni = pd.DataFrame([{coz(k): v for k, v in s.items()} for s in satirlar]) if satirlar else pd.DataFrame()
    birlesik = pd.concat([yeni, df] if basa else [df, yeni], ignore_index=True)
    c.yaz(ad, birlesik[list(df.columns) + [s for s in birlesik.columns if s not in df.columns]])
    return _sonuc(c, ad, f"{len(yeni)} satır eklendi.")


# --------------------------------------------------------------------------- #
# Özetleme ve yeniden şekillendirme
# --------------------------------------------------------------------------- #
_ISLEMLER = {"topla": "sum", "ortalama": "mean", "say": "count", "en_buyuk": "max", "en_kucuk": "min",
             "farkli_say": "nunique", "ilk": "first"}


def _dogal_sira(seri: pd.Series, degerler: list) -> list:
    from .yardimci import AY_ADLARI
    if all(str(d) in AY_ADLARI for d in degerler):
        return sorted(degerler, key=lambda d: AY_ADLARI.index(str(d)))
    # Kaynaktaki ilk görülme sırası
    gorulme = {v: i for i, v in enumerate(pd.unique(seri.dropna()))}
    if all(d in gorulme for d in degerler) and not pd.api.types.is_numeric_dtype(seri):
        return sorted(degerler, key=lambda d: gorulme[d])
    return degerler


@arac(
    "genisten_uzuna",
    "Yan yana sütunları (ör. Ocak, Şubat, Mart) alt alta satırlara çevirir (pivotun tersi).",
    {"sayfa": _SAYFA, "sabit_sutunlar": _STR_LISTE,
     "acilacak_sutunlar": {**_STR_LISTE, "description": "Verilmezse sabit olmayan tüm sütunlar"},
     "degisken_adi": {"type": "string", "description": "Örn. 'Ay'"},
     "deger_adi": {"type": "string", "description": "Örn. 'Tutar'"}, "hedef_sayfa": _HEDEF},
    ["sabit_sutunlar", "degisken_adi", "deger_adi"],
)
def genisten_uzuna(c: Calisma, sabit_sutunlar: list[str], degisken_adi: str, deger_adi: str,
                   sayfa: str | None = None, acilacak_sutunlar: list[str] | None = None,
                   hedef_sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    sabit = sutunlari_bul(df, sabit_sutunlar, ad)
    acilacak = sutunlari_bul(df, acilacak_sutunlar, ad) if acilacak_sutunlar else [
        s for s in df.columns if s not in sabit]
    sonuc = df.melt(id_vars=sabit, value_vars=acilacak, var_name=degisken_adi, value_name=deger_adi)
    hedef = c.yaz(hedef_sayfa or ad, sonuc)
    return _sonuc(c, hedef, f"{len(acilacak)} sütun alt alta çevrildi.")


@arac(
    "ara_toplam_ekle",
    "Bir sütundaki her grup bitiminde ara toplam satırı ekler (ör. her birimin altına 'Birim Toplamı'). "
    "Tablo önce o sütuna göre sıralanır. Genel toplam için toplam_satiri aracını kullan.",
    {"sayfa": _SAYFA, "grup_sutunu": _STR, "toplanacak_sutunlar": _STR_LISTE,
     "etiket": {"type": "string", "description": "Varsayılan '<grup> Toplamı'"}, "hedef_sayfa": _HEDEF},
    ["grup_sutunu", "toplanacak_sutunlar"],
)
def ara_toplam_ekle(c: Calisma, grup_sutunu: str, toplanacak_sutunlar: list[str], sayfa: str | None = None,
                    etiket: str | None = None, hedef_sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    g = sutun_bul(df, grup_sutunu, ad)
    toplanan = sutunlari_bul(df, toplanacak_sutunlar, ad)
    df = _sayisallastir(df, toplanan)
    parcalar = []
    for deger, parca in df.groupby(g, sort=False, dropna=False):
        parcalar.append(parca)
        satir = {s: parca[s].sum() for s in toplanan}
        satir[g] = f"{deger} {etiket or 'Toplamı'}"
        parcalar.append(pd.DataFrame([satir]))
    sonuc = pd.concat(parcalar, ignore_index=True)[list(df.columns)]
    hedef = c.yaz(hedef_sayfa or ad, sonuc)
    return _sonuc(c, hedef, f"{df[g].nunique()} grup için ara toplam eklendi.")


@arac(
    "toplam_satiri",
    "Sayfanın en altına genel toplam satırı ekler (veya kaldir=true ile kaldırır). Toplam satırı veriyle "
    "karışmaz; sıralama/filtreden sonra da en altta ve güncel kalır.",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE, "etiket": {"type": "string", "description": "Varsayılan 'TOPLAM'"},
     "kaldir": {"type": "boolean"}},
)
def toplam_satiri(c: Calisma, sayfa: str | None = None, sutunlar: list[str] | None = None,
                  etiket: str = "TOPLAM", kaldir: bool = False) -> str:
    ad = c.sayfa_adi(sayfa)
    if kaldir:
        c.toplamlar.pop(ad, None)
        return f"'{ad}' sayfasındaki toplam satırı kaldırıldı."
    df = c.sayfalar[ad]
    sayisal = [s for s in df.columns if pd.api.types.is_numeric_dtype(df[s]) and not _kod_gibi(s)
               and ascii_anahtar(s) not in ("sirano", "sira")]
    secili, atlanan = [], []
    for s in sutunlar or []:
        try:
            secili.append(sutun_bul(df, s, ad))
        except AracHatasi:
            atlanan.append(s)
    if not secili:
        secili = sayisal
    if not secili:
        raise AracHatasi("Toplanacak sayısal sütun bulunamadı; 'sutunlar' parametresini verin.")
    c.toplamlar[ad] = {"sutunlar": secili, "etiket": etiket}
    satir = c.toplam_satiri(ad) or {}
    ek = f" (sayfada olmayan sütunlar atlandı: {', '.join(atlanan)})" if atlanan else ""
    return (f"'{ad}' toplam satırı: " + ", ".join(f"{k} = {tr_sayi(v)}" for k, v in satir.items() if k in secili)
            + ek)


def _kod_gibi(sutun: str) -> bool:
    from .yardimci import kod_sutunu_mu
    return kod_sutunu_mu(sutun) or "oran" in str(sutun).lower() or "%" in str(sutun)


# --------------------------------------------------------------------------- #
# Birden fazla sayfa
# --------------------------------------------------------------------------- #
@arac(
    "sayfalari_birlestir",
    "İki sayfayı ortak anahtar sütunla yan yana birleştirir (DÜŞEYARA gibi), ör. anahtarlar={\"Birim Kodu\": "
    "\"Kod\"}, getirilecek_sutunlar=[\"Birim Adı\"]. tur: sol (varsayılan) | ic | tam | eslesmeyen (solda olup "
    "sağda karşılığı olmayan satırlar).",
    {"sol_sayfa": _STR, "sag_sayfa": _STR,
     "anahtarlar": {"type": "object", "description": "Sol sayfadaki sütun -> sağ sayfadaki karşılığı"},
     "getirilecek_sutunlar": {**_STR_LISTE, "description": "Sağ sayfadan alınacak sütunlar (verilmezse hepsi)"},
     "tur": {"type": "string", "enum": ["sol", "ic", "tam", "eslesmeyen"]}, "hedef_sayfa": _HEDEF},
    ["sol_sayfa", "sag_sayfa", "anahtarlar"],
)
def sayfalari_birlestir(c: Calisma, sol_sayfa: str, sag_sayfa: str, anahtarlar: dict[str, str],
                        getirilecek_sutunlar: list[str] | None = None, tur: str = "sol",
                        hedef_sayfa: str | None = None) -> str:
    sol_ad, sag_ad = c.sayfa_adi(sol_sayfa), c.sayfa_adi(sag_sayfa)
    A, B = c.sayfalar[sol_ad], c.sayfalar[sag_ad]
    # Ters verilmiş eşlemeyi düzelt
    try:
        sol_s = sutunlari_bul(A, list(anahtarlar), sol_ad)
        sag_s = sutunlari_bul(B, list(anahtarlar.values()), sag_ad)
    except AracHatasi:
        try:
            sol_s = sutunlari_bul(A, list(anahtarlar.values()), sol_ad)
            sag_s = sutunlari_bul(B, list(anahtarlar), sag_ad)
        except AracHatasi:
            sutunlari_bul(A, list(anahtarlar), sol_ad)
            sutunlari_bul(B, list(anahtarlar.values()), sag_ad)
            raise
    getir = sutunlari_bul(B, getirilecek_sutunlar, sag_ad) if getirilecek_sutunlar else [
        s for s in B.columns if s not in sag_s]
    sol = A.copy()
    sol["__anahtar"] = birlesik_anahtar(A, sol_s)
    sag = B[sag_s + [s for s in getir if s not in sag_s]].copy()
    sag["__anahtar"] = birlesik_anahtar(B, sag_s)
    tekrar = int(sag["__anahtar"].duplicated(keep=False).sum())
    notlar = []
    if tur in ("sol", "ic", "eslesmeyen") and tekrar:
        sag = sag.drop_duplicates("__anahtar", keep="first")
        notlar.append(f"UYARI: '{sag_ad}' sayfasında aynı anahtar birden fazla kez geçiyor ({tekrar} satır); "
                      "ilk eşleşen kullanıldı.")
    if tur == "eslesmeyen":
        m = ~sol["__anahtar"].isin(set(sag["__anahtar"]) - {""})
        sonuc = A[m.values].copy()
        hedef = c.yaz(hedef_sayfa or sol_ad, sonuc)
        return _sonuc(c, hedef, f"'{sol_ad}' sayfasındaki {len(A)} satırdan {len(sonuc)} tanesinin "
                                f"'{sag_ad}' sayfasında karşılığı yok.")
    # Sağdan gelen sütunlar soldakiyle çakışırsa ayırt et
    yeniden = {s: (f"{s} ({sag_ad})" if s in sol.columns else s) for s in getir}
    sag_getir = sag[["__anahtar"] + getir].rename(columns=yeniden)
    nasil = {"sol": "left", "ic": "inner", "tam": "outer"}.get(tur)
    if nasil is None:
        raise AracHatasi("tur: sol | ic | tam | eslesmeyen olmalı.")
    if tur == "tam":
        sag_getir = sag.rename(columns=yeniden)
        sag_getir = sag_getir[[s for s in sag_getir.columns if s == "__anahtar" or s not in sol.columns
                               or s in yeniden.values()]]
    birlesik = sol.merge(sag_getir, on="__anahtar", how=nasil, indicator=True)
    eslesmeyen = int((birlesik["_merge"] == "left_only").sum())
    birlesik = birlesik.drop(columns=["__anahtar", "_merge"])
    if tur == "sol":
        bos = (sol["__anahtar"] == "").sum()
        notlar.append(f"{len(A) - eslesmeyen} satır eşleşti, {eslesmeyen} satırın karşılığı yok"
                      + (f" ({bos} satırda anahtar boş)" if bos else "") + ".")
    hedef = c.yaz(hedef_sayfa or sol_ad, birlesik)
    c.bicimler[hedef] = dict(c.bicimler.get(sol_ad, {}))
    return _sonuc(c, hedef, " ".join(notlar) or f"Birleştirildi ({len(birlesik)} satır).")


@arac(
    "alt_alta_birlestir",
    "Birden fazla sayfayı alt alta tek sayfada toplar (ör. Ekim + Kasım, şube sayfaları). Sütunlar ada göre "
    "hizalanır. kaynak_sutunu verilirse her satırın hangi sayfadan geldiği yazılır (ör. 'Ay').",
    {"sayfalar": _STR_LISTE, "hedef_sayfa": _STR,
     "kaynak_sutunu": {"type": "string", "description": "Örn. 'Ay' veya 'Kaynak' (isteğe bağlı)"},
     "eslesme": {"type": "object", "description": "Farklı adlı aynı sütunlar: {\"Cari Adı\": \"Cari\"} (isteğe bağlı)"}},
    ["sayfalar", "hedef_sayfa"],
)
def alt_alta_birlestir(c: Calisma, sayfalar: list[str], hedef_sayfa: str, kaynak_sutunu: str | None = None,
                       eslesme: dict[str, str] | None = None) -> str:
    adlar = [c.sayfa_adi(s) for s in sayfalar]
    if len(adlar) < 2:
        raise AracHatasi("En az iki sayfa verin.")
    parcalar = []
    for ad in adlar:
        df = c.sayfalar[ad].rename(columns=eslesme or {})
        if kaynak_sutunu:
            df = df.copy()
            df.insert(0, kaynak_sutunu, ad)
        parcalar.append(df)
    sonuc = pd.concat(parcalar, ignore_index=True)
    ilk = set(parcalar[0].columns)
    farkli = sorted({s for p in parcalar[1:] for s in p.columns} ^ ilk)
    hedef = c.yaz(hedef_sayfa, sonuc)
    c.bicimler[hedef] = {k: v for ad in adlar for k, v in c.bicimler.get(ad, {}).items()}
    mesaj = f"{len(adlar)} sayfa birleştirildi ({len(sonuc)} satır)."
    if farkli:
        mesaj += (f" UYARI: Bazı sayfalarda olmayan sütunlar var ({', '.join(map(str, farkli))}); "
                  "o satırlarda boş kaldı. Aynı bilgiyse 'eslesme' ile hizala.")
    return _sonuc(c, hedef, mesaj)


@arac(
    "sayfalara_bol",
    "Bir sütunun her farklı değeri için ayrı sayfa oluşturur (ör. her birim için ayrı sayfa).",
    {"sayfa": _SAYFA, "sutun": _STR,
     "on_ek": {"type": "string", "description": "Sayfa adlarının başına eklenecek metin (isteğe bağlı)"}},
    ["sutun"],
)
def sayfalara_bol(c: Calisma, sutun: str, sayfa: str | None = None, on_ek: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad]
    s = sutun_bul(df, sutun, ad)
    degerler = list(pd.unique(df[s].dropna()))
    if len(degerler) > 60:
        raise AracHatasi(f"{len(degerler)} farklı değer var; bu kadar sayfa oluşturmak uygun değil.")
    olusan = []
    for d in degerler:
        yeni = f"{on_ek or ''}{d}"
        for k in '[]:*?/\\':
            yeni = yeni.replace(k, "-")
        olusan.append(c.yaz(yeni[:31], df[df[s] == d].copy()))
        c.bicimler[olusan[-1]] = dict(c.bicimler.get(ad, {}))
    c.aktif = ad
    return f"{len(olusan)} sayfa oluşturuldu: {', '.join(olusan)}"


# --------------------------------------------------------------------------- #
# Biçim
# --------------------------------------------------------------------------- #
@arac(
    "bicim_ayarla",
    "Excel çıktısında sütun görünümünü ayarlar: para (1.234,56 ₺), sayi (1.234,56), tamsayi (1.234), "
    "yuzde (%18), tarih (gg.aa.yyyy), metin (kodların başındaki sıfırlar korunur).",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE,
     "bicim": {"type": "string", "enum": ["para", "sayi", "tamsayi", "yuzde", "tarih", "metin"]}},
    ["sutunlar", "bicim"],
)
def bicim_ayarla(c: Calisma, sutunlar: list[str], bicim: str, sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    secili = sutunlari_bul(df, sutunlar, ad)
    for s in secili:
        if bicim == "tarih":
            df[s] = tarihe_cevir(df[s])
        elif bicim in ("para", "sayi", "tamsayi", "yuzde"):
            df[s] = sayiya_cevir(df[s])
        c.bicimler.setdefault(ad, {})[s] = bicim
    c.yaz(ad, df)
    return f"'{ad}': {', '.join(secili)} → {bicim}"


@arac(
    "yuvarla",
    "Sayısal sütunları belirtilen basamağa yuvarlar (değerin kendisi değişir).",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE, "basamak": {"type": "integer"}},
    ["sutunlar", "basamak"],
)
def yuvarla(c: Calisma, sutunlar: list[str], basamak: int, sayfa: str | None = None) -> str:
    ad = c.sayfa_adi(sayfa)
    df = c.sayfalar[ad].copy()
    secili = sutunlari_bul(df, sutunlar, ad)
    for s in secili:
        df[s] = sayiya_cevir(df[s]).round(int(basamak))
    c.yaz(ad, df)
    return f"'{ad}': {', '.join(secili)} {basamak} basamağa yuvarlandı."


@arac(
    "geri_al",
    "Kullanıcı açıkça 'geri al' / 'önceki hale dön' derse, bir önceki sohbet turundaki duruma döner.",
    degistirir=False,
)
def geri_al(c: Calisma) -> str:
    if not c.geri_al():
        return "Geri alınacak bir işlem yok."
    return f"Bir önceki duruma dönüldü. Sayfalar: {', '.join(c.sayfalar)}"


# --------------------------------------------------------------------------- #
# Esnek işlem (son çare)
# --------------------------------------------------------------------------- #
@arac(
    "ozel_islem",
    "SON ÇARE: hazır araçlarla yapılamayan işler için pandas kodu. `sayfalar` sözlüğü ({ad: DataFrame}), pd, np "
    "hazır; import ve dosya erişimi yasak. Sonucu yaz: sayfalar['Yeni'] = df. print() çıktısı sana döner.",
    {"aciklama": {"type": "string", "description": "Kodun ne yaptığı, kullanıcıya gösterilir (Türkçe, kısa)"},
     "kod": _STR},
    ["aciklama", "kod"],
)
def ozel_islem(c: Calisma, aciklama: str, kod: str) -> str:
    once = set(c.sayfalar)
    yeni, cikti = kod_calistir(c.sayfalar, kod)
    for ad in list(c.sayfalar):
        if ad not in yeni:
            c.sil(ad)
    degisen = []
    for ad, df in yeni.items():
        if ad not in once or not df.equals(c.sayfalar.get(ad)):
            gercek = c.yaz(str(ad)[:31], df)
            degisen.append(gercek)
    satirlar = [f"Özel işlem: {aciklama}"]
    if cikti:
        satirlar.append(f"Çıktı:\n{cikti}")
    satirlar.append(f"Değişen/yeni sayfalar: {', '.join(degisen) or 'yok'}. "
                    f"Silinen: {', '.join(sorted(once - set(yeni))) or 'yok'}")
    for ad in degisen[:3]:
        satirlar.append(f"'{ad}': {len(c.sayfalar[ad])} satır, sütunlar: {', '.join(map(str, c.sayfalar[ad].columns))}"
                        f"\n{_ozet(c.sayfalar[ad], 3)}")
    return "\n".join(satirlar)


def kod_calistir(sayfalar, kaynak):
    return kod.calistir(sayfalar, kaynak)


# Az kullanılan araçlar modele gösterilmez (bağlamı küçük tutmak için); ozel_islem bu işleri de yapabilir.
GIZLI_ARACLAR = {"kitap_bilgisi", "sayfa_sirasi", "genisten_uzuna", "yuvarla", "sayfa_olustur"}

# Rapor aracını kaydet ve listenin başına al (modelin ilk gördüğü araç olsun)
from . import rapor  # noqa: E402,F401
from . import alan_araclari, baglanti  # noqa: E402,F401

# Modelin önce gördüğü araçlar: muhasebeye özgü olanlar, sonra genel rapor aracı, sonra diğerleri
_ONCELIKLI = ["mukerrer_sil", "satirlari_tasi", "oransal_dagit", "icmal_olustur", "tevkifat_hesapla",
              "hakedis_hesapla", "tablo_karsilastir", "donem_karsilastir", "rapor_olustur", "sorgula"]
_digerleri = {k: v for k, v in ARACLAR.items() if k not in _ONCELIKLI}
_oncelikli = {k: ARACLAR[k] for k in _ONCELIKLI if k in ARACLAR}
ARACLAR.clear()
ARACLAR.update(_oncelikli)
ARACLAR.update(_digerleri)

# Numpy uyarılarını (boş dilim ortalaması vb.) modele taşımayalım
np.seterr(all="ignore")
