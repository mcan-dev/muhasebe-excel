"""İki Excel dosyasını bağlama: bir dosyadaki çok satırlı kayıtlar (kişi, firma…) diğer dosyada kişi başına TEK satır.

Bağlantı hangi dosyanın hangi sütunlarından özet çıkarıldığını tutar; kaynak dosya değişince özet aynı kuralla yeniden
hesaplanır (oturum.py). Hesabın tamamı burada, modelsiz yapılır. Yön tektir: kaynak → özet; bir toplam satırlara geri
dağıtılamayacağı için özetteki rakamlar elle değiştirilirse bir sonraki eşitlemede kaynaktan yeniden hesaplanır.
Özet sayfasına elle eklenen sütunlar (ör. "Not") kişiyle birlikte korunur.
"""
from __future__ import annotations

import io
import json
from collections import Counter
from decimal import Decimal
from pathlib import Path

import pandas as pd

from . import config, klasor
from .alan_araclari import D, kurus, tl
from .calisma import Calisma, KaynakSayfa
from .tools import _SAYFA, _STR, _STR_LISTE, SoruGerekli, arac
from .yardimci import (AracHatasi, ascii_anahtar, kod_sutunu_mu, metin_mi, sayiya_cevir, sutun_bul, tr_kucuk, tr_sira)

BOS_KISI = "(Adı boş satırlar)"
_KIMLIK = ("tckn", "tckimlik", "tcno", "tcnumara", "kimlikno", "sicil", "personelno", "vkn", "vergino")
KAYIT_DOSYASI = "baglantilar.json"


# --------------------------------------------------------------------------- #
# Hesap
# --------------------------------------------------------------------------- #
def _bos(v) -> bool:
    return v is None or v is pd.NaT or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == ""


def _metin(v) -> str:
    if _bos(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def _anahtarlar(adlar: list[str], kimlikler: list[str]) -> list[tuple[str, str]]:
    """Kişiyi tanıtan anahtar: harf büyüklüğü ve boşluk farkı sayılmaz. Kimlik/sicil sütunu varsa aynı adlı iki ayrı
    kişi ayrı kalır; kimliği boş satır, o adda tek kimlik varsa ona aittir."""
    adk = [tr_kucuk(a) for a in adlar]
    kimlik_of: dict[str, set[str]] = {}
    for a, k in zip(adk, kimlikler):
        if k:
            kimlik_of.setdefault(a, set()).add(k)
    return [(a, k or (next(iter(kimlik_of[a])) if len(kimlik_of.get(a, ())) == 1 else ""))
            for a, k in zip(adk, kimlikler)]


def kisi_tablosu(df: pd.DataFrame, b: dict) -> tuple[pd.DataFrame, dict]:
    """Kaynaktaki satırları kişi başına tek satıra indirir. `b["sutunlar"]`: alan → özet sayfasındaki sütun adı."""
    for s in [*b["grup"], *b["tutarlar"], *[x for x in (b["kimlik"], b["islem"]) if x]]:
        if s not in df.columns:
            raise AracHatasi(f"'{b['kaynak']}' dosyasında artık '{s}' sütunu yok")
    adlar = [" ".join(p for p in (_metin(v) for v in satir) if p)
             for satir in df[b["grup"]].itertuples(index=False, name=None)]
    kimlikler = [_metin(v) for v in df[b["kimlik"]]] if b["kimlik"] else [""] * len(df)
    tutarlar = [[D(v) for v in df[t]] for t in b["tutarlar"]]
    islemler = [_metin(v) for v in df[b["islem"]]] if b["islem"] else []
    # Tümüyle boş satırlar kişi sayılmaz; tutarı olup adı boş satır ayrı gösterilir ki toplam eksik kalmasın
    satirlar = [i for i in range(len(df)) if adlar[i] or kimlikler[i] or any(t[i] for t in tutarlar)]
    anahtar = _anahtarlar(adlar, kimlikler)
    gruplar: dict[tuple[str, str], list[int]] = {}
    for i in satirlar:
        gruplar.setdefault(anahtar[i], []).append(i)
    alan = b["sutunlar"]
    cikti, birlesen = [], []
    for k in sorted(gruplar, key=lambda k: (not k[0], tr_sira(k[0]), k[1])):
        idx = gruplar[k]
        yazimlar = Counter(adlar[i] for i in idx)
        satir = {alan["kisi"]: yazimlar.most_common(1)[0][0] or BOS_KISI}
        if len(yazimlar) > 1:
            birlesen.append(" = ".join(yazimlar))
        if "kimlik" in alan:
            satir[alan["kimlik"]] = k[1]
        if "sayi" in alan:
            satir[alan["sayi"]] = len(idx)
        if "islem" in alan:
            sayim = Counter(islemler[i] or "(boş)" for i in idx)
            satir[alan["islem"]] = ", ".join(f"{ad} ({n})" for ad, n in sayim.most_common())
        for j, t in enumerate(b["tutarlar"]):
            satir[alan[f"tutar:{t}"]] = float(kurus(sum((tutarlar[j][i] for i in idx), Decimal("0"))))
        cikti.append(satir)
    bilgi = {"kisi": len(cikti), "satir": len(satirlar), "birlesen": birlesen,
             "adsiz": sum(len(v) for k, v in gruplar.items() if not k[0])}
    return pd.DataFrame(cikti, columns=list(alan.values())), bilgi


def mevcutla_birlestir(yeni: pd.DataFrame, mevcut: pd.DataFrame, b: dict) -> pd.DataFrame:
    """Özet sayfasının sütun sırasını ve kullanıcının elle eklediği sütunları (ör. Not) korur."""
    ek = [s for s in mevcut.columns if s not in yeni.columns]
    alan = b["sutunlar"]
    if ek and alan["kisi"] in mevcut.columns:
        def anahtar(df):
            kim = [_metin(v) for v in df[alan["kimlik"]]] if alan.get("kimlik") in df.columns else [""] * len(df)
            return _anahtarlar([_metin(v) for v in df[alan["kisi"]]], kim)
        eski = dict(zip(anahtar(mevcut), mevcut[ek].to_dict("records")))
        yeni = yeni.copy()
        bulunan = [eski.get(k, {}) for k in anahtar(yeni)]
        for s in ek:
            yeni[s] = pd.Series([x.get(s) for x in bulunan], index=yeni.index, dtype=object).infer_objects()
    return yeni[[s for s in mevcut.columns if s in yeni.columns] + [s for s in yeni.columns if s not in mevcut.columns]]


def ayni_mi(a: pd.DataFrame, b: pd.DataFrame) -> bool:
    from .onay import _normal

    def sade(df):
        return [tuple("" if _bos(v) else _normal(v) for v in s) for s in df.itertuples(index=False, name=None)]
    return list(a.columns) == list(b.columns) and len(a) == len(b) and sade(a) == sade(b)


# --------------------------------------------------------------------------- #
# Hedef dosya
# --------------------------------------------------------------------------- #
def bos_dosya_sablonu(veri: bytes) -> tuple[str, int, dict[str, int]] | None:
    """Verisi olmayan Excel'de yalnızca sütun başlıkları yazılıysa: (sayfa adı, başlık satırı, başlık → sütun no)."""
    from openpyxl import load_workbook

    for ws in load_workbook(io.BytesIO(veri)).worksheets:
        dolu = [(r, {c: v for c, v in enumerate(s, 1) if not _bos(v)})
                for r, s in enumerate(ws.iter_rows(values_only=True), 1)]
        dolu = [x for x in dolu if len(x[1]) >= 2]
        if dolu:
            r, hucreler = dolu[-1]
            basliklar = {_metin(v): c for c, v in hucreler.items()}
            if len(basliklar) == len(hucreler):
                return ws.title, r, basliklar
    return None


def bos_dosyalar(c: Calisma) -> list[str]:
    return [d for d in c.dosyalar if not any(c.sayfa_dosyasini_bul(s) == d for s in c.sayfalar)]


def _hedef_bul(c: Calisma, hedef: str | None, kaynak_dosya: str | None) -> str:
    adaylar = [d for d in c.dosyalar if d != kaynak_dosya]
    if hedef:
        ist = klasor.sadelestir(hedef)
        for d in adaylar:
            if ist in (klasor.sadelestir(d), klasor.sadelestir(Path(d).stem)):
                return d
        if kaynak_dosya and ist in (klasor.sadelestir(kaynak_dosya), klasor.sadelestir(Path(kaynak_dosya).stem)):
            hedef = None  # model kaynağı hedef sandı: aşağıdaki kuralla bul
        else:
            raise SoruGerekli(f"Özeti yazacağım **{hedef}** dosyasını bulamadım. Klasörde böyle bir Excel dosyası varsa "
                              "adını tam yazın; yoksa Excel'de boş bir dosya oluşturup bu klasöre kaydedin.")
    boslar = [d for d in bos_dosyalar(c) if d != kaynak_dosya]
    if len(boslar) == 1:
        return boslar[0]
    if len(adaylar) == 1:
        return adaylar[0]
    raise SoruGerekli("Özeti hangi Excel dosyasına yazayım? Dosyanın adını yazın (dosya bu klasörde olmalı; boş bir "
                      "Excel olabilir).")


def _alanlari_esle(b: dict, basliklar: list[str]) -> tuple[dict[str, str], list[str]]:
    """Boş dosyada hazır başlıklar varsa hesaplanan alanları onlara yerleştirir. Dönen: alan → başlık, boş kalanlar."""
    kalan = list(basliklar)
    alan: dict[str, str] = {}

    def al(ad: str, uygun) -> None:
        s = next((x for x in kalan if uygun(ascii_anahtar(x))), None)
        if s is not None:
            alan[ad] = s
            kalan.remove(s)

    varsayilan = b["sutunlar"]
    for ad, s in varsayilan.items():  # birebir aynı adlar önce
        al(ad, lambda x, s=s: x == ascii_anahtar(s))
    for t in b["tutarlar"]:
        if f"tutar:{t}" not in alan:
            al(f"tutar:{t}", lambda x, t=t: x == ascii_anahtar(t) or (ascii_anahtar(t) in x and "toplam" in x))
    if "kimlik" in varsayilan and "kimlik" not in alan:
        al("kimlik", lambda x: any(k in x for k in _KIMLIK))
    if "sayi" not in alan:
        al("sayi", lambda x: any(k in x for k in ("adet", "aded", "sayi")))
    if "kisi" not in alan:
        al("kisi", lambda x: any(k in x for k in ("adsoyad", "adisoyadi", "kisi", "personel", "isim", "firma", "unvan"))
           or x in ("ad", "adi"))
    if "islem" in varsayilan and "islem" not in alan:
        al("islem", lambda x: "islem" in x or "aciklama" in x or "tur" in x)
    eksik_tutar = [t for t in b["tutarlar"] if f"tutar:{t}" not in alan]
    if len(eksik_tutar) == 1:
        al(f"tutar:{eksik_tutar[0]}", lambda x: "toplam" in x or "tutar" in x)
    for ad, s in varsayilan.items():  # kişi ve tutarlar her durumda yazılır; sayı/işlem yalnız istenmişse
        if ad not in alan and (ad in ("kisi", "kimlik") or ad.startswith("tutar:")):
            alan[ad] = s
    return {ad: alan[ad] for ad in varsayilan if ad in alan}, kalan


# --------------------------------------------------------------------------- #
# Araç
# --------------------------------------------------------------------------- #
def _grup_sutunlari(df: pd.DataFrame, istenen, sayfa: str) -> list[str]:
    istenen = [istenen] if isinstance(istenen, str) else [x for x in (istenen or []) if x]
    ad = next((s for s in df.columns if ascii_anahtar(s) in ("ad", "adi", "isim")), None)
    soyad = next((s for s in df.columns if ascii_anahtar(s) in ("soyad", "soyadi", "soyisim")), None)
    try:
        grup = [sutun_bul(df, s, sayfa) for s in istenen]
    except AracHatasi:
        kisi = [s for s in df.columns if any(k in ascii_anahtar(s) for k in ("adsoyad", "adisoyadi", "kisi", "personel"))
                and not kod_sutunu_mu(s)]
        if ad and soyad:
            grup = [ad, soyad]
        elif len(kisi) == 1 and any(k in ascii_anahtar(" ".join(map(str, istenen))) for k in ("ad", "kisi", "personel",
                                                                                             "isim")):
            grup = kisi
        else:
            raise
    if not grup:
        raise AracHatasi("grup_sutunu ver: satırları teke indirilecek sütun (ör. 'Ad Soyad').")
    if ad and soyad and (ad in grup or soyad in grup):  # ad ve soyad ayrı sütunlarda: yalnız ada göre toplama
        grup = [ad, soyad]
    return list(dict.fromkeys(grup))


def _tutar_sutunlari(df: pd.DataFrame, istenen, haric: list[str], sayfa: str) -> list[str]:
    if istenen:
        istenen = [istenen] if isinstance(istenen, str) else istenen
        secilen = [s for s in dict.fromkeys(sutun_bul(df, x, sayfa) for x in istenen) if s not in haric]
        for s in secilen:
            if not pd.api.types.is_numeric_dtype(df[s]) and sayiya_cevir(df[s]).notna().sum() < df[s].notna().sum():
                raise AracHatasi(f"'{s}' sütununda sayı olmayan değerler var; toplanamaz.")
        return secilen
    return [s for s in df.columns if s not in haric and pd.api.types.is_numeric_dtype(df[s])
            and not pd.api.types.is_bool_dtype(df[s]) and not kod_sutunu_mu(s) and "%" not in str(s)
            and not any(k in ascii_anahtar(s) for k in ("oran", "birimfiyat", "yuzde"))]


def _islem_sutunu(df: pd.DataFrame, istenen: str | None, haric: list[str], sayfa: str) -> str | None:
    if istenen:
        s = sutun_bul(df, istenen, sayfa)
        return None if s in haric else s
    for anahtar in ("islem", "tur", "tip", "cins"):
        for s in df.columns:
            if s not in haric and anahtar in ascii_anahtar(s) and metin_mi(df[s]) and not kod_sutunu_mu(s) \
                    and df[s].nunique() <= 30:
                return s
    return None


@arac(
    "dosyaya_ozetle",
    "Bir Excel'deki çok satırlı kayıtları kişi (veya firma vb.) başına TEK satıra indirip BAŞKA bir Excel dosyasına "
    "yazar (işlem sayısı ve tutar toplamları) ve iki dosyayı bağlar: kaynak değişince özet kendiliğinden güncellenir. "
    "Örn. grup_sutunu='Ad Soyad', hedef_dosya='ozet.xlsx'. Hedef dosya boş olabilir.",
    {"grup_sutunu": {"type": "string", "description": "Teke indirilecek sütun, ör. 'Ad Soyad'"},
     "hedef_dosya": {"type": "string", "description": "Özetin yazılacağı Excel dosyasının adı"},
     "sayfa": _SAYFA,
     "toplanacak_sutunlar": {**_STR_LISTE, "description": "Verilmezse bütün tutar sütunları toplanır"},
     "islem_sutunu": {**_STR, "description": "İşlem türü sütunu (isteğe bağlı)"}},
    ["grup_sutunu"],
)
def dosyaya_ozetle(c: Calisma, grup_sutunu, hedef_dosya: str | None = None, sayfa: str | None = None,
                   toplanacak_sutunlar=None, islem_sutunu: str | None = None) -> str:
    if not c.sayfalar:
        raise AracHatasi("Çalışma kitabında veri olan sayfa yok.")
    hedef_aday = None
    if hedef_dosya:
        ist = klasor.sadelestir(hedef_dosya)
        hedef_aday = next((d for d in c.dosyalar if ist in (klasor.sadelestir(d), klasor.sadelestir(Path(d).stem))), None)
    if sayfa:
        ad = c.sayfa_adi(sayfa)
    else:  # kaynak: hedef dışındaki dosyaların en çok satırlı sayfası
        ozetler = {b["hedef"] for b in c.baglantilar}
        adaylar = [s for s in c.sayfalar if c.sayfa_dosyasini_bul(s) not in {hedef_aday, None}]
        adaylar = [s for s in adaylar if c.sayfa_dosyasini_bul(s) not in ozetler] or adaylar or list(c.sayfalar)
        ad = max(adaylar, key=lambda s: len(c.sayfalar[s]))
    df = c.sayfalar[ad]
    kaynak = c.sayfa_dosyasini_bul(ad)
    if kaynak is None:
        raise AracHatasi(f"'{ad}' sayfası bir Excel dosyasından gelmiyor; kaynak dosyadaki sayfayı ver.")
    hedef = _hedef_bul(c, hedef_dosya, kaynak)
    if any(b["kaynak"] == hedef and b["hedef"] == kaynak for b in c.baglantilar):
        raise AracHatasi(f"{kaynak} zaten {hedef} dosyasından özetleniyor; iki dosya birbirinin özeti olamaz.")

    grup = _grup_sutunlari(df, grup_sutunu, ad)
    kimlik = next((s for s in df.columns if s not in grup and any(k in ascii_anahtar(s) for k in _KIMLIK)), None)
    haric = grup + ([kimlik] if kimlik else [])
    tutarlar = _tutar_sutunlari(df, toplanacak_sutunlar, haric, ad)
    islem = _islem_sutunu(df, islem_sutunu, haric + tutarlar, ad)
    kisi_adi = grup[0] if len(grup) == 1 else ("Ad Soyad" if "soyad" in ascii_anahtar(grup[1]) else " / ".join(grup))
    alan = {"kisi": kisi_adi, **({"kimlik": kimlik} if kimlik else {}), "sayi": "İşlem Sayısı",
            **({"islem": "Yapılan İşlemler"} if islem else {}),
            **{f"tutar:{t}": t if "toplam" in ascii_anahtar(t) else f"Toplam {t}" for t in tutarlar}}
    b = {"kaynak": kaynak, "kaynak_sayfa": c.dosyadaki_adi(ad), "hedef": hedef, "grup": grup, "kimlik": kimlik,
         "tutarlar": tutarlar, "islem": islem, "sutunlar": alan}

    onceki = next((x for x in c.baglantilar if x["hedef"] == hedef and x["kaynak"] == kaynak
                   and x["kaynak_sayfa"] == b["kaynak_sayfa"] and x["grup"] == grup), None)
    mevcut = c.dosya_sayfasi(hedef, onceki["hedef_sayfa"]) if onceki else None
    sablon = bos_dosya_sablonu(c.dosyalar[hedef]) if hedef in bos_dosyalar(c) else None
    bos_kalan: list[str] = []
    if onceki and mevcut:
        b["sutunlar"] = {**alan, **{k: v for k, v in onceki["sutunlar"].items() if k in alan}}
    elif sablon:
        b["sutunlar"], bos_kalan = _alanlari_esle(b, list(sablon[2]))
    tablo, bilgi = kisi_tablosu(df, b)
    if tablo.empty:
        raise AracHatasi(f"'{ad}' sayfasında özetlenecek satır yok.")
    if mevcut:
        yer = c.yaz(mevcut, mevcutla_birlestir(tablo, c.sayfalar[mevcut], b))
    elif sablon:
        baslik_sayfasi, satir, basliklar = sablon
        tablo = mevcutla_birlestir(tablo, pd.DataFrame(columns=list(basliklar)), b)
        yer = c.yaz(_bos_ad(c, baslik_sayfasi, hedef), tablo)
        c.kaynaklar[yer] = KaynakSayfa(dosya=hedef, orijinal_ad=baslik_sayfasi, acilis_adi=yer, baslik_satiri=satir, ilk_veri=satir + 1,
                                       son_satir=satir, sutunlar=dict(basliklar))
    else:
        yer = c.yaz(_bos_ad(c, "Kişi Özeti" if _kisi_mi(kisi_adi) else f"{kisi_adi} Özeti", hedef), tablo)
    c.sayfa_dosyasi[yer] = hedef
    b["hedef_sayfa"] = c.dosyadaki_adi(yer)
    toplanan = [s for k, s in b["sutunlar"].items() if k == "sayi" or k.startswith("tutar:")]
    if not (yer in c.kaynaklar and c.kaynaklar[yer].alt_satirlar):
        c.toplamlar[yer] = {"sutunlar": toplanan, "etiket": "GENEL TOPLAM"}
    c.bicimler.setdefault(yer, {}).update({s: "tamsayi" if k == "sayi" else "sayi"
                                           for k, s in b["sutunlar"].items() if s in toplanan})
    from .calisma import tablo_imzasi
    b["imza"] = tablo_imzasi(df)
    c.baglantilar = [x for x in c.baglantilar if x is not onceki] + [b]

    s_kisi = b["sutunlar"]["kisi"]
    tutar_adlari = [b["sutunlar"][f"tutar:{t}"] for t in tutarlar]
    kisiler = c.sayfalar[yer]
    sayilar = _satir_sayilari(df, b)
    sicil = b["sutunlar"].get("kimlik")
    adlar = [f"{k} ({sicil} {_metin(kisiler[sicil].iloc[i])})" if sicil and _metin(kisiler[sicil].iloc[i]) else k
             for i, k in enumerate(kisiler[s_kisi].head(20))]
    liste = "\n".join(f"- {k}: {sayilar[i]} işlem" + "".join(f", {t} {tl(kisiler[t].iloc[i])}" for t in tutar_adlari)
                      for i, k in enumerate(adlar))
    if len(kisiler) > 20:
        liste += f"\n- … ve {len(kisiler) - 20} kişi daha"
    genel = "".join(f", {t} {tl(sum((D(v) for v in kisiler[t]), Decimal('0')))}" for t in tutar_adlari)
    notlar = ""
    if bilgi["birlesen"]:
        notlar += "\nNOT: Şu farklı yazımlar aynı kişi sayıldı: " + "; ".join(bilgi["birlesen"][:10]) + "."
    if bilgi["adsiz"]:
        notlar += f"\nUYARI: {bilgi['adsiz']} satırda ad boş; '{BOS_KISI}' satırında ayrıca gösterildi."
    if bos_kalan:
        notlar += f"\nNOT: Şu başlıklar için kaynakta karşılık bulunamadı, boş bırakıldı: {', '.join(bos_kalan)}."
    c.kayit = {"Sayfa": yer, "Açıklama": f"{kaynak} dosyasındaki {bilgi['satir']} satır, {bilgi['kisi']} satıra indirildi ({kisi_adi} "
                           f"bazında). Kaynak değişince bu sayfa yeniden hesaplanır."}
    return (f"{kaynak} dosyasındaki {bilgi['satir']} işlem satırı, {hedef} dosyasının '{yer}' sayfasında "
            f"{bilgi['kisi']} satıra indirildi:\n{liste}\nGenel toplam: {bilgi['satir']} işlem{genel}{notlar}\n"
            f"İki dosya bağlandı: {kaynak} değişince {hedef} kendiliğinden güncellenir.")


def _satir_sayilari(df: pd.DataFrame, b: dict) -> list[int]:
    return list(kisi_tablosu(df, {**b, "sutunlar": {"kisi": "k", "sayi": "n",
                                                    **{f"tutar:{t}": f"t{i}" for i, t in enumerate(b["tutarlar"])}}})[0]["n"])


def _kisi_mi(baslik: str) -> bool:
    return any(k in ascii_anahtar(baslik) for k in ("adsoyad", "adisoyadi", "kisi", "personel", "isim", "calisan"))


def _bos_ad(c: Calisma, ad: str, dosya: str) -> str:
    """Açık dosyalardaki sayfa adlarıyla çakışmayan ad."""
    adaylar = [ad[:31], f"{Path(dosya).stem[:15]}-{ad}"[:31], *(f"{ad[:27]} {i}" for i in range(2, 100))]
    varolan = {tr_kucuk(s) for s in c.sayfalar}
    return next(a for a in adaylar if tr_kucuk(a) not in varolan)


# --------------------------------------------------------------------------- #
# Kayıt: bağlantılar 'Yeni iş' ve yeniden başlatmadan sonra da sürer (yalnız dosya ve sütun adları tutulur)
# --------------------------------------------------------------------------- #
def _oku() -> dict:
    try:
        return json.loads((config.KAYIT_KLASORU / KAYIT_DOSYASI).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def yukle(klasor_yolu: Path) -> list[dict]:
    return _oku().get(str(klasor_yolu), [])


def sakla(klasor_yolu: Path, baglantilar: list[dict]) -> None:
    hepsi = _oku()
    if hepsi.get(str(klasor_yolu), []) == baglantilar:
        return
    hepsi[str(klasor_yolu)] = baglantilar
    if not baglantilar:
        hepsi.pop(str(klasor_yolu))
    try:
        config.KAYIT_KLASORU.mkdir(parents=True, exist_ok=True)
        klasor.guvenli_yaz(config.KAYIT_KLASORU / KAYIT_DOSYASI,
                           json.dumps(hepsi, ensure_ascii=False, indent=1).encode("utf-8"))
    except (OSError, klasor.DosyaKilitli):
        pass
