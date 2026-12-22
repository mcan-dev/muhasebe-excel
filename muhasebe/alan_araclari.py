"""Muhasebeye özgü araçlar: mükerrer, taşıma, oransal dağıtım, icmal, tevkifat, hakediş, karşılaştırmalar.

Tüm tutarlar Decimal ile hesaplanır ve kuruşa (0,01) yuvarlanır (yarım yukarı). Oranlar yazıdan ya da
kullanıcının mesajından gelmelidir; ikisinde de geçmeyen bir oran verilirse araç çalışmaz, soru sorulur.
"""
from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

import pandas as pd

from . import ifade
from .calisma import Calisma
from .onay import kimlik_sutunu, satir_tanimi, tutar_sutunu
from .tools import SoruGerekli, _SAYFA, _STR, _STR_LISTE, _KOSUL, _sonuc, arac
from .yardimci import (AracHatasi, kod_sutunu_mu, ascii_anahtar, sayiya_cevir, sutun_bul, sutunlari_bul, tr_kucuk, tr_sayi,
                       tr_sira)

KURUS = Decimal("0.01")


def D(v) -> Decimal:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return Decimal("0")
    if isinstance(v, Decimal):
        return v
    if isinstance(v, str):
        s = sayiya_cevir(pd.Series([v])).iloc[0]
        return Decimal("0") if pd.isna(s) else Decimal(str(s))
    return Decimal(str(float(v))) if isinstance(v, float) else Decimal(str(v))


def kurus(d: Decimal) -> Decimal:
    return d.quantize(KURUS, rounding=ROUND_HALF_UP)


def tl(d) -> str:
    return tr_sayi(float(kurus(D(d))))


def yuzde(o: Decimal) -> str:
    """Decimal oran → '%6', '%7,5', '%90'"""
    return "%" + format((o * 100).normalize(), "f").replace(".", ",")


# --------------------------------------------------------------------------- #
# Ortak yardımcılar
# --------------------------------------------------------------------------- #
def _sayfa_df(c: Calisma, sayfa: str | None) -> tuple[str, pd.DataFrame]:
    if not sayfa:
        # Ana veri sayfası: Excel'den gelen en büyük tablo
        adaylar = [a for a in c.sayfalar if a in c.kaynaklar] or list(c.sayfalar)
        if not adaylar:
            raise AracHatasi("Çalışma kitabında sayfa yok.")
        sayfa = max(adaylar, key=lambda a: len(c.sayfalar[a])) if c.aktif not in adaylar else c.aktif
    ad = c.sayfa_adi(sayfa)
    return ad, c.sayfalar[ad]


def _tutar(df: pd.DataFrame, istenen: str | None, sayfa: str) -> str:
    if istenen:
        return sutun_bul(df, istenen, sayfa)
    s = tutar_sutunu(df)
    if s is None:
        raise AracHatasi(f"'{sayfa}' sayfasında tutar sütunu bulunamadı; tutar_sutunu parametresini ver.")
    return s


def _maske(df: pd.DataFrame, kosul: str | None, sayfa: str) -> pd.Series:
    m = ifade.maske(df, kosul, sayfa)
    return m.reindex(df.index, fill_value=False).astype(bool)


def _uyan_yok_hatasi(df: pd.DataFrame, kosul: str) -> AracHatasi:
    ipucu = []
    for s in df.columns:
        if s in kosul and not pd.api.types.is_numeric_dtype(df[s]):
            degerler = ", ".join(map(str, df[s].dropna().unique()[:12]))
            ipucu.append(f"'{s}' değerleri: {degerler}")
    return AracHatasi(f"Koşula uyan satır yok ({kosul}). " + " | ".join(ipucu))


_ORAN_DESENI = re.compile(
    r"(\d+)\s*/\s*(\d+)|%\s*(\d+(?:[.,]\d+)?)|(\d+(?:[.,]\d+)?)\s*%|yüzde\s*(\d+(?:[.,]\d+)?)|"
    r"(\d+(?:[.,]\d+)?)\s*(?:puan|oranında)|(0[.,]\d+)", re.IGNORECASE)


def oran_coz(oran) -> Decimal:
    """'9/10', '%90', '90%', 'yüzde 6', '0,06', 0.06, 6 (→ %6) → Decimal oran."""
    if isinstance(oran, (int, float)) and not isinstance(oran, bool):
        d = Decimal(str(oran))
        return d / 100 if d > 1 else d
    metin = str(oran).strip().lower().replace("yuzde", "yüzde")
    m = _ORAN_DESENI.search(metin)
    if not m:
        try:
            d = Decimal(metin.replace(",", "."))
        except InvalidOperation as e:
            raise AracHatasi(f"Oran anlaşılamadı: '{oran}'. Örnek: '9/10', '%6', '0,06'.") from e
        return d / 100 if d > 1 else d
    a, b, y1, y2, y3, p, k = m.groups()
    if a:
        return Decimal(a) / Decimal(b)
    sayi = y1 or y2 or y3 or p
    if sayi:
        return Decimal(sayi.replace(",", ".")) / 100
    return Decimal(k.replace(",", "."))


def kaynaktaki_oranlar(c: Calisma) -> set[Decimal]:
    """Yüklenen yazılarda ve kullanıcının mesajlarında geçen tüm oranlar."""
    metinler = [b.metin for b in c.belgeler.values()] + list(c.kullanici_metinleri)
    oranlar = set()
    for metin in metinler:
        metin = re.sub(r"(\d)\s+(\d)(?=\s*'|\s*’|\b)", r"\1\2", metin)  # OCR: "9/1 0" → "9/10"
        for m in _ORAN_DESENI.finditer(metin.lower().replace("yuzde", "yüzde")):
            try:
                oranlar.add(oran_coz(m.group(0)).normalize())
            except AracHatasi:
                pass
    return oranlar


def _oran_dogrula(c: Calisma, oran, ne: str) -> Decimal:
    if oran is None or str(oran).strip() == "":
        raise SoruGerekli(f"{ne} oranı nedir? (Yazıda veya mesajınızda bulamadım.)")
    d = oran_coz(oran)
    if d.normalize() not in kaynaktaki_oranlar(c):
        raise SoruGerekli(f"{ne} için hangi oranı uygulayayım? ({oran} oranı yazıda veya mesajınızda geçmiyor; "
                          "tahminle hesap yapmıyorum.)")
    return d


# --------------------------------------------------------------------------- #
# 1) Mükerrer kayıtlar
# --------------------------------------------------------------------------- #
@arac(
    "mukerrer_sil",
    "Mükerrer (birden fazla kez yazılmış) satırları siler, her birinden ilkini bırakır. Önce kullanıcıya hangi "
    "satırların silineceği gösterilip onay alınır. Varsayılan: tüm sütunları aynı olan satırlar. sutunlar "
    "verilirse (ör. ['Fatura No','Tedarikçi']) sadece bu sütunlara göre aynı olanlar mükerrer sayılır.",
    {"sayfa": _SAYFA, "sutunlar": {**_STR_LISTE, "description": "Mükerrerliği belirleyen sütunlar (isteğe bağlı)"}},
)
def mukerrer_sil(c: Calisma, sayfa: str | None = None, sutunlar: list[str] | None = None) -> str:
    ad, df = _sayfa_df(c, sayfa)
    secili = sutunlari_bul(df, sutunlar, ad) if sutunlar else list(df.columns)
    tekrar = df.duplicated(subset=secili, keep="first")
    if not tekrar.any():
        return f"'{ad}' sayfasında mükerrer satır yok; hiçbir şey silinmedi."
    silinen = [satir_tanimi(df, df.loc[i]) for i in df.index[tekrar]]
    c.sayfalar[ad] = df[~tekrar].reset_index(drop=True)
    c.aktif = ad
    c.kayit = {"Etkilenen Satır": len(silinen), "Açıklama": f"Mükerrer satır silindi: {', '.join(silinen)}"}
    c.onizleme = (f"'{ad}' sayfasında {len(silinen)} mükerrer satır bulundu. {len(silinen)} satır silinecek "
                  f"(her kaydın ilki kalacak): {', '.join(silinen[:10])}")
    return (f"'{ad}' sayfasından {len(silinen)} mükerrer satır silindi: {', '.join(silinen[:10])}. "
            f"Kalan satır: {len(c.sayfalar[ad])}.")


@arac(
    "mukerrer_bul",
    "Mükerrer satırları sadece listeler, silmez.",
    {"sayfa": _SAYFA, "sutunlar": _STR_LISTE},
    degistirir=False,
)
def mukerrer_bul(c: Calisma, sayfa: str | None = None, sutunlar: list[str] | None = None) -> str:
    ad, df = _sayfa_df(c, sayfa)
    secili = sutunlari_bul(df, sutunlar, ad) if sutunlar else list(df.columns)
    tekrar = df.duplicated(subset=secili, keep="first")
    if not tekrar.any():
        return f"'{ad}' sayfasında mükerrer satır yok."
    return f"'{ad}' sayfasında {int(tekrar.sum())} mükerrer satır var: " + ", ".join(
        satir_tanimi(df, df.loc[i]) for i in df.index[tekrar][:20])


# --------------------------------------------------------------------------- #
# 2) Satırları başka sayfaya taşıma
# --------------------------------------------------------------------------- #
@arac(
    "satirlari_tasi",
    "Koşula uyan satırları kaynak sayfadan çıkarıp başka bir sayfaya (yoksa oluşturur) TAŞIR ve her satıra "
    "gerekçe yazar. Ör. temsil-ağırlama giderlerini 'Kabul Edilmeyen' sayfasına taşımak: kosul=\"`Gider Türü` "
    "== 'Temsil Ağırlama'\", hedef_sayfa='Kabul Edilmeyen', gerekce='...'. Onay alınır.",
    {"sayfa": _SAYFA, "kosul": _KOSUL, "hedef_sayfa": _STR,
     "gerekce": {"type": "string", "description": "Taşınan satırlara yazılacak gerekçe (yazıdaki ifadeyle)"},
     "gerekce_sutunu": {"type": "string", "description": "Varsayılan 'Gerekçe'"}},
    ["kosul", "hedef_sayfa", "gerekce"],
)
def satirlari_tasi(c: Calisma, kosul: str, hedef_sayfa: str, gerekce: str, sayfa: str | None = None,
                   gerekce_sutunu: str = "Gerekçe") -> str:
    ad, df = _sayfa_df(c, sayfa)
    m = _maske(df, kosul, ad)
    if not m.any():
        raise _uyan_yok_hatasi(df, kosul)
    # Model maddenin tamamını gerekçe diye yazabiliyor ('X gerekçesiyle birlikte ... taşınacaktır.')
    gerekce = re.sub(r"\s+gerekçesi(?:yle|\b).*?(?:cak|cek)t[ıi]r\W*$", "", str(gerekce), flags=re.S).strip().rstrip(".")
    if not str(gerekce).strip():
        raise SoruGerekli("Taşınan satırlara hangi gerekçeyi yazayım?")
    tasinan = df[m].copy()
    tasinan[gerekce_sutunu] = str(gerekce).strip()
    tanimlar = [satir_tanimi(df, df.loc[i]) for i in df.index[m]]
    mevcut = next((s for s in c.sayfalar if ascii_anahtar(s) == ascii_anahtar(hedef_sayfa)), None)
    if mevcut and mevcut != ad:
        tasinan = pd.concat([c.sayfalar[mevcut], tasinan], ignore_index=True)
    c.sayfalar[ad] = df[~m].reset_index(drop=True)
    hedef = c.yaz(mevcut or hedef_sayfa, tasinan.reset_index(drop=True))
    c.kayit = {"Etkilenen Satır": int(m.sum()),
               "Açıklama": f"{', '.join(tanimlar)} → '{hedef}' sayfasına taşındı. Gerekçe: {gerekce}"}
    c.onizleme = (f"'{ad}' sayfasından {int(m.sum())} satır '{hedef}' sayfasına taşınacak: {', '.join(tanimlar)}. "
                  f"Gerekçe sütununa yazılacak: \"{gerekce}\"")
    return (f"{int(m.sum())} satır '{ad}' sayfasından '{hedef}' sayfasına taşındı: {', '.join(tanimlar)}. "
            f"Gerekçe: {gerekce}. '{ad}' sayfasında {len(c.sayfalar[ad])} satır kaldı.")


# --------------------------------------------------------------------------- #
# 3) Oransal dağıtım
# --------------------------------------------------------------------------- #
def _anahtari_istekten_bul(c: Calisma, df: pd.DataFrame, grup: str, dagitilacak_norm: str):
    """İstek metninde 'X ... oranında/göre' diye geçen kategori değerini bulur (ör. Masraf Tipi = Personel).
    Yalnızca tek bir aday varsa döner."""
    istek = ifade._sadelestir(c.istek_metni())
    if not istek:
        return None
    adaylar = set()
    for s in df.columns:
        if s == grup or pd.api.types.is_numeric_dtype(df[s]) or pd.api.types.is_datetime64_any_dtype(df[s]):
            continue
        degerler = df[s].dropna().astype(str).unique()
        if len(degerler) > 30:
            continue  # kategori değil (firma, belge no...)
        for d in degerler:
            dn = ifade._sadelestir(d)
            if dn and dn != dagitilacak_norm and re.search(rf"\b{re.escape(dn[:5])}", istek):
                adaylar.add((s, d))
    return next(iter(adaylar)) if len(adaylar) == 1 else None


def _paylastir(tutar: Decimal, agirliklar: list[Decimal]) -> list[Decimal]:
    """Tutarı ağırlıklara göre kuruşu kuruşuna böler (yuvarlama farkı en büyük kalana)."""
    toplam = sum(agirliklar)
    ham = [tutar * a / toplam for a in agirliklar]
    paylar = [kurus(h) for h in ham]
    fark = kurus(tutar) - sum(paylar)
    if fark:
        i = max(range(len(paylar)), key=lambda j: (ham[j] - paylar[j]) * (1 if fark > 0 else -1))
        paylar[i] += fark
    return paylar


@arac(
    "oransal_dagit",
    "Bir grubun (ör. Proje Kodu = GENEL) giderlerini diğer gruplara bir dağıtım anahtarı oranında dağıtır. "
    "Ör. GENEL giderleri SSB-01 ve SSB-02'ye Personel tutarları oranında: dagitilacak='GENEL', "
    "anahtar_kosul=\"`Gider Türü` == 'Personel'\". Dağıtılan her satır, hedef projeler için paylarıyla yeni "
    "satırlara bölünür (toplam değişmez). Dağıtım öncesi/sonrası proje toplamları raporlanır. Onay alınır.",
    {"sayfa": _SAYFA,
     "dagitilacak": {"type": "string", "description": "Dağıtılacak grup değeri, ör. 'GENEL'"},
     "anahtar_kosul": {"type": "string", "description": "Dağıtım anahtarının koşulu, ör. `Gider Türü` == 'Personel'"},
     "hedefler": {**_STR_LISTE, "description": "Pay alacak gruplar (ör. ['SSB-01','SSB-02']); verilmezse "
                                               "anahtarı olan tüm gruplar"},
     "grup_sutunu": {"type": "string", "description": "Grup sütunu (ör. 'Proje Kodu'); verilmezse otomatik bulunur"},
     "tutar_sutunu": {"type": "string", "description": "Dağıtılan tutar sütunu; verilmezse matrah/tutar sütunu"}},
    ["dagitilacak"],
)
def oransal_dagit(c: Calisma, dagitilacak: str, anahtar_kosul: str | None = None, hedefler: list[str] | None = None,
                  sayfa: str | None = None, grup_sutunu: str | None = None, tutar_sutunu: str | None = None) -> str:
    ad, df = _sayfa_df(c, sayfa)
    hedef_norm = ifade._sadelestir(dagitilacak)
    if grup_sutunu:
        grup = sutun_bul(df, grup_sutunu, ad)
    else:
        grup = next((s for s in df.columns if not pd.api.types.is_numeric_dtype(df[s]) and
                     df[s].astype(str).map(ifade._sadelestir).eq(hedef_norm).any()), None)
        if grup is None:
            raise AracHatasi(f"'{dagitilacak}' değeri hiçbir sütunda bulunamadı.")
    tutar = _tutar(df, tutar_sutunu, ad)
    kdv_notu = ""
    kdv_haric = tutar_sutunu_kdv_haric(df)
    if tutar != kdv_haric and kdv_haric is not None and _kdv_dahil_mi(tutar) and not _kullanici_kdv_dahil_dedi(c):
        kdv_notu = f" ('{tutar}' KDV dahil olduğu için KDV hariç '{kdv_haric}' esas alındı)"
        tutar = kdv_haric
    gnorm = df[grup].astype(str).map(ifade._sadelestir)
    dagitilacak_m = gnorm.eq(hedef_norm)
    if not dagitilacak_m.any():
        raise _uyan_yok_hatasi(df, f"`{grup}` == '{dagitilacak}'")
    anahtar_notu = ""
    anahtar_m = _maske(df, anahtar_kosul, ad) & ~dagitilacak_m if anahtar_kosul else None
    if anahtar_m is None or not anahtar_m.any():
        # Verilen anahtar hiçbir satıra uymuyor ya da yok: isteğin kendisinden çıkar ("personel ... oranında")
        cikarilan = _anahtari_istekten_bul(c, df, grup, hedef_norm)
        if cikarilan is None:
            if not anahtar_kosul:
                raise SoruGerekli(f"'{dagitilacak}' giderlerini hangi anahtara göre dağıtayım? (ör. Personel "
                                  "tutarları oranında)")
            raise _uyan_yok_hatasi(df, anahtar_kosul)
        sutun, deger = cikarilan
        anahtar_kosul = f"`{sutun}` == '{deger}'"
        anahtar_notu = f" (dağıtım anahtarı isteğe göre: {sutun} = {deger})"
        anahtar_m = _maske(df, anahtar_kosul, ad) & ~dagitilacak_m
    if hedefler:
        hedef_listesi = []
        for h in hedefler:
            bulunan = df.loc[gnorm.eq(ifade._sadelestir(h)), grup]
            if bulunan.empty:
                raise AracHatasi(f"'{h}' değeri '{grup}' sütununda yok. Değerler: "
                                 f"{', '.join(map(str, df[grup].dropna().unique()))}")
            hedef_listesi.append(bulunan.iloc[0])
        # Aynı hedef iki kez yazılırsa (ör. ['SSB-01', 'SSB-01']) pay iki kez aynı projeye gitmesin
        tekrar = [h for h in dict.fromkeys(hedef_listesi) if hedef_listesi.count(h) > 1]
        if tekrar:
            digerleri = [str(v) for v in df.loc[anahtar_m, grup].dropna().unique()]
            raise AracHatasi(f"Hedef listesinde {', '.join(map(str, tekrar))} birden fazla kez yazılmış. Pay alacak "
                             f"grupları birer kez yaz (anahtarı olan gruplar: {', '.join(digerleri)}) ya da "
                             "hedefler parametresini hiç verme.")
        hedef_listesi = [h for h in hedef_listesi if ifade._sadelestir(h) != hedef_norm]
        if not hedef_listesi:
            raise AracHatasi("Pay alacak proje (hedef) bulunamadı.")
    else:
        hedef_listesi = sorted(df.loc[anahtar_m, grup].dropna().unique(), key=tr_sira)
    agirlik = {h: sum((D(v) for v in df.loc[anahtar_m & df[grup].eq(h), tutar]), Decimal("0")) for h in hedef_listesi}
    if sum(agirlik.values()) == 0:
        raise AracHatasi("Dağıtım anahtarının toplamı sıfır; dağıtım yapılamaz.")
    toplam_agirlik = sum(agirlik.values())
    oncesi = {h: sum((D(v) for v in df.loc[df[grup].eq(h), tutar]), Decimal("0")) for h in hedef_listesi}

    aciklama_sutunu = next((s for s in df.columns if ascii_anahtar(s) in ("aciklama", "not", "notlar")), None) \
        or "Açıklama"
    bolunecek = [s for s in df.columns if pd.api.types.is_numeric_dtype(df[s]) and not kod_sutunu_mu(s)
                 and "oran" not in ascii_anahtar(s) and "%" not in str(s)]
    yeni_satirlar, paylar_toplam = [], {h: Decimal("0") for h in hedef_listesi}
    kaynak_tanimlari = []
    for i in df.index:
        if not dagitilacak_m.loc[i]:
            yeni_satirlar.append(df.loc[i].to_dict())
            continue
        satir = df.loc[i].to_dict()
        kaynak_tanimlari.append(satir_tanimi(df, df.loc[i]))
        agirliklar = [agirlik[h] for h in hedef_listesi]
        paylar = _paylastir(D(satir[tutar]), agirliklar)
        # Bölünen satırın diğer tutar sütunları (KDV, toplam, tevkifat...) da aynı oranda bölünür
        ek_paylar = {s: _paylastir(D(satir[s]), agirliklar) for s in bolunecek if s != tutar
                     and satir[s] is not None and not pd.isna(satir[s])}
        for j, (h, pay) in enumerate(zip(hedef_listesi, paylar)):
            yeni = dict(satir)
            yeni[grup] = h
            yeni[tutar] = float(pay)
            for s, liste in ek_paylar.items():
                yeni[s] = float(liste[j])
            oran = agirlik[h] / toplam_agirlik * 100
            yeni[aciklama_sutunu] = f"{dagitilacak} giderinden dağıtıldı (%{tr_sayi(float(oran), 4)})"
            yeni_satirlar.append(yeni)
            paylar_toplam[h] += pay
    sonuc = pd.DataFrame(yeni_satirlar, columns=list(df.columns) + ([aciklama_sutunu] if aciklama_sutunu not in
                                                                    df.columns else []))
    for s in df.columns:  # sütun tiplerini koru
        if pd.api.types.is_numeric_dtype(df[s]):
            sonuc[s] = pd.to_numeric(sonuc[s], errors="coerce")
        elif pd.api.types.is_datetime64_any_dtype(df[s]):
            sonuc[s] = pd.to_datetime(sonuc[s], errors="coerce")
    c.sayfalar[ad] = sonuc.reset_index(drop=True)
    c.aktif = ad
    sonrasi = {h: kurus(oncesi[h] + paylar_toplam[h]) for h in hedef_listesi}

    # Dağıtım tablosu sayfası
    tablo = pd.DataFrame({
        grup: hedef_listesi,
        "Dağıtım Anahtarı": [float(kurus(agirlik[h])) for h in hedef_listesi],
        "Oran (%)": [float((agirlik[h] / toplam_agirlik * 100).quantize(Decimal("0.0001"), ROUND_HALF_UP))
                     for h in hedef_listesi],
        "Dağıtım Öncesi": [float(kurus(oncesi[h])) for h in hedef_listesi],
        "Dağıtılan Tutar": [float(paylar_toplam[h]) for h in hedef_listesi],
        "Dağıtım Sonrası": [float(sonrasi[h]) for h in hedef_listesi],
    })
    tablo_adi = c.yaz(f"{str(dagitilacak)[:12]} Dağıtımı", tablo)
    c.toplamlar[tablo_adi] = {"sutunlar": ["Dağıtım Anahtarı", "Dağıtım Öncesi", "Dağıtılan Tutar",
                                           "Dağıtım Sonrası"], "etiket": "TOPLAM"}
    c.aktif = ad
    satirlar = "\n".join(
        f"- {h}: dağıtım öncesi {tl(oncesi[h])} + pay {tl(paylar_toplam[h])} (%{tr_sayi(float(agirlik[h] / toplam_agirlik * 100), 4)}) "
        f"= dağıtım sonrası {tl(sonrasi[h])}" for h in hedef_listesi)
    dagitilan = sum(paylar_toplam.values())
    c.kayit = {"Etkilenen Satır": int(dagitilacak_m.sum()),
               "Açıklama": f"{', '.join(kaynak_tanimlari)} ({tl(dagitilan)}) {', '.join(map(str, hedef_listesi))} "
                           f"projelerine '{anahtar_kosul}' oranında dağıtıldı. " +
                           "; ".join(f"{h}: {tl(paylar_toplam[h])}" for h in hedef_listesi)}
    c.onizleme = (f"'{ad}' sayfasındaki {int(dagitilacak_m.sum())} {dagitilacak} satırı ({', '.join(kaynak_tanimlari)}"
                  f", toplam {tl(dagitilan)}) projelere bölünecek:\n{satirlar}")
    return (f"{dagitilacak} giderleri ({tl(dagitilan)}) {tutar} üzerinden{kdv_notu}{anahtar_notu} '{anahtar_kosul}' oranında "
            f"dağıtıldı:\n"
            f"{satirlar}\nDağıtım tablosu '{tablo_adi}' sayfasına yazıldı.")


# --------------------------------------------------------------------------- #
# 4) Çok kırılımlı icmal
# --------------------------------------------------------------------------- #
@arac(
    "icmal_olustur",
    "Bir veya daha fazla kırılımda (ör. Proje Kodu ve Gider Türü) tutar toplamlarını gösteren icmal sayfası "
    "hazırlar; her ilk kırılım için ara toplam ve en altta genel toplam ekler. KDV hariç icmal için degerler "
    "matrah/KDV hariç sütunu olmalı (verilmezse otomatik seçilir).",
    {"sayfa": _SAYFA, "kirilimlar": {**_STR_LISTE, "description": "Gruplama sütunları, ör. ['Proje Kodu', 'Gider Türü']"},
     "degerler": {**_STR_LISTE, "description": "Toplanacak tutar sütunları (isteğe bağlı)"},
     "hedef_sayfa": {"type": "string", "description": "Varsayılan 'İcmal'"},
     "kosul": _KOSUL, "ara_toplam": {"type": "boolean", "description": "Varsayılan true"}},
    ["kirilimlar"],
)
def icmal_olustur(c: Calisma, kirilimlar: list[str], sayfa: str | None = None, degerler: list[str] | None = None,
                  hedef_sayfa: str = "İcmal", kosul: str | None = None, ara_toplam: bool = True) -> str:
    ad, df = _sayfa_df(c, sayfa)
    if isinstance(kirilimlar, str):
        kirilimlar = [kirilimlar]
    grup = list(dict.fromkeys(sutunlari_bul(df, kirilimlar, ad)))
    degerler = [d for d in (degerler or []) if d]
    deger = list(dict.fromkeys(sutunlari_bul(df, degerler, ad))) if degerler else [_tutar(df, None, ad)]
    deger = [d for d in deger if d not in grup]
    if not deger:
        raise AracHatasi("Toplanacak tutar sütunu kırılımlarla aynı olamaz.")
    if kosul:
        _istenmeyen_suzme_kontrol(c, kosul)
        df = df[_maske(df, kosul, ad)]
    toplamlar: dict[tuple, list[Decimal]] = {}
    for _, satir in df.iterrows():
        anahtar = tuple("" if pd.isna(satir[g]) else satir[g] for g in grup)
        mevcut = toplamlar.setdefault(anahtar, [Decimal("0")] * len(deger))
        for j, d in enumerate(deger):
            mevcut[j] += D(satir[d])
    anahtarlar = sorted(toplamlar, key=lambda k: tuple(tr_sira(x) for x in k))
    satirlar = []
    onceki_ilk = None
    for k in anahtarlar:
        if ara_toplam and len(grup) > 1 and onceki_ilk is not None and k[0] != onceki_ilk:
            satirlar.append(_ara_toplam_satiri(grup, deger, onceki_ilk, toplamlar))
        satirlar.append({**dict(zip(grup, k)), **{d: float(kurus(v)) for d, v in zip(deger, toplamlar[k])}})
        onceki_ilk = k[0]
    if ara_toplam and len(grup) > 1 and onceki_ilk is not None:
        satirlar.append(_ara_toplam_satiri(grup, deger, onceki_ilk, toplamlar))
    sonuc = pd.DataFrame(satirlar, columns=grup + deger)
    hedef = c.yaz(c.yeni_tablo_adi(hedef_sayfa, "İcmal"), sonuc)
    # Genel toplam: ara toplam satırları hariç
    genel = {d: kurus(sum((v[j] for v in toplamlar.values()), Decimal("0"))) for j, d in enumerate(deger)}
    c.toplamlar[hedef] = {"sutunlar": deger, "etiket": "GENEL TOPLAM", "haric_etiket": "Ara Toplam"}
    c.bicimler.setdefault(hedef, {}).update({d: "sayi" for d in deger})
    ozet_satirlar = "\n".join(
        f"- {k[0]} toplamı: " + ", ".join(f"{d} {tl(sum((toplamlar[x][j] for x in anahtarlar if x[0] == k[0]), Decimal('0')))}"
                                         for j, d in enumerate(deger))
        for k in dict.fromkeys((a[0],) for a in anahtarlar))
    return (f"'{hedef}' icmali hazırlandı ({', '.join(grup)} kırılımında, {len(anahtarlar)} satır):\n{ozet_satirlar}\n"
            f"Genel toplam: " + ", ".join(f"{d} {tl(v)}" for d, v in genel.items()))


def _istenmeyen_suzme_kontrol(c: Calisma, kosul: str) -> None:
    """Sadece isteneni yap: koşuldaki değerler (ör. 'Hizmet') istekte geçmiyorsa süzme uydurulmuş demektir. Metin
    değeri olmayan koşulda (ör. `Tevkifat` > 0) istekte sütunun adı, bir sayı ya da süzme ifadesi aranır."""
    if not c.son_istek:
        return
    istek = ifade._sadelestir(re.sub(r"^PLAN ADIMI[^:]*:", "", c.istek_metni()))
    degerler = re.findall(r"'([^']+)'|\"([^\"]+)\"", kosul)
    uydurma = [a or b for a, b in degerler if ifade._sadelestir(a or b)[:5] not in istek]
    # 'tutarlar üzerinden' bir süzme değildir ('100.000 üzeri' öyledir); yıl ancak koşulda da geçiyorsa süzmedir
    sayi_var = any(not re.fullmatch(r"20\d\d", n) or n in kosul for n in re.findall(r"\d+", istek))
    if not degerler and not sayi_var and not re.search(
            r"\b(sadece|yalnız|(üzeri|üstü|altı)(nde|nda)?(ki)?\b|aşan|geçen|büyük|küçük|fazla|en az|en çok|"
            r"eksi|negatif|pozitif|sıfır|boş|dolu|dışında|olmayan)", istek):
        # Model sütun adını ters tırnaksız da yazabiliyor: Tevkifat != 0
        adlar = re.findall(r"`([^`]+)`", kosul) or [
            k for k in re.findall(r"[^\W\d]\w*", kosul) if k.lower() not in ("and", "or", "not", "in")]
        uydurma = [s for s in adlar if ifade._sadelestir(s)[:5] not in istek]
    if uydurma:
        raise AracHatasi(f"Muhasebeci böyle bir süzme istemedi ({', '.join(uydurma)}). kosul parametresini "
                         "KALDIRIP tüm satırlarla tekrar çağır.")


def _ara_toplam_satiri(grup, deger, ilk, toplamlar) -> dict:
    satir = {g: "" for g in grup}
    satir[grup[0]] = f"{ilk} Ara Toplam"
    for j, d in enumerate(deger):
        satir[d] = float(kurus(sum((v[j] for k, v in toplamlar.items() if k[0] == ilk), Decimal("0"))))
    return satir


# --------------------------------------------------------------------------- #
# 5) Tevkifat
# --------------------------------------------------------------------------- #
@arac(
    "tevkifat_hesapla",
    "KDV tevkifatı hesaplar ve sayfaya 'Tevkifat' sütunu ekler: koşula uyan satırlarda KDV × oran, diğer "
    "satırlarda 0. Ör. hizmet ve danışmanlıkta 9/10: kosul=\"`Gider Türü` in ['Hizmet', 'Danışmanlık']\", "
    "oran='9/10'. Oran yazıdan veya kullanıcıdan gelmeli.",
    {"sayfa": _SAYFA, "kosul": _KOSUL, "oran": {"type": "string", "description": "Tevkifat oranı, ör. '9/10'"},
     "kdv_sutunu": {"type": "string", "description": "KDV tutarı sütunu; yoksa matrah × KDV oranı kullanılır"},
     "hedef_sutun": {"type": "string", "description": "Varsayılan 'Tevkifat'"}},
    ["kosul", "oran"],
)
def tevkifat_hesapla(c: Calisma, kosul: str, oran: str, sayfa: str | None = None, kdv_sutunu: str | None = None,
                     hedef_sutun: str = "Tevkifat") -> str:
    ad, df = _sayfa_df(c, sayfa)
    o = _oran_dogrula(c, oran, "Tevkifat")
    m = _maske(df, kosul, ad)
    if not m.any():
        raise _uyan_yok_hatasi(df, kosul)
    kdv = None
    if kdv_sutunu:
        kdv = sutun_bul(df, kdv_sutunu, ad)
    else:
        kdv = next((s for s in df.columns if pd.api.types.is_numeric_dtype(df[s]) and
                    ascii_anahtar(s) in ("kdv", "kdvtutari", "kdvtutar", "hesaplanankdv")), None)
    if kdv is None:
        matrah = _tutar(df, None, ad)
        oran_s = next((s for s in df.columns if "kdv" in ascii_anahtar(s) and ("oran" in ascii_anahtar(s) or
                                                                             "%" in str(s))), None)
        if oran_s is None:
            raise AracHatasi("KDV tutarı veya KDV oranı sütunu bulunamadı; kdv_sutunu parametresini ver.")
        yuzde_mi = df[oran_s].dropna().max() > 1
        kdv_degerleri = [D(a) * D(b) / (100 if yuzde_mi else 1) for a, b in zip(df[matrah], df[oran_s])]
    else:
        kdv_degerleri = [D(v) for v in df[kdv]]
    tevkifat = [kurus(k * o) if m.iloc[i] else Decimal("0") for i, k in enumerate(kdv_degerleri)]
    df = df.copy()
    df[hedef_sutun] = [float(t) for t in tevkifat]
    c.sayfalar[ad] = df
    c.aktif = ad
    c.bicimler.setdefault(ad, {})[hedef_sutun] = "sayi"
    yazilan = [(satir_tanimi(df, df.iloc[i]).split(" (")[0], t) for i, t in enumerate(tevkifat) if m.iloc[i]]
    toplam = sum(tevkifat, Decimal("0"))
    sifir = len(df) - len(yazilan)
    # Tevkifat listesi: tevkifat uygulanan satırlar, KDV, oran ve toplam (Excel'de toplamı da görünsün)
    kimlik = kimlik_sutunu(df)
    gosterilecek = [s for s in [kimlik, *[s for s in df.columns if s in kosul and s != kimlik]] if s]
    liste = df.loc[m.values, gosterilecek].copy()
    liste["KDV Tutarı"] = [float(kurus(kdv_degerleri[i])) for i in range(len(df)) if m.iloc[i]]
    liste["Tevkifat Oranı"] = str(oran)
    liste[hedef_sutun] = [float(t) for i, t in enumerate(tevkifat) if m.iloc[i]]
    liste_adi = c.yaz(f"{hedef_sutun} Listesi"[:31], liste.reset_index(drop=True))
    c.toplamlar[liste_adi] = {"sutunlar": ["KDV Tutarı", hedef_sutun], "etiket": "TOPLAM"}
    c.bicimler.setdefault(liste_adi, {}).update({"KDV Tutarı": "sayi", hedef_sutun: "sayi"})
    c.aktif = ad
    c.kayit = {"Etkilenen Satır": len(yazilan),
               "Açıklama": f"Tevkifat ({oran}) {len(yazilan)} satıra yazıldı: " +
                           ", ".join(f"{k} {tl(t)}" for k, t in yazilan) + f"; toplam {tl(toplam)}; diğer {sifir} "
                                                                           "satıra 0 yazıldı"}
    return (f"'{ad}' sayfasına '{hedef_sutun}' sütunu eklendi. Oran {oran} (KDV'nin {yuzde(o)}'ı). "
            f"Tevkifat {len(yazilan)} satıra yazıldı: " + ", ".join(f"{k} {tl(t)}" for k, t in yazilan) +
            f". Toplam tevkifat {tl(toplam)}. Diğer {sifir} satıra 0 yazıldı. Tevkifatlı satırlar ve toplam "
            f"'{liste_adi}' sayfasında.")


_ORAN_ADLARI = [("genel yönetim", "Genel Yönetim Gideri"), ("gyg", "Genel Yönetim Gideri"), ("kâr", "Kâr"),
                ("kar ", "Kâr"), ("risk", "Risk Payı"), ("fiyat fark", "Fiyat Farkı"), ("komisyon", "Komisyon")]


def _oran_adi(c: Calisma, isim: str, oran: Decimal) -> str:
    """Model oranı adsız verirse ('Ek'), adı istek metninde oranın yanındaki ifadeden bulunur."""
    if isim and isim.strip().lower() not in ("ek", "oran", "ek oran", ""):
        return isim
    metin = tr_kucuk(" ".join([c.son_istek or ""] + list(c.kullanici_metinleri[-3:]) +
                              [b.metin for b in c.belgeler.values()]))
    for m in _ORAN_DESENI.finditer(metin):
        try:
            if oran_coz(m.group(0)).normalize() != oran.normalize():
                continue
        except AracHatasi:
            continue
        yakin = metin[m.end(): m.end() + 40] + " " + metin[max(0, m.start() - 30): m.start()]
        for anahtar, ad in _ORAN_ADLARI:
            if anahtar in yakin:
                return ad
    return isim or "Ek"


def tutar_sutunu_kdv_haric(df: pd.DataFrame) -> str | None:
    return tutar_sutunu(df)


def _kdv_dahil_mi(sutun: str) -> bool:
    a = ascii_anahtar(sutun)
    return ("toplam" in a or "kdvdahil" in a or a.startswith("kdv")) and "haric" not in a and "matrah" not in a


def _kullanici_kdv_dahil_dedi(c: Calisma) -> bool:
    return any("kdv dahil" in tr_kucuk(m) or "kdv'li" in tr_kucuk(m) for m in c.kullanici_metinleri[-3:])


# --------------------------------------------------------------------------- #
# 6) Hakediş
# --------------------------------------------------------------------------- #
def _oran_listesi(oranlar) -> list[tuple[str, object]]:
    if isinstance(oranlar, dict):
        oranlar = [{"ad": k, "oran": v} for k, v in oranlar.items()]
    if isinstance(oranlar, str):
        oranlar = [p for p in re.split(r"[;\n]|,\s*(?=\D)", oranlar) if p.strip()]
    sonuc = []
    for o in oranlar or []:
        if isinstance(o, dict):
            ad = o.get("ad") or o.get("isim") or o.get("kalem") or "Ek"
            sonuc.append((str(ad), o.get("oran") if o.get("oran") is not None else o.get("deger")))
        else:
            metin = str(o)
            m = _ORAN_DESENI.search(metin)
            ad = _ORAN_DESENI.sub("", metin).strip(" :-") or "Ek"
            sonuc.append((ad[:1].upper() + ad[1:], m.group(0) if m else None))
    return sonuc


@arac(
    "hakedis_hesapla",
    "Proje (grup) bazında hakediş hesaplar: grup toplam gideri üzerine oranlar SIRAYLA eklenir; her oran bir "
    "önceki adımda bulunan tutara uygulanır. Ör. %6 genel yönetim, sonra %10 kâr: oranlar=[{'ad': 'Genel Yönetim "
    "Gideri', 'oran': '%6'}, {'ad': 'Kâr', 'oran': '%10'}]. 'Hakediş' sayfası oluşturur. Oranlar yazıdan veya "
    "kullanıcıdan gelmeli.",
    {"sayfa": _SAYFA, "grup_sutunu": {"type": "string", "description": "ör. 'Proje Kodu'"},
     "oranlar": {"type": "array", "items": {"type": "object", "properties": {
         "ad": {"type": "string"}, "oran": {"type": "string"}}}, "description": "Sırayla eklenecek oranlar"},
     "tutar_sutunu": {"type": "string", "description": "GENELDE VERME: verilmezse KDV hariç gider (matrah) "
                                                      "kullanılır; 'Toplam' sütunu KDV dahildir"},
     "hedef_sayfa": {"type": "string", "description": "Varsayılan 'Hakediş'"}},
    ["oranlar"],
)
def hakedis_hesapla(c: Calisma, oranlar, sayfa: str | None = None, grup_sutunu: str | None = None,
                    tutar_sutunu: str | None = None, hedef_sayfa: str = "Hakediş") -> str:
    ad, df = _sayfa_df(c, sayfa)
    liste = _oran_listesi(oranlar)
    if not liste:
        raise SoruGerekli("Hakediş için hangi oranları uygulayayım? (ör. %6 genel yönetim gideri, %10 kâr)")
    coz = [(isim, _oran_dogrula(c, o, isim)) for isim, o in liste]
    coz = [(_oran_adi(c, isim, o), o) for isim, o in coz]
    if grup_sutunu:
        grup = sutun_bul(df, grup_sutunu, ad)
    else:
        grup = next((s for s in df.columns if "proje" in ascii_anahtar(s)), None)
        if grup is None:
            raise AracHatasi("Proje sütunu bulunamadı; grup_sutunu parametresini ver.")
    tutar = _tutar(df, tutar_sutunu, ad)
    kdv_haric = tutar_sutunu_kdv_haric(df)
    not_ = ""
    if tutar != kdv_haric and kdv_haric is not None and _kdv_dahil_mi(tutar) and not _kullanici_kdv_dahil_dedi(c):
        not_ = (f" Not: '{tutar}' KDV dahil olduğu için hakediş KDV hariç '{kdv_haric}' üzerinden hesaplandı "
                "(KDV maliyet değildir); KDV dahil isterseniz belirtin.")
        tutar = kdv_haric
    gruplar = sorted(df[grup].dropna().unique(), key=lambda g: tr_sira(g))
    satirlar, ozet = [], []
    for g in gruplar:
        taban = kurus(sum((D(v) for v in df.loc[df[grup] == g, tutar]), Decimal("0")))
        satir = {grup: g, f"Toplam Gider ({tutar})": float(taban)}
        ara = taban
        adimlar = [f"gider {tl(taban)}"]
        for isim, o in coz:
            ek = kurus(ara * o)
            satir[f"{isim} ({yuzde(o)})"] = float(ek)
            ara = ara + ek
            adimlar.append(f"{isim.lower()} {tl(ek)}")
        satir["Hakediş Tutarı"] = float(ara)
        satirlar.append(satir)
        ozet.append(f"- {g}: {' + '.join(adimlar)} = hakediş {tl(ara)}")
    sonuc = pd.DataFrame(satirlar)
    hedef = c.yaz(c.yeni_tablo_adi(hedef_sayfa, "Hakediş"), sonuc)
    sayisal = [s for s in sonuc.columns if s != grup]
    c.toplamlar[hedef] = {"sutunlar": sayisal, "etiket": "TOPLAM"}
    c.bicimler.setdefault(hedef, {}).update({s: "sayi" for s in sayisal})
    toplam = sum((D(v) for v in sonuc["Hakediş Tutarı"]), Decimal("0"))
    c.aktif = hedef
    return (f"'{hedef}' sayfası hazırlandı ({grup} bazında, gider tutarı: {tutar}, oranlar sırayla: "
            f"{', '.join(f'{i} {yuzde(o)}' for i, o in coz)}):\n" + "\n".join(ozet) +
            f"\nToplam hakediş {tl(toplam)}.{not_}")


# --------------------------------------------------------------------------- #
# Karşılaştırmalar
# --------------------------------------------------------------------------- #
@arac(
    "tablo_karsilastir",
    "İki tabloyu anahtar sütun(lar)la eşleştirip farkları bulur: yalnız birinde olanlar ve tutarı farklı olanlar. "
    "Ör. muhasebe kaydı ile banka ekstresi mutabakatı.",
    {"sayfa1": _STR, "sayfa2": _STR, "anahtar": {**_STR_LISTE, "description": "Eşleştirme sütunları"},
     "deger": {"type": "string", "description": "Karşılaştırılacak tutar sütunu"},
     "hedef_sayfa": {"type": "string", "description": "Varsayılan 'Karşılaştırma'"}},
    ["sayfa1", "sayfa2", "anahtar"],
)
def tablo_karsilastir(c: Calisma, sayfa1: str, sayfa2: str, anahtar: list[str], deger: str | None = None,
                      hedef_sayfa: str = "Karşılaştırma") -> str:
    a1, df1 = _sayfa_df(c, sayfa1)
    a2, df2 = _sayfa_df(c, sayfa2)
    if isinstance(anahtar, str):
        anahtar = [anahtar]
    k1, k2 = sutunlari_bul(df1, anahtar, a1), sutunlari_bul(df2, anahtar, a2)
    d1 = sutun_bul(df1, deger, a1) if deger else _tutar(df1, None, a1)
    d2 = sutun_bul(df2, deger, a2) if deger else _tutar(df2, None, a2)
    sol = df1[k1 + [d1]].groupby(k1, dropna=False)[d1].sum().reset_index()
    sag = df2[k2 + [d2]].groupby(k2, dropna=False)[d2].sum().reset_index()
    sag.columns = k1 + ["__sag"]
    sol.columns = k1 + ["__sol"]
    birlesik = sol.merge(sag, on=k1, how="outer", indicator=True)
    satirlar = []
    for _, r in birlesik.iterrows():
        v1, v2 = r["__sol"], r["__sag"]
        if r["_merge"] == "left_only":
            durum = f"Sadece {a1}"
        elif r["_merge"] == "right_only":
            durum = f"Sadece {a2}"
        elif kurus(D(v1)) != kurus(D(v2)):
            durum = "Tutar farklı"
        else:
            durum = "Aynı"
        fark = kurus(D(v1) - D(v2))
        satirlar.append({**{k: r[k] for k in k1}, f"{a1} Tutarı": None if pd.isna(v1) else float(kurus(D(v1))),
                         f"{a2} Tutarı": None if pd.isna(v2) else float(kurus(D(v2))), "Fark": float(fark),
                         "Durum": durum})
    sonuc = pd.DataFrame(satirlar)
    sonuc = sonuc.sort_values("Durum", key=lambda s: s.map({"Tutar farklı": 0}).fillna(1), kind="stable")
    hedef = c.yaz(c.yeni_tablo_adi(hedef_sayfa, "Karşılaştırma"), sonuc.reset_index(drop=True))
    sayim = sonuc["Durum"].value_counts().to_dict()
    return (f"'{hedef}' sayfası hazırlandı: " + ", ".join(f"{k}: {v}" for k, v in sayim.items()) +
            f". Toplam fark {tl(sum((D(v) for v in sonuc['Fark']), Decimal('0')))}.")


@arac(
    "donem_karsilastir",
    "Tarih sütununa göre dönemleri (ay veya çeyrek) yan yana karşılaştırır; isteğe bağlı grup kırılımıyla. "
    "Her dönemin toplamı ve bir önceki döneme göre fark/değişim yüzdesi hesaplanır.",
    {"sayfa": _SAYFA, "tarih_sutunu": _STR, "deger": _STR, "grup": _STR,
     "donem": {"type": "string", "enum": ["ay", "ceyrek", "yil"]},
     "hedef_sayfa": {"type": "string", "description": "Varsayılan 'Dönem Karşılaştırma'"}},
)
def donem_karsilastir(c: Calisma, sayfa: str | None = None, tarih_sutunu: str | None = None, deger: str | None = None,
                      grup: str | None = None, donem: str = "ay", hedef_sayfa: str = "Dönem Karşılaştırma") -> str:
    from .yardimci import AY_ADLARI, tarihe_cevir

    ad, df = _sayfa_df(c, sayfa)
    t = sutun_bul(df, tarih_sutunu, ad) if tarih_sutunu else next(
        (s for s in df.columns if pd.api.types.is_datetime64_any_dtype(df[s])), None)
    if t is None:
        raise AracHatasi("Tarih sütunu bulunamadı; tarih_sutunu parametresini ver.")
    d = _tutar(df, deger, ad)
    tarih = tarihe_cevir(df[t])
    if donem == "ceyrek":
        etiket = tarih.dt.year.astype("Int64").astype(str) + " Ç" + tarih.dt.quarter.astype("Int64").astype(str)
        sira = tarih.dt.year * 10 + tarih.dt.quarter
    elif donem == "yil":
        etiket = tarih.dt.year.astype("Int64").astype(str)
        sira = tarih.dt.year
    else:
        etiket = tarih.dt.month.map(lambda m: AY_ADLARI[int(m) - 1] if pd.notna(m) else "") + " " + \
            tarih.dt.year.astype("Int64").astype(str)
        sira = tarih.dt.year * 100 + tarih.dt.month
    calisma_df = pd.DataFrame({"Dönem": etiket, "_sira": sira, "deger": df[d].map(D)})
    gruplar = [None]
    if grup:
        g = sutun_bul(df, grup, ad)
        calisma_df["grup"] = df[g].values
        gruplar = sorted(calisma_df["grup"].dropna().unique(), key=lambda x: tr_sira(x))
    donemler = calisma_df.drop_duplicates("Dönem").sort_values("_sira")["Dönem"].tolist()
    satirlar = []
    for gr in gruplar:
        alt = calisma_df if gr is None else calisma_df[calisma_df["grup"] == gr]
        onceki = None
        for dn in donemler:
            toplam = kurus(sum(alt.loc[alt["Dönem"] == dn, "deger"], Decimal("0")))
            satir = ({"Grup": gr} if gr is not None else {}) | {"Dönem": dn, "Tutar": float(toplam)}
            satir["Fark"] = None if onceki is None else float(toplam - onceki)
            satir["Değişim (%)"] = None if not onceki else float(((toplam - onceki) / onceki * 100).quantize(
                Decimal("0.01"), ROUND_HALF_UP))
            satirlar.append(satir)
            onceki = toplam
    hedef = c.yaz(c.yeni_tablo_adi(hedef_sayfa, "Dönem Karşılaştırma"), pd.DataFrame(satirlar))
    return _sonuc(c, hedef, f"Dönem karşılaştırması '{hedef}' sayfasına yazıldı ({len(donemler)} dönem).", 6)
