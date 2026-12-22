"""Yazıdan iş listesi çıkarma ve adım adım uygulama planı.

Yazıdaki numaralı maddeler ve son teslim tarihi kurallarla (modelsiz) çıkarılır; böylece hiçbir madde veya tarih
atlanmaz. Her madde bir plan adımı olur; adımlar muhasebecinin onayından sonra sırayla uygulanır.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pandas as pd

from .yardimci import AY_ADLARI, ascii_anahtar, kelimeler, tr_kucuk

_TARIH = r"(\d{1,2})[./](\d{1,2})[./](\d{4})"
_SON_TARIH_IPUCLARI = ("en geç", "en gec", "kadar", "son tarih", "son gün", "teslim", "gönderil", "iletil",
                       "sunul", "tarihine", "tarihinde")
_MADDE = re.compile(r"^\s*(?:\(?(\d{1,2})\s*[).\-–]|([a-zçğıöşü])\s*\))\s+(.+)$", re.IGNORECASE)


@dataclass
class YaziAnalizi:
    maddeler: list[str]
    son_tarih: str | None
    sayi: str | None = None
    konu: str | None = None
    diger_talimatlar: list[str] = field(default_factory=list)  # numaralı maddeler dışındaki istek cümleleri


def ocr_duzelt(metin: str) -> str:
    """Taranmış belgelerdeki tipik OCR kaymaları: 'SSB-OI' → 'SSB-01', '9/1 0' → '9/10', '1 )' → '1)'."""
    metin = re.sub(r"\b([A-ZÇĞİÖŞÜ]{2,5}-)([0-9OIl]{2,3})\b",
                   lambda m: m.group(1) + m.group(2).replace("O", "0").replace("I", "1").replace("l", "1"), metin)
    metin = re.sub(r"(\d+)\s*/\s*(\d)\s+(\d)(?=\s*['’]|\b)", r"\1/\2\3", metin)
    metin = re.sub(r"^(\s*\d{1,2})\s+([).])", r"\1\2", metin, flags=re.M)
    metin = re.sub(r"%\s+(\d)", r"%\1", metin)
    return metin


def yazi_analizi(metin: str) -> YaziAnalizi:
    metin = ocr_duzelt(metin or "")
    satirlar = [s.strip() for s in metin.splitlines()]
    maddeler: list[str] = []
    beklenen = 1
    aktif = None
    for s in satirlar:
        if not s:
            aktif = None
            continue
        m = _MADDE.match(s)
        if m and m.group(1) and int(m.group(1)) == beklenen:
            maddeler.append(m.group(3).strip())
            aktif = len(maddeler) - 1
            beklenen += 1
            continue
        if aktif is not None and not _paragraf_basi(s):
            maddeler[aktif] += " " + s  # alt satıra taşan madde devamı
        else:
            aktif = None
    if not maddeler:  # numarasız yazılarda: "…lacaktır/…necektir" ile biten istek cümleleri
        for cumle in re.split(r"(?<=[.!])\s+", " ".join(satirlar)):
            if re.search(r"(acak|ecek)(tır|tir|tur|tür)\b", tr_kucuk(cumle)):
                maddeler.append(cumle.strip())
    return YaziAnalizi(maddeler=maddeler, son_tarih=son_tarih_bul(metin), sayi=_alan(metin, "sayı"),
                       konu=_alan(metin, "konu"), diger_talimatlar=_diger_talimatlar(metin, maddeler))


_TALIMAT_FIILLERI = ("gönderilmesi", "gönderilecek", "iletilmesi", "iletilecek", "bildirilmesi", "bildirilecek",
                     "sunulması", "sunulacak", "teslim", "rica ederim", "rica olunur", "gereğini", "eklenmesi",
                     "imzalı", "onaylı", "e-posta", "eposta", "ebys", "kep", "dikkate alın")


def _diger_talimatlar(metin: str, maddeler: list[str]) -> list[str]:
    """Numaralı maddelerin dışında kalan istek/talimat cümleleri (ör. 'en geç ... tarihine kadar gönderilmesi')."""
    madde_metni = " ".join(maddeler)
    duz = " ".join(s.strip() for s in metin.splitlines() if s.strip())
    sonuc = []
    for cumle in re.split(r"(?<=[.!?])\s+", duz):
        k = tr_kucuk(cumle)
        if len(cumle) < 25 or cumle[:40] in madde_metni or re.match(r"^\s*\d{1,2}\s*[).]", cumle):
            continue
        if any(f in k for f in _TALIMAT_FIILLERI) and "aşağıdaki" not in k:
            sonuc.append(cumle.strip())
    return sonuc


def _paragraf_basi(s: str) -> bool:
    k = tr_kucuk(s)
    return k.startswith(("düzenlenen", "söz konusu", "bilgilerinizi", "gereğini", "ek:", "ekler", "daire başkanı",
                         "bu kapsamda", "ilgi:")) or bool(_MADDE.match(s))


def son_tarih_bul(metin: str) -> str | None:
    """Teslim tarihi: 'en geç / kadar / son tarih' gibi ifadelerin yanındaki tarih; yoksa yazıdaki en geç tarih."""
    adaylar = []
    for m in re.finditer(_TARIH, metin):
        cevre = tr_kucuk(metin[max(0, m.start() - 80): m.end() + 80])
        puan = sum(ip in cevre for ip in _SON_TARIH_IPUCLARI)
        g, a, y = (int(x) for x in m.groups())
        if 1 <= g <= 31 and 1 <= a <= 12:
            adaylar.append((puan, (y, a, g), f"{g:02d}.{a:02d}.{y}"))
    if not adaylar:
        return None
    ipuclu = [a for a in adaylar if a[0] > 0]
    secilen = max(ipuclu or adaylar, key=lambda a: (a[0], a[1]))
    return secilen[2]


def _alan(metin: str, ad: str) -> str | None:
    m = re.search(rf"^\s*{ad}\s*:\s*(.+)$", metin, re.IGNORECASE | re.M)
    return m.group(1).strip() if m else None


# --------------------------------------------------------------------------- #
# Plan
# --------------------------------------------------------------------------- #
@dataclass
class Adim:
    no: int
    istek: str
    sayfa: str | None = None
    belirsizlik: str | None = None
    durum: str = "bekliyor"  # bekliyor | yapiliyor | tamam | hata | atlandi
    sonuc: str = ""
    grup: tuple[int, ...] = ()  # aynı tabloyu tarif eden maddeler (birlikte, tek tablo olarak uygulanır)

    @property
    def kisa(self) -> str:
        return kisa_baslik(self.istek)


@dataclass
class Plan:
    adimlar: list[Adim]
    son_tarih: str | None = None
    belge: str | None = None
    onaylandi: bool = False
    durdur: bool = False

    @property
    def siradaki(self) -> Adim | None:
        return next((a for a in self.adimlar if a.durum in ("bekliyor", "yapiliyor")), None)

    @property
    def bitti(self) -> bool:
        return self.siradaki is None

    def metin(self) -> str:
        satirlar = []
        for a in self.adimlar:
            isaret = {"tamam": "✅", "hata": "⚠️", "atlandi": "⏭️", "yapiliyor": "⏳"}.get(a.durum, "")
            ek = ""
            belirsiz = f"\n   ❓ {a.belirsizlik}" if a.belirsizlik else ""
            satirlar.append(f"- {isaret} **{a.no}.** {a.istek}{ek}{belirsiz}")
        if self.son_tarih:
            satirlar.append(f"\n📅 **Son teslim tarihi: {self.son_tarih}**")
        return "\n".join(satirlar)


# Madde → önerilen araç (modelin doğru aracı seçmesine yardım eder)
_YONLENDIRME = [
    (("mükerrer", "mukerrer", "tekrar eden", "birden fazla kez", "çift kayıt", "iki tane", "aynı fatura",
      "aynı belge"), "mukerrer_sil"),
    (("taşın", "taşı", "aktarıl", "aktar", "sayfasına al", "ayrı bir sayfaya", "ayrı sayfaya"), "satirlari_tasi"),
    (("dağıt", "paylaştır", "bölüştür", "dagit"), "oransal_dagit"),
    (("tevkifat",), "tevkifat_hesapla"),
    (("hakediş", "hakedis", "kâr ekle", "kar ekle", "genel yönetim"), "hakedis_hesapla"),
    (("icmal", "kırılım", "özet tablo", "ozet tablo", "bazında toplam", "matrah toplamlarını"), "icmal_olustur"),
    (("karşılaştır", "mutabakat", "eşleştir"), "tablo_karsilastir"),
]


_DOSYA_ADI = re.compile(r"\S+\.(?:xlsx|xlsm|xls|csv|pdf|docx|txt|png|jpe?g|webp|bmp)\b", re.IGNORECASE)


_DIGER_DOSYA = re.compile(
    r"\b(diğer|öbür|öteki|ikinci|2\.|başka|boş|iki|2|her iki)\s+(bir\s+)?(boş\s+)?(excel|dosya|tablo)|senkron")
_TEKE_INDIRME = re.compile(
    r"tek(e| satır| kayıt)\w*\b.{0,30}\b(indir|düşür|topla|birleştir|olacak|olsun|yaz|getir|özetle)|tek(er)? satır|"
    r"\b(bazında|bazlı|başına|başı)\b|\bher (kişi|personel|firma)|senkron|(kişi|personel|firma)\w* göre")


def iki_dosya_istegi_mi(metin: str) -> bool:
    """Mesaj iki Excel'den söz ediyor mu ('diğer excele', 'a.xlsx ... b.xlsx')?"""
    excel = {m.group(0).lower() for m in _DOSYA_ADI.finditer(metin)
             if m.group(0).lower().endswith((".xlsx", ".xlsm", ".xls", ".csv"))}
    k = tr_kucuk(metin)
    uzantisiz = set(re.findall(r"(\w+)\s+(?:dosyas|excel)\w*", _DOSYA_ADI.sub(" ", k)))  # 'islemler dosyasındaki…'
    return len(excel) >= 2 or len(uzantisiz) >= 2 or bool(_DIGER_DOSYA.search(k))


def dosyalar_arasi_ozet_mi(metin: str) -> bool:
    """'islemler.xlsx'teki kişileri teke indirip ozet.xlsx'e yaz': bir dosyanın kişi başına özeti diğer dosyaya."""
    k = tr_kucuk(_DOSYA_ADI.sub(" ", metin))
    if any(x in k for x in ("karşılaştır", "mutabakat", "eşleştir")):
        return False
    baska_dosyaya = "icmal" not in k and re.search(r"(dosyas[ıi]na|excel['’]?e)\s+(yaz|aktar|kaydet|işle|geçir)", k)
    return bool((iki_dosya_istegi_mi(metin) or baska_dosyaya) and _TEKE_INDIRME.search(k))


def onerilen_arac(metin: str) -> str | None:
    if dosyalar_arasi_ozet_mi(metin):
        return "dosyaya_ozetle"
    k = tr_kucuk(_DOSYA_ADI.sub(" ", metin))  # 'harcama_icmali.pdf' adı icmal isteği değildir
    for anahtarlar, arac in _YONLENDIRME:
        if any(a in k for a in anahtarlar):
            if arac == "tablo_karsilastir" and any(d in k for d in ("dönem", "ay ", "aylık", "çeyrek")):
                return "donem_karsilastir"
            return arac
    return None


def kisa_baslik(istek: str) -> str:
    arac = onerilen_arac(istek)
    return {"mukerrer_sil": "Mükerrer kayıtlar siliniyor", "satirlari_tasi": "Satırlar taşınıyor",
            "dosyaya_ozetle": "Diğer dosyaya özetleniyor",
            "oransal_dagit": "Giderler dağıtılıyor", "icmal_olustur": "İcmal hazırlanıyor",
            "tevkifat_hesapla": "Tevkifat hesaplanıyor", "hakedis_hesapla": "Hakediş hesaplanıyor"}.get(
        arac, istek[:50] + ("…" if len(istek) > 50 else ""))


_MADDE_ADI = {
    "mukerrer_sil": "Mükerrer kayıtlar", "satirlari_tasi": "Satır taşıma", "oransal_dagit": "Gider dağıtımı",
    "icmal_olustur": "İcmal tablosu", "tevkifat_hesapla": "Tevkifat", "hakedis_hesapla": "Hakediş",
    "dosyaya_ozetle": "Diğer dosyaya özet", "tablo_karsilastir": "Karşılaştırma", "donem_karsilastir": "Dönem karşılaştırması",
}


def madde_adi(istek: str) -> str:
    """Maddenin iş listesinde ve kontrol özetinde görünen kısa adı."""
    return _MADDE_ADI.get(onerilen_arac(istek)) or istek[:60] + ("…" if len(istek) > 60 else "")


_PLAN_ISTEGI = re.compile(
    r"(hepsini|hepsi|tümünü|tamamını|bütün\w*|tüm\s+(?:madde|iste|iş)\w*|istenen(?:ler)?(?:in|i)?\s+(?:hepsi|tümü)\w*|"
    r"maddeler\w*\s+(?:uygula|yap|gerçekleştir)|istenenleri|ne\s+isteniyorsa|gereğini\s+yap)", re.IGNORECASE)


def plan_istegi_mi(mesaj: str) -> bool:
    k = tr_kucuk(mesaj)
    if not _PLAN_ISTEGI.search(k):
        return False
    return any(f in k for f in ("yap", "uygula", "gerçekleştir", "hazırla", "tamamla", "başla", "işle"))


def yaziya_uydurma_istegi_mi(mesaj: str) -> bool:
    """'Excel'i yazıya uygun şekilde revize et', 'X.pdf'e göre düzenle': yazının tamamının uygulanması isteniyor.
    Belirli tek bir iş ('yazıya göre tevkifat hesapla') ya da tek madde anılıyorsa bu değildir."""
    k = tr_kucuk(mesaj)
    yazi = re.search(r"\.(pdf|docx|txt|png|jpe?g)\b|\b(yazı|belge|talimat)", k)
    if not yazi or "?" in mesaj or onerilen_arac(mesaj) or re.search(r"\d+\s*\.?\s*madde", k):
        return False
    govde = _DOSYA_ADI.sub(" ", k)
    return bool(re.search(r"\b(uygun|göre|doğrultusunda|uyarınca|yazanlar|istenen|istediği|belirtilen|revize|uyarla|"
                          r"uygula)", govde)
                and re.search(r"\b(revize|düzenle|güncelle|uyarla|uygula|hazırla|yap|değiştir|düzelt|işle|getir)", govde))


def plan_olustur(analiz: YaziAnalizi, ana_sayfa: str | None, belge: str | None, sutunlar: list[str]) -> Plan:
    adimlar = []
    for i, madde in enumerate(analiz.maddeler, start=1):
        adimlar.append(Adim(no=i, istek=madde, sayfa=ana_sayfa, belirsizlik=belirsizlik(madde)))
    grup = tablo_grubu(analiz.maddeler)
    for a in adimlar:
        if a.no in grup:
            a.grup = grup
    return Plan(adimlar=adimlar, son_tarih=analiz.son_tarih, belge=belge)


def tablo_grubu(maddeler: list[str]) -> tuple[int, ...]:
    """Tek bir tablonun özelliklerini (kırılım, sütunlar, sıralama, şablon) anlatan maddelerin numaraları.
    Bunlar ayrı işler değildir: tek tek uygulanırsa her madde bir öncekinin tablosunu bozar."""
    grup = []
    for i, madde in enumerate(maddeler, start=1):
        k = tr_kucuk(madde)
        if onerilen_arac(madde) or re.search(r"ayrı (bir )?(sayfa|liste|tablo)", k):
            continue
        if k.startswith("tablo") or "sütun" in k or "genel toplam satırı" in k:
            grup.append(i)
    return tuple(grup) if len(grup) > 1 else ()


_GENEL_KELIMELER = {"adi", "ad", "kod", "kodu", "no", "sira", "sirasi", "tutar", "tutari", "toplam", "toplami",
                    "genel", "haric", "dahil", "ve"}


def eksik_basliklar(sablon: list[str], sayfalar: dict[str, pd.DataFrame]) -> list[str]:
    """Yazıdaki tablo şablonunda istenip Excel'de karşılığı olmayan başlıklar ('Harcama Birimi' ~ 'Birim Adı')."""
    veri = {k[:5] for df in sayfalar.values() for s in df.columns for k in kelimeler(s) if k not in _GENEL_KELIMELER}
    adlar = {ascii_anahtar(a) for a in sayfalar}
    tarih_var = any(pd.api.types.is_datetime64_any_dtype(df[s]) for df in sayfalar.values() for s in df.columns)
    eksik = []
    for baslik in sablon:
        if ascii_anahtar(baslik) in adlar or (baslik in AY_ADLARI and tarih_var):
            continue
        anlamli = {k[:5] for k in kelimeler(baslik) if k not in _GENEL_KELIMELER}
        if anlamli and not anlamli & veri:
            eksik.append(baslik)
    return eksik


def belirsizlik(madde: str) -> str | None:
    """Oran gerektiren ama oran yazılmamış maddeler gibi açık noktalar."""
    k = tr_kucuk(madde)
    oran_var = bool(re.search(r"\d+\s*/\s*\d+|%\s*\d+|\d+\s*%|yüzde\s*\d+", k))
    if any(a in k for a in ("tevkifat", "kâr", "kar ", "genel yönetim")) and not oran_var:
        return "Oran yazıda belirtilmemiş; uygulamadan önce size sorulacak."
    if any(a in k for a in ("dağıt", "paylaştır")) and "oranında" not in k and "göre" not in k:
        return "Dağıtım anahtarı yazıda belirtilmemiş; uygulamadan önce size sorulacak."
    return None
