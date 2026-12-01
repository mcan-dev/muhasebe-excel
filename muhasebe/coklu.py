"""Birden fazla dosyayla çalışan araçlar: alt alta birleştirme, bilgi getirme (DÜŞEYARA), mutabakat.

Ana tablo `Oturum.df` (bizim kayıtlar), diğer dosyalar `Oturum.ekler` içinde "dosya2", "dosya3"... adlarıyla durur.
Eşleştirmenin tamamı sabit Python kodudur; model yalnızca hangi sütunların eşleştiğini söyler.
"""
from __future__ import annotations

import pandas as pd

from .tools import (
    _STR_LISTE,
    MUTABAKAT_DURUMLARI,
    AracHatasi,
    Oturum,
    _sayiya_cevir,
    _sutun_kontrol,
    arac,
)

_ESLESME = {
    "type": "object",
    "description": "Ana tablodaki sütun -> diğer tablodaki karşılığı, örn. {\"Fatura No\": \"Belge No\"}",
}
_TABLO = {"type": "string", "description": "Diğer dosyanın adı: dosya2, dosya3..."}


def _ek_tablo(o: Oturum, tablo: str) -> pd.DataFrame:
    if tablo not in o.ekler:
        mevcut = ", ".join(f"{k} ({o.ek_adlari.get(k, k)})" for k in o.ekler) or "yok"
        raise AracHatasi(f"'{tablo}' adında bir dosya yok. Yüklü diğer dosyalar: {mevcut}")
    return o.ekler[tablo]


def _karsi_sutun_kontrol(df: pd.DataFrame, sutunlar, tablo: str) -> None:
    yok = [s for s in sutunlar if s not in df.columns]
    if yok:
        raise AracHatasi(
            f"{tablo} içinde bulunamayan sütun(lar): {', '.join(yok)}. "
            f"{tablo} sütunları: {', '.join(map(str, df.columns))}"
        )


def _anahtar_metni(seri: pd.Series) -> pd.Series:
    """Eşleştirme anahtarını normalleştirir: boşluk ve büyük/küçük harf farkı, 1001.0 ve 0001001 → 1001."""
    if pd.api.types.is_float_dtype(seri):
        seri = seri.map(lambda v: None if pd.isna(v) else (str(int(v)) if float(v).is_integer() else str(v)))
    metin = seri.astype(str).where(seri.notna(), "")
    metin = metin.str.strip().str.upper().str.replace(r"\s+", "", regex=True)
    metin = metin.where(~metin.isin(["NAN", "NONE", "NAT"]), "")
    sadece_rakam = metin.str.fullmatch(r"\d+")
    return metin.where(~sadece_rakam, metin.str.lstrip("0").replace("", "0"))


def _birlesik_anahtar(df: pd.DataFrame, sutunlar: list[str]) -> pd.Series:
    parcalar = [_anahtar_metni(df[s]) for s in sutunlar]
    anahtar = parcalar[0]
    for p in parcalar[1:]:
        anahtar = anahtar + "|" + p
    bos = pd.concat(parcalar, axis=1).eq("").all(axis=1)
    return anahtar.where(~bos, "")


def _eslesme_yonunu_duzelt(A: pd.DataFrame, B: pd.DataFrame, eslesme: dict[str, str]) -> dict[str, str]:
    """{diğer: ana} yönünde ters verilmiş eşleşmeyi, tek anlamlıysa {ana: diğer} olarak çevirir."""
    if not eslesme:
        return eslesme
    dogru = all(k in A.columns for k in eslesme) and all(v in B.columns for v in eslesme.values())
    ters = all(k in B.columns for k in eslesme) and all(v in A.columns for v in eslesme.values())
    return {v: k for k, v in eslesme.items()} if ters and not dogru else eslesme


def _isaret_kontrol(eslesme: dict[int, int], a_tutar: pd.Series, b_tutar: pd.Series, tol: float,
                    ters: bool) -> None:
    """Anahtarla eşleşen kayıtlarda işaret ayarı açıkça yanlışsa (ör. hepsi ters işaretle tutuyorsa) durdurur."""
    if len(eslesme) < 3:
        return
    simdi = sum(abs(a_tutar[i] - b_tutar[j]) <= tol + 1e-9 for i, j in eslesme.items())
    tersi = sum(abs(a_tutar[i] + b_tutar[j]) <= tol + 1e-9 for i, j in eslesme.items())
    n = len(eslesme)
    if simdi <= 0.2 * n and tersi >= 0.8 * n:
        raise AracHatasi(
            f"İşaret ayarı yanlış görünüyor: karsi_isaret_ters={str(ters).lower()} ile eşleşen {n} kaydın "
            f"{simdi} tanesi tutuyor, tersiyle {tersi} tanesi tutar. "
            f"karsi_isaret_ters={str(not ters).lower()} yapıp tekrar dene."
        )


@arac(
    "tablolari_listele",
    "Karşılaştırma için yüklenen diğer dosyaları, satır sayılarını ve sütunlarını listeler.",
    degistirir=False,
)
def tablolari_listele(o: Oturum) -> str:
    if not o.ekler:
        return "Ana dosya dışında yüklenmiş dosya yok."
    satirlar = []
    for ad, t in o.ekler.items():
        satirlar.append(f"{ad} ({o.ek_adlari.get(ad, ad)}): {len(t)} satır")
        for s in t.columns:
            satirlar.append(f"  - {s}: örnek {t[s].dropna().head(2).tolist()}")
    return "\n".join(satirlar)


@arac(
    "alt_alta_ekle",
    "Diğer dosyanın satırlarını ana tablonun altına ekler (şube/ay dosyalarını tek tabloda toplamak için). "
    "Sütunlar ada göre hizalanır; farklı adlı sütunlar için `eslesme` ver.",
    {
        "tablo": _TABLO,
        "eslesme": {"type": "object", "description": "Diğer tablodaki ad -> ana tablodaki ad (isteğe bağlı)"},
        "kaynak_sutunu": {"type": "string", "description": "Verilirse her satırın hangi dosyadan geldiği bu "
                          "sütuna yazılır, örn. 'Kaynak'"},
    },
    ["tablo"],
)
def alt_alta_ekle(o: Oturum, tablo: str, eslesme: dict[str, str] | None = None,
                  kaynak_sutunu: str | None = None) -> str:
    diger = _ek_tablo(o, tablo).copy()
    if eslesme:
        _karsi_sutun_kontrol(diger, list(eslesme), tablo)
        diger = diger.rename(columns=eslesme)
    ana = o.df.copy()
    if kaynak_sutunu:
        if kaynak_sutunu not in ana.columns:
            ana[kaynak_sutunu] = "Ana dosya"
        diger[kaynak_sutunu] = o.ek_adlari.get(tablo, tablo)
    sadece_diger = [s for s in diger.columns if s not in ana.columns]
    sadece_ana = [s for s in ana.columns if s not in diger.columns]
    once = len(ana)
    o.df = pd.concat([ana, diger], ignore_index=True)
    mesaj = f"{tablo} dosyasından {len(diger)} satır eklendi; toplam {len(o.df)} satır (önce {once})."
    if sadece_diger:
        mesaj += f" UYARI: sadece {tablo} dosyasında olan sütunlar yeni sütun olarak eklendi: {', '.join(sadece_diger)}."
    if sadece_ana:
        mesaj += f" {tablo} dosyasında olmayan sütunlar boş kaldı: {', '.join(sadece_ana)}."
    return mesaj


@arac(
    "bilgi_getir",
    "Excel'deki DÜŞEYARA gibi: ortak sütun(lar)a göre diğer dosyadan sütun getirip ana tabloya ekler. "
    "Satır sayısı değişmez.",
    {"tablo": _TABLO, "anahtar_eslesme": _ESLESME, "getirilecek_sutunlar": _STR_LISTE},
    ["tablo", "anahtar_eslesme", "getirilecek_sutunlar"],
)
def bilgi_getir(o: Oturum, tablo: str, anahtar_eslesme: dict[str, str], getirilecek_sutunlar: list[str]) -> str:
    diger = _ek_tablo(o, tablo)
    if not anahtar_eslesme:
        raise AracHatasi("En az bir anahtar sütun eşleşmesi gerekli.")
    anahtar_eslesme = _eslesme_yonunu_duzelt(o.df, diger, anahtar_eslesme)
    _sutun_kontrol(o.df, list(anahtar_eslesme))
    _karsi_sutun_kontrol(diger, list(anahtar_eslesme.values()) + list(getirilecek_sutunlar), tablo)
    ka = _birlesik_anahtar(o.df, list(anahtar_eslesme))
    kb = _birlesik_anahtar(diger, list(anahtar_eslesme.values()))
    dolu = kb != ""
    tekrar = int(kb[dolu].duplicated().sum())
    sozluk = diger.assign(_k=kb)[dolu].drop_duplicates("_k").set_index("_k")
    eklenen = []
    for s in getirilecek_sutunlar:
        hedef = s if s not in o.df.columns else f"{s} ({tablo})"
        o.df[hedef] = ka.map(sozluk[s]).values
        eklenen.append(hedef)
    bulunan = int(ka.isin(sozluk.index).sum())
    mesaj = f"Eklenen sütunlar: {', '.join(eklenen)}. {len(o.df)} satırın {bulunan} tanesi için karşılık bulundu."
    if bulunan < len(o.df):
        mesaj += f" {len(o.df) - bulunan} satırda karşılık yok (boş bırakıldı)."
    if tekrar:
        mesaj += f" UYARI: {tablo} içinde aynı anahtara sahip {tekrar} tekrar satır var; ilk karşılık kullanıldı."
    return mesaj


@arac(
    "mutabakat",
    "Ana tablo (bizim kayıtlar) ile diğer dosyayı (karşı taraf: cari ekstre, banka ekstresi, e-fatura listesi) "
    "karşılaştırır. Önce anahtar sütun(lar)la (fatura/belge no) eşleştirir; anahtar yoksa veya "
    "tutarla_eslestir=true ise kalanları tutar (ve varsa tarih toleransı) ile eşleştirir. Her satıra Durum "
    "yazılır: Eşleşti, Tarih farkı, Tutar farkı, Sadece bizde, Sadece karşı tarafta. "
    "Excel çıktısına Özet ve her durum için ayrı sayfa eklenir.",
    {
        "tablo": _TABLO,
        "tutar_sutunu": {"type": "string", "description": "Ana tablodaki tutar sütunu"},
        "karsi_tutar_sutunu": {"type": "string", "description": "Diğer tablodaki tutar sütunu"},
        "anahtar_eslesme": _ESLESME,
        "tarih_sutunu": {"type": "string", "description": "Ana tablodaki tarih sütunu (isteğe bağlı)"},
        "karsi_tarih_sutunu": {"type": "string", "description": "Diğer tablodaki tarih sütunu (isteğe bağlı)"},
        "tarih_toleransi_gun": {"type": "integer", "description": "Tarihler en fazla kaç gün farklı olabilir "
                                "(banka için genelde 3). Varsayılan 0"},
        "tutar_toleransi": {"type": "number", "description": "Kabul edilen tutar farkı, varsayılan 0.01"},
        "karsi_isaret_ters": {"type": "boolean", "description": "Varsayılan false. SADECE karşı taraftaki "
                              "tutarlar ters işaretliyse true (ör. bizde ödeme 500, bankada -500)"},
        "tutarla_eslestir": {"type": "boolean", "description": "Anahtarla eşleşmeyenleri tutar+tarihle de "
                             "eşleştir. Anahtar verilmezse otomatik true"},
    },
    ["tablo", "tutar_sutunu", "karsi_tutar_sutunu"],
)
def mutabakat(
    o: Oturum, tablo: str, tutar_sutunu: str, karsi_tutar_sutunu: str,
    anahtar_eslesme: dict[str, str] | None = None,
    tarih_sutunu: str | None = None, karsi_tarih_sutunu: str | None = None,
    tarih_toleransi_gun: int = 0, tutar_toleransi: float = 0.01,
    karsi_isaret_ters: bool = False, tutarla_eslestir: bool | None = None,
) -> str:
    A = o.df.reset_index(drop=True)
    B = _ek_tablo(o, tablo).reset_index(drop=True)
    anahtar_eslesme = _eslesme_yonunu_duzelt(A, B, dict(anahtar_eslesme or {}))
    if bool(tarih_sutunu) != bool(karsi_tarih_sutunu):
        raise AracHatasi("Tarih kullanılacaksa hem tarih_sutunu hem karsi_tarih_sutunu verilmeli.")
    if "Durum" in A.columns or "Fark" in A.columns:
        raise AracHatasi("Tabloda zaten 'Durum' veya 'Fark' sütunu var; önce silin ya da yeniden adlandırın.")
    _sutun_kontrol(A, list(anahtar_eslesme) + [tutar_sutunu] + ([tarih_sutunu] if tarih_sutunu else []))
    _karsi_sutun_kontrol(
        B,
        list(anahtar_eslesme.values()) + [karsi_tutar_sutunu] + ([karsi_tarih_sutunu] if karsi_tarih_sutunu else []),
        tablo,
    )
    if tutarla_eslestir is None:
        tutarla_eslestir = not anahtar_eslesme
    tol = abs(float(0.01 if tutar_toleransi is None else tutar_toleransi))
    gun = abs(int(tarih_toleransi_gun or 0))

    a_tutar = _sayiya_cevir(A[tutar_sutunu]).astype(float)
    b_tutar = _sayiya_cevir(B[karsi_tutar_sutunu]).astype(float) * (-1 if karsi_isaret_ters else 1)
    a_tarih = pd.to_datetime(A[tarih_sutunu], dayfirst=True, errors="coerce") if tarih_sutunu else None
    b_tarih = pd.to_datetime(B[karsi_tarih_sutunu], dayfirst=True, errors="coerce") if karsi_tarih_sutunu else None

    def gun_farki(i: int, j: int) -> int | None:
        if a_tarih is None or pd.isna(a_tarih[i]) or pd.isna(b_tarih[j]):
            return None
        return abs((a_tarih[i] - b_tarih[j]).days)

    eslesme: dict[int, int] = {}

    # 1) Anahtarla birebir eşleştirme. Aynı anahtar birden fazla kez geçiyorsa sırayla eşlenir.
    if anahtar_eslesme:
        ka = _birlesik_anahtar(A, list(anahtar_eslesme))
        kb = _birlesik_anahtar(B, list(anahtar_eslesme.values()))
        ka_n = ka + "#" + ka.groupby(ka).cumcount().astype(str)
        kb_n = kb + "#" + kb.groupby(kb).cumcount().astype(str)
        b_harita = {k: j for j, k in kb_n.items() if kb[j] != ""}
        for i, k in ka_n.items():
            if ka[i] != "" and k in b_harita:
                eslesme[i] = b_harita[k]
        _isaret_kontrol(eslesme, a_tutar, b_tutar, tol, karsi_isaret_ters)

    # 2) Kalanları tutar (+ tarih toleransı) ile eşleştirme. Kuruş bazında kovalar: büyük dosyada da hızlı.
    if tutarla_eslestir:
        kullanilan = set(eslesme.values())
        kovalar: dict[int, list[int]] = {}
        for j, v in b_tutar.items():
            if j not in kullanilan and pd.notna(v):
                kovalar.setdefault(round(v * 100), []).append(j)
        adim = int(round(tol * 100))
        for i, v in a_tutar.items():
            if i in eslesme or pd.isna(v):
                continue
            if adim <= 10000:
                merkez = round(v * 100)
                adaylar = [j for c in range(merkez - adim, merkez + adim + 1) for j in kovalar.get(c, [])]
            else:
                adaylar = [j for js in kovalar.values() for j in js]
            adaylar = [j for j in adaylar if abs(v - b_tutar[j]) <= tol + 1e-9]
            if a_tarih is not None:
                adaylar = [j for j in adaylar if (g := gun_farki(i, j)) is not None and g <= gun]
                adaylar.sort(key=lambda j: (gun_farki(i, j), abs(v - b_tutar[j])))
            else:
                adaylar.sort(key=lambda j: abs(v - b_tutar[j]))
            if adaylar:
                j = adaylar[0]
                eslesme[i] = j
                kovalar[round(b_tutar[j] * 100)].remove(j)

    # 3) Sonuç tablosu
    karsi_sutunlar = list(dict.fromkeys(
        list(anahtar_eslesme.values()) + [karsi_tutar_sutunu] + ([karsi_tarih_sutunu] if karsi_tarih_sutunu else [])
    ))
    yeni_ad = {s: f"Karşı: {s}" for s in karsi_sutunlar}
    # Karşı taraftaki "1.234,56" / "01.10.2026" gibi metinler çıktıda gerçek sayı/tarih olsun.
    B = B.copy()
    B[karsi_tutar_sutunu] = _sayiya_cevir(B[karsi_tutar_sutunu]).astype(float)
    if b_tarih is not None:
        B[karsi_tarih_sutunu] = b_tarih

    sol = A.copy()
    bidx = [eslesme.get(i) for i in A.index]
    for s in karsi_sutunlar:
        sol[yeni_ad[s]] = [B.at[j, s] if j is not None else None for j in bidx]
    farklar, durumlar = [], []
    for i, j in zip(A.index, bidx):
        if j is None:
            farklar.append(a_tutar[i])
            durumlar.append("Sadece bizde")
            continue
        fark = a_tutar[i] - b_tutar[j]
        farklar.append(fark)
        g = gun_farki(i, j)
        if pd.isna(fark) or abs(fark) > tol + 1e-9:
            durumlar.append("Tutar farkı")
        elif g is not None and g > gun:
            durumlar.append("Tarih farkı")
        else:
            durumlar.append("Eşleşti")
    sol["Fark"] = farklar
    sol["Durum"] = durumlar

    eslenen_b = set(eslesme.values())
    eslesmeyen_b = [j for j in B.index if j not in eslenen_b]
    sag = B.loc[eslesmeyen_b, karsi_sutunlar].rename(columns=yeni_ad)
    sag["Fark"] = (-b_tutar[eslesmeyen_b]).values
    sag["Durum"] = "Sadece karşı tarafta"

    sonuc = pd.concat([sol, sag], ignore_index=True)
    sonuc["Fark"] = pd.to_numeric(sonuc["Fark"], errors="coerce").round(2)
    sonuc = sonuc[["Durum"] + [c for c in sonuc.columns if c != "Durum"]]
    o.df = sonuc
    o.mutabakat = {"tablo": tablo, "tutar": tutar_sutunu, "karsi_tutar": yeni_ad[karsi_tutar_sutunu]}
    if o.bicimler.get(tutar_sutunu) == "para":
        o.bicimler["Fark"] = o.bicimler[yeni_ad[karsi_tutar_sutunu]] = "para"

    sayim = sonuc["Durum"].value_counts()
    parcalar = [f"{d}: {int(sayim.get(d, 0))}" for d in MUTABAKAT_DURUMLARI if sayim.get(d, 0)]
    mesaj = f"Mutabakat tamamlandı ({len(A)} kayıt bizde, {len(B)} kayıt karşı tarafta). " + ", ".join(parcalar) + "."
    if sayim.get("Tutar farkı", 0):
        fark_toplam = sonuc.loc[sonuc["Durum"] == "Tutar farkı", "Fark"].sum()
        mesaj += f" Tutar farklarının toplamı: {fark_toplam:,.2f}."
    return mesaj
