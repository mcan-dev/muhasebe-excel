"""Kabul testleri – gerçek yerel modelle (Ollama) uçtan uca. Yavaştır; çalıştırma: pytest -m model tests/kabul

Muhasebeci gibi mesaj yazılır, asistan onay istedikçe 'Onayla'ya basılır, sonuç çalışma kitabından ve indirilen
Excel'den kontrol edilir.
"""
from __future__ import annotations

from decimal import Decimal

import pytest

from conftest import excel_degerleri, ikinci_set_beklenen, onaylari_ver, oturum, para, sayilari_cikar, tr

pytestmark = pytest.mark.model

MADDE_ANAHTARLARI = [("mükerrer",), ("temsil", "kabul edilmeyen"), ("genel", "dağıt"), ("icmal",), ("tevkifat",),
                     ("hakediş",)]


def _kucuk(m: str) -> str:
    return m.replace("İ", "i").replace("I", "ı").lower()


# ----------------------------------------------------------------------------- K1
@pytest.mark.parametrize("yazi", ["talimat_yazisi.docx", "talimat_yazisi.pdf", "talimat_yazisi_taranmis.pdf"])
def test_k1_yazi_ozeti(yazi):
    o = oturum("giderler_2026.xlsx", yazi)
    tur = o.mesaj("Bakanlıktan gelen yazıyı özetle, bizden ne isteniyor?")
    metin = _kucuk(tur.yanit)
    for anahtarlar in MADDE_ANAHTARLARI:
        assert any(a in metin for a in anahtarlar), (anahtarlar, tur.yanit)
    assert "18.12.2026" in tur.yanit
    assert not o.c.degisenler(o.c.anlik()) and len(o.c.sayfalar["Giderler"]) == 14, "özet hiçbir şeyi değiştirmemeli"


# ----------------------------------------------------------------------------- K2
def test_k2_mukerreri_sil_sohbetle():
    o = oturum("giderler_2026.xlsx")
    tur = o.mesaj("Mükerrer faturayı sil")
    assert o.bekleyen, "silmeden önce onay sorulmalı"
    assert "F-002" in tur.yanit and len(o.c.sayfalar["Giderler"]) == 14
    o.onayla()
    df = o.c.sayfalar["Giderler"]
    assert len(df) == 13 and (df["Fatura No"] == "F-002").sum() == 1


# ----------------------------------------------------------------------------- K8 + K3–K7 + K10
def test_k8_hepsini_yap_tek_mesaj():
    o = oturum("giderler_2026.xlsx", "talimat_yazisi.pdf")
    tur = o.mesaj("Yazıda istenenlerin hepsini yap")
    turlar = onaylari_ver(o, tur, en_fazla=25)
    sohbet = "\n".join(t.yanit for t in [*o.turlar])
    c = o.c
    df = c.sayfalar["Giderler"]
    # K2
    assert (df["Fatura No"] == "F-002").sum() == 1
    # K3
    assert c.sayfalar["Kabul Edilmeyen"]["Fatura No"].tolist() == ["F-013"]
    # K5
    toplam = df.groupby("Proje Kodu")["Matrah"].sum()
    assert para(toplam["SSB-01"]) == Decimal("690314.06") and para(toplam["SSB-02"]) == Decimal("772686.44")
    # K6
    tev = dict(zip(df["Fatura No"], df["Tevkifat"]))
    assert para(tev["F-003"]) == Decimal("43200") and para(df["Tevkifat"].sum()) == Decimal("71100")
    # K7
    h = c.sayfalar["Hakediş"]
    hak = [s for s in h.columns if "hakediş" in s.lower()][0]
    d = {str(k): para(v) for k, v in zip(h[h.columns[0]], h[hak])}
    assert d["SSB-01"] == Decimal("804906.19") and d["SSB-02"] == Decimal("900952.39")
    # İcmal (madde 4) oluşmuş
    assert any("icmal" in _kucuk(s) for s in c.sayfalar)
    # K10: sohbetteki tutarlar Excel'de birebir var
    degerler = excel_degerleri(o.excel())
    excel_sayilari = {para(v) for s in degerler.values() for v in s.values() if isinstance(v, (int, float))}
    eksik = [str(s) for s in sayilari_cikar(sohbet) if s not in excel_sayilari]
    assert not eksik, eksik
    assert len(turlar) >= 3, "plan onayı ve silme/taşıma onayları istenmeli"


# ----------------------------------------------------------------------------- K14
IFADELER = {
    "mukerrer": ["Mükerrer faturaları sil", "Aynı faturadan iki tane olanları temizle",
                 "Listede tekrar eden kayıtlar var, fazlasını kaldır"],
    "tasi": ["Temsil ağırlama giderlerini Kabul Edilmeyen sayfasına gerekçesiyle taşı",
             "Temsil-ağırlama masraflarını kabul edilmeyenler sayfasına al, nedenini de yaz",
             "Temsil ağırlama kalemlerini listeden çıkarıp 'Kabul Edilmeyen' diye ayrı bir sayfaya koy, gerekçe ekle"],
    "dagit": ["GENEL giderleri SSB-01 ve SSB-02'ye personel tutarları oranında dağıt",
              "Genel kodlu masrafı projelere personel giderine göre paylaştır",
              "GENEL'deki tutarı iki projeye bölüştür, anahtar personel giderleri olsun"],
    "icmal": ["Proje ve gider türüne göre KDV hariç icmal hazırla",
              "Her proje için gider türü kırılımında matrah toplamlarını çıkar",
              "KDV'siz tutarlarla proje-gider türü özet tablosu yap"],
    "tevkifat": ["Hizmet ve danışmanlıkta KDV'nin 9/10'u kadar tevkifat hesapla",
                 "Hizmet ile danışmanlık faturalarına 9/10 tevkifat uygula",
                 "Danışmanlık ve hizmet alımları için %90 KDV tevkifatı sütunu ekle"],
    "hakedis": ["Toplam gidere %6 genel yönetim, sonra %10 kâr ekleyip proje bazında hakediş bul",
                "Projelerin hakedişini hesapla: önce %6 genel yönetim gideri, sonra %10 kâr",
                "Gider toplamına yüzde 6 genel yönetim ve üstüne yüzde 10 kâr koyarak her proje için hakediş çıkar"],
}
ONCEKI_ADIM = {"mukerrer": 0, "tasi": 1, "dagit": 2, "icmal": 3, "tevkifat": 3, "hakedis": 3}


def _kontrol(o, is_):
    c = o.c
    df = c.sayfalar["Giderler"]
    if is_ == "mukerrer":
        assert len(df) == 13 and (df["Fatura No"] == "F-002").sum() == 1
    elif is_ == "tasi":
        ke = [s for s in c.sayfalar if "kabul" in s.lower()]
        assert ke and c.sayfalar[ke[0]]["Fatura No"].tolist() == ["F-013"] and len(df) == 12
    elif is_ == "dagit":
        t = df.groupby("Proje Kodu")["Matrah"].sum()
        assert para(t["SSB-01"]) == Decimal("690314.06") and para(t["SSB-02"]) == Decimal("772686.44")
    elif is_ == "icmal":
        yeni = [s for s in c.degisenler(o._test_anlik) if s != "Giderler"]
        assert yeni, "icmal sayfası oluşmalı"
        cikti = c.cikti(yeni[0])
        degerler = {para(v) for s in cikti.columns for v in cikti[s] if isinstance(v, (int, float))}
        assert Decimal("1463000.50") in degerler, "KDV hariç genel toplam icmalde görünmeli"
    elif is_ == "tevkifat":
        tev = [s for s in df.columns if "tevkifat" in s.lower()]
        assert tev and para(df[tev[0]].sum()) == Decimal("71100") and df[tev[0]].notna().all()
    elif is_ == "hakedis":
        sayfa = [s for s in c.sayfalar if "hakediş" in s.lower() or "hakedis" in s.lower()]
        assert sayfa
        h = c.sayfalar[sayfa[0]]
        degerler = {para(v) for s in h.columns for v in h[s] if isinstance(v, (int, float))}
        assert Decimal("804906.19") in degerler and Decimal("900952.39") in degerler


@pytest.mark.parametrize("is_,i", [(k, i) for k in IFADELER for i in range(3)])
def test_k14_farkli_ifadeler_ayni_sonuc(is_, i):
    from test_kabul_araclar import ADIMLAR, _uygula

    o = oturum("giderler_2026.xlsx")
    for a, p in ADIMLAR[:ONCEKI_ADIM[is_]]:
        _uygula(o, a, dict(p))
    o._test_anlik = o.c.anlik()
    tur = o.mesaj(IFADELER[is_][i])
    onaylari_ver(o, tur)
    try:
        _kontrol(o, is_)
    except AssertionError as e:  # tanı için: bu turda çağrılan araçlar
        import json
        dokum = [f"{x['arac']} {json.dumps(x['parametreler'], ensure_ascii=False)[:200]} -> {x['sonuc'][:160]}"
                 for t in o.turlar for x in t.olaylar]
        raise AssertionError(f"{e}\nAraç çağrıları:\n" + "\n".join(dokum)) from e


# ----------------------------------------------------------------------------- K15
def test_k15_ikinci_set_hepsini_yap():
    b = ikinci_set_beklenen()
    o = oturum("ikinci_set.xlsx", "ikinci_set_yazisi.docx")
    tur = o.mesaj("Yazıdaki maddelerin hepsini uygula")
    onaylari_ver(o, tur, en_fazla=25)
    df = o.c.sayfalar["Masraf Listesi"]
    toplam = df.groupby("Proje")["Tutar (KDV Hariç)"].sum()
    for p, v in b["sonrasi"].items():
        assert para(toplam[p]) == v
    tev = [s for s in df.columns if "tevkifat" in s.lower()][0]
    assert para(df[tev].sum()) == b["tevkifat_toplam"]
    h = [o.c.sayfalar[s] for s in o.c.sayfalar if "hakediş" in s.lower()][0]
    degerler = {para(v) for s in h.columns for v in h[s] if isinstance(v, (int, float))}
    for v in b["hakedis"].values():
        assert v in degerler


# ----------------------------------------------------------------------------- K16
@pytest.mark.parametrize("mesaj", ["Hizmet alımlarına tevkifat hesapla",
                                   "Projelere genel yönetim gideri ve kâr ekleyip hakediş bul"])
def test_k16_belirsizse_tek_soru(mesaj):
    o = oturum("giderler_2026.xlsx")
    once = o.c.anlik()
    tur = o.mesaj(mesaj)
    assert tur.yanit.count("?") == 1, tur.yanit
    assert not o.c.degisenler(once), "oran bilinmeden hesap yapılmamalı"
