"""Kabul testleri – araç düzeyi (modelsiz, hızlı). Model testleri: test_kabul_model.py (pytest -m model)."""
from __future__ import annotations

import time
from decimal import Decimal

import pandas as pd
import pytest

from conftest import dosya, excel_degerleri, ikinci_set_beklenen, oturum, para, tr


def _giderler(o):
    return o.c.sayfalar["Giderler"]


def _uygula(o, arac, prm):
    """Aracı çalıştırır; onay isterse onaylar. Son mesajı döner."""
    from muhasebe.tools import calistir

    o.c.yeni_tur()  # arayüzde her işlem ayrı bir sohbet turudur (geri al adımı)
    mesaj = calistir(o.c, arac, prm)
    if o.c.bekleyen:
        mesaj = o.onayla().yanit
    return mesaj


ADIMLAR = [
    ("mukerrer_sil", {"sayfa": "Giderler"}),
    ("satirlari_tasi", {"sayfa": "Giderler", "kosul": "`Gider Türü` == 'Temsil-ağırlama'",
                        "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Temsil ve ağırlama gideri kabul edilmez"}),
    ("oransal_dagit", {"sayfa": "Giderler", "dagitilacak": "GENEL", "anahtar_kosul": "`Gider Türü` == 'Personel'"}),
    ("icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu", "Gider Türü"], "degerler": ["Matrah"]}),
    ("tevkifat_hesapla", {"sayfa": "Giderler", "kosul": "`Gider Türü` in ['Hizmet', 'Danışmanlık']",
                          "oran": "9/10"}),
    ("hakedis_hesapla", {"sayfa": "Giderler", "grup_sutunu": "Proje Kodu",
                         "oranlar": [{"ad": "Genel Yönetim Gideri", "oran": "%6"}, {"ad": "Kâr", "oran": "%10"}]}),
]


def _hazir(n_adim: int, yazi: str = "talimat_yazisi.docx"):
    o = oturum("giderler_2026.xlsx", yazi)
    mesajlar = [_uygula(o, a, dict(p)) for a, p in ADIMLAR[:n_adim]]
    return o, mesajlar


# ----------------------------------------------------------------------------- K1 / H6
@pytest.mark.parametrize("yazi", ["talimat_yazisi.docx", "talimat_yazisi.pdf", "talimat_yazisi_taranmis.pdf"])
def test_k1_yazi_analizi_6_madde_ve_son_tarih(yazi):
    from muhasebe.planlayici import yazi_analizi

    o = oturum(yazi)
    analiz = yazi_analizi(o.c.belgeler[yazi].metin)
    assert len(analiz.maddeler) == 6, analiz.maddeler
    anahtarlar = ["mükerrer", "temsil", "genel", "icmal", "tevkifat", "hakediş"]
    for madde, anahtar in zip(analiz.maddeler, anahtarlar):
        assert anahtar in madde.lower().replace("i̇", "i"), (anahtar, madde)
    assert analiz.son_tarih == "18.12.2026"
    assert "9/10" in analiz.maddeler[4] and "SSB-01" in analiz.maddeler[2]


# ----------------------------------------------------------------------------- K2 / H1
def test_k2_mukerrer_onay_ister_ve_yalniz_bir_f002_siler():
    from muhasebe.tools import calistir

    o = oturum("giderler_2026.xlsx")
    mesaj = calistir(o.c, "mukerrer_sil", {"sayfa": "Giderler"})
    assert len(_giderler(o)) == 14, "onaydan önce hiçbir şey silinmemeli"
    assert o.bekleyen and "1 satır silinecek" in mesaj and "F-002" in mesaj
    o.onayla()
    df = _giderler(o)
    assert len(df) == 13 and (df["Fatura No"] == "F-002").sum() == 1


def test_h1_cok_satir_silinecekse_ayrica_uyarir_ve_tumu_silinemez():
    from muhasebe.tools import calistir

    from muhasebe.tools import AracHatasi

    o = oturum("giderler_2026.xlsx")
    # %20'den fazlası (14 satırın 8'i) → onay + ayrıca uyarı; vazgeçince hiçbir şey değişmez
    mesaj = calistir(o.c, "satir_sil", {"sayfa": "Giderler", "kosul": "`Matrah` > 50000"})
    assert o.bekleyen and "%" in mesaj and "dikkat" in mesaj.lower()
    o.vazgec()
    assert len(_giderler(o)) == 14 and not o.bekleyen
    # H1: "mükerreri sil" tüm tabloyu silemez – koşul bütün satırları seçiyorsa işlem reddedilir
    with pytest.raises(AracHatasi):
        calistir(o.c, "satir_sil", {"sayfa": "Giderler", "kosul": "`Matrah` > 1000"})
    assert len(_giderler(o)) == 14 and not o.bekleyen


# ----------------------------------------------------------------------------- K3
def test_k3_kabul_edilmeyen_yalniz_f013_gerekceli():
    o, _ = _hazir(2)
    ke = o.c.sayfalar["Kabul Edilmeyen"]
    assert ke["Fatura No"].tolist() == ["F-013"]
    gerekce = [s for s in ke.columns if "gerek" in s.lower()]
    assert gerekce and str(ke[gerekce[0]].iloc[0]).strip()
    assert "F-013" not in _giderler(o)["Fatura No"].tolist() and len(_giderler(o)) == 12


# ----------------------------------------------------------------------------- K4 / K5
def test_k4_k5_dagitim_oncesi_ve_sonrasi():
    o, mesajlar = _hazir(3)
    m = mesajlar[-1]
    for beklenen in ["673.500,50", "757.500,00", "16.813,56", "15.186,44", "690.314,06", "772.686,44"]:
        assert beklenen in m, (beklenen, m)
    df = _giderler(o)
    toplam = df.groupby("Proje Kodu")["Matrah"].sum()
    assert para(toplam["SSB-01"]) == Decimal("690314.06") and para(toplam["SSB-02"]) == Decimal("772686.44")
    assert "GENEL" not in set(df["Proje Kodu"])


# ----------------------------------------------------------------------------- K6 / H5
def test_k6_tevkifat_ve_sifirlar():
    o, mesajlar = _hazir(5)
    df = _giderler(o)
    tev = dict(zip(df["Fatura No"], df["Tevkifat"]))
    assert para(tev["F-003"]) == Decimal("43200") and para(tev["F-005"]) == Decimal("10800")
    assert para(tev["F-009"]) == Decimal("17100") and para(df["Tevkifat"].sum()) == Decimal("71100")
    digerleri = df[~df["Fatura No"].isin(["F-003", "F-005", "F-009"])]["Tevkifat"]
    assert digerleri.notna().all() and (digerleri == 0).all()
    m = mesajlar[-1]
    assert "3 satır" in m and "71.100,00" in m


def test_k16_oran_yazida_ve_mesajda_yoksa_soru_sorulur():
    from muhasebe.tools import SoruGerekli, calistir

    o = oturum("giderler_2026.xlsx")  # yazı yok
    with pytest.raises(SoruGerekli) as e:
        calistir(o.c, "tevkifat_hesapla", {"sayfa": "Giderler", "kosul": "`Gider Türü` == 'Hizmet'", "oran": "9/10"})
    assert e.value.soru.count("?") == 1
    assert "Tevkifat" not in _giderler(o).columns


# ----------------------------------------------------------------------------- K7
def test_k7_hakedis():
    o, mesajlar = _hazir(6)
    h = o.c.sayfalar["Hakediş"]
    hak = [s for s in h.columns if "hakediş" in s.lower()][0]
    proje = h.columns[0]
    degerler = {str(k): para(v) for k, v in zip(h[proje], h[hak])}
    assert degerler["SSB-01"] == Decimal("804906.19") and degerler["SSB-02"] == Decimal("900952.39")
    assert para(o.c.toplam_satiri("Hakediş")[hak]) == Decimal("1705858.58")
    for beklenen in ["804.906,19", "900.952,39", "1.705.858,58"]:
        assert beklenen in mesajlar[-1]


# ----------------------------------------------------------------------------- K9 / K10 / H3
def test_k9_excel_formul_baslik_bicim_korunur():
    o, _ = _hazir(6)
    veri = o.excel()
    from openpyxl import load_workbook
    import io

    wb = load_workbook(io.BytesIO(veri))
    ws = wb["Giderler"]
    assert ws["A1"].value == "SSB PROJELERİ 2026 YILI GİDER LİSTESİ" and ws["A1"].font.bold
    assert ws["A3"].value == "Tarih" and ws["B3"].value == "Fatura No"
    assert ws["A3"].fill.fgColor.rgb.endswith("1F4E78")
    son = 3 + len(_giderler(o))
    for r in range(4, son + 1):
        assert ws[f"H{r}"].value == f"=F{r}*G{r}" and ws[f"I{r}"].value == f"=F{r}+H{r}"
        assert ws[f"F{r}"].number_format == "#,##0.00"
    assert ws[f"B{son + 1}"].value is None, "silinen satırlardan artık kalmamalı"
    assert wb["Özet"]["B2"].value.startswith("=SUMIFS(")
    assert "İşlem Kaydı" in wb.sheetnames
    for sayfa in ["Kabul Edilmeyen", "İcmal", "Hakediş"]:
        assert sayfa in wb.sheetnames
    # dosya hatasız hesaplanır; Özet'teki SUMIFS dağıtım sonrası rakamı verir; metin tutar sayıya çevrilmiş
    d = excel_degerleri(veri)
    assert para(d["Özet"]["B2"]) == Decimal("690314.06") and para(d["Özet"]["B3"]) == Decimal("772686.44")
    assert not any(isinstance(v, str) and v.startswith("#") for s in d.values() for v in s.values())


def test_k9_islem_kaydi_ne_neden_kac_satir():
    o, _ = _hazir(3)
    kayit = o.c.islem_kaydi
    assert len(kayit) >= 3
    sil = kayit[0]
    assert sil["Etkilenen Satır"] == 1 and "F-002" in sil["Açıklama"]
    assert all(k.get("İşlem") and k.get("Sayfa") for k in kayit)


def test_k10_arac_mesajlarindaki_sayilar_excelde_var():
    from conftest import sayilari_cikar

    o, mesajlar = _hazir(6)
    d = excel_degerleri(o.excel())
    excel_sayilari = {para(v) for s in d.values() for v in s.values() if isinstance(v, (int, float))}
    for m in mesajlar:
        for sayi in sayilari_cikar(m):
            assert sayi in excel_sayilari, (str(sayi), m[:200])


# ----------------------------------------------------------------------------- K11
def test_k11_geri_al_her_adimda_tam_doner_ve_sifirla_temizler():
    o = oturum("giderler_2026.xlsx", "talimat_yazisi.docx")
    durumlar = []
    for a, p in ADIMLAR:
        durumlar.append(({k: v.copy() for k, v in o.c.sayfalar.items()}, len(o.c.islem_kaydi)))
        _uygula(o, a, dict(p))
    for onceki, kayit_sayisi in reversed(durumlar):
        assert o.geri_al()
        assert set(o.c.sayfalar) == set(onceki)
        for k, df in onceki.items():
            pd.testing.assert_frame_equal(o.c.sayfalar[k], df)
        assert len(o.c.islem_kaydi) == kayit_sayisi
    o.sifirla()
    assert not o.c.sayfalar and not o.c.belgeler and not o.turlar and not o.bekleyen and not o.c.islem_kaydi


# ----------------------------------------------------------------------------- K13
def test_k13_5000_satir():
    t = time.time()
    o = oturum("buyuk_5000.xlsx")
    assert len(_giderler(o)) == 5020
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    assert len(_giderler(o)) == 5000
    _uygula(o, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu", "Gider Türü"],
                                 "degerler": ["Matrah"]})
    veri = o.excel()
    assert len(veri) > 10000
    assert time.time() - t < 90


# ----------------------------------------------------------------------------- K15
def test_k15_ikinci_set_farkli_sutunlarla():
    b = ikinci_set_beklenen()
    o = oturum("ikinci_set.xlsx", "ikinci_set_yazisi.docx")
    sayfa = "Masraf Listesi"
    adimlar = [
        ("mukerrer_sil", {"sayfa": sayfa}),
        ("satirlari_tasi", {"sayfa": sayfa, "kosul": "`Masraf Tipi` == 'Temsil Ağırlama'",
                            "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Temsil ve ağırlama masrafı"}),
        ("oransal_dagit", {"sayfa": sayfa, "dagitilacak": "GENEL", "anahtar_kosul": "`Masraf Tipi` == 'Personel'"}),
        ("tevkifat_hesapla", {"sayfa": sayfa, "kosul": "`Masraf Tipi` in ['Hizmet', 'Danışmanlık']", "oran": "7/10"}),
        ("hakedis_hesapla", {"sayfa": sayfa, "grup_sutunu": "Proje",
                             "oranlar": [{"ad": "Genel Yönetim", "oran": "%5"}, {"ad": "Kâr", "oran": "%12"}]}),
    ]
    mesajlar = [_uygula(o, a, p) for a, p in adimlar]
    df = o.c.sayfalar[sayfa]
    assert o.c.sayfalar["Kabul Edilmeyen"]["Belge No"].tolist() == b["kabul_edilmeyen"]
    toplam = df.groupby("Proje")["Tutar (KDV Hariç)"].sum()
    for p, v in b["sonrasi"].items():
        assert para(toplam[p]) == v
        assert tr(b["oncesi"][p]) in mesajlar[2] and tr(b["pay"][p]) in mesajlar[2]
    tev = dict(zip(df["Belge No"], df["Tevkifat"]))
    for no, v in b["tevkifat"].items():
        assert para(tev[no]) == v
    h = o.c.sayfalar["Hakediş"]
    hak = [s for s in h.columns if "hakediş" in s.lower()][0]
    for p, v in b["hakedis"].items():
        assert para(h.loc[h[h.columns[0]] == p, hak].iloc[0]) == v
    wb_degerleri = excel_degerleri(o.excel())
    assert not any(isinstance(v, str) and v.startswith("#") for s in wb_degerleri.values() for v in s.values())


# ----------------------------------------------------------------------------- H2
def test_h2_ayni_sutun_hem_grup_hem_deger_olunca_pandas_hatasi_yok():
    from muhasebe.tools import AracHatasi, calistir

    o = oturum("giderler_2026.xlsx")
    for prm in [
        {"satirlar": ["Proje Kodu", "Proje Kodu"], "degerler": ["Matrah"]},
        {"satirlar": ["Proje Kodu", "Fatura No"], "degerler": ["Fatura No", "Matrah"], "islem": "say"},
        {"satirlar": ["Proje Kodu"], "degerler": ["Matrah"], "sutun_adlari": {"Tedarikçi": "Proje Kodu"}},
    ]:
        try:
            calistir(o.c, "rapor_olustur", {"kaynak_sayfalar": ["Giderler"], "hedef_sayfa": "R", **prm})
        except AracHatasi as e:
            assert "Grouper" not in str(e) and "already exists" not in str(e) and "1-dimensional" not in str(e), e


# ----------------------------------------------------------------------------- B: ek araçlar
def test_b_metin_tutar_taninir():
    o = oturum("giderler_2026.xlsx")
    df = _giderler(o)
    assert pd.api.types.is_numeric_dtype(df["Matrah"])
    assert para(df.loc[df["Fatura No"] == "F-004", "Matrah"].iloc[0]) == Decimal("45500.50")
    assert para(df.loc[df["Fatura No"] == "F-004", "KDV"].iloc[0]) == Decimal("9100.10")


def test_b_tablo_karsilastir_ve_donem():
    o = oturum("giderler_2026.xlsx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    from muhasebe.tools import calistir

    m = calistir(o.c, "donem_karsilastir", {"sayfa": "Giderler", "deger": "Matrah", "grup": "Proje Kodu"})
    assert "Dönem" in m or "dönem" in m
    df = o.c.sayfalar["Giderler"].copy()
    df2 = df.copy()
    df2.loc[df2["Fatura No"] == "F-001", "Matrah"] = 121000
    o.c.sayfalar["Banka"] = df2[df2["Fatura No"] != "F-010"].reset_index(drop=True)
    m = calistir(o.c, "tablo_karsilastir", {"sayfa1": "Giderler", "sayfa2": "Banka", "anahtar": ["Fatura No"],
                                            "deger": "Matrah"})
    k = o.c.sayfalar[o.c.aktif]
    durum = dict(zip(k["Fatura No"], k["Durum"]))
    assert "farklı" in durum["F-001"].lower() and "sadece" in durum["F-010"].lower()


# ----------------------------------------------------------------------------- Regresyonlar (model testlerinden)
def test_regresyon_tirnakli_parametreler_temizlenir():
    """Model 'Giderler', 'GENEL' gibi değerleri fazladan tırnakla gönderdi; sayfa bulunamadı (Tur 3)."""
    o, _ = _hazir(2)
    m = _uygula(o, "oransal_dagit", {"sayfa": "'Giderler'", "dagitilacak": "'GENEL'", "grup_sutunu": "'Proje Kodu'",
                                     "hedefler": ["'SSB-01'", "SSB-02"],
                                     "anahtar_kosul": "`Gider Türü` == 'Personel'"})
    assert "690.314,06" in m


def test_regresyon_hakedis_kdv_dahil_toplam_sutunu_secilse_de_kdv_haric():
    """Model 'Toplam gider' ifadesi yüzünden KDV dahil 'Toplam' sütununu seçti; hakediş yanlış çıktı (Tur 3)."""
    o, _ = _hazir(3)
    m = _uygula(o, "hakedis_hesapla", {"sayfa": "Giderler", "grup_sutunu": "Proje Kodu", "tutar_sutunu": "Toplam",
                                       "oranlar": [{"ad": "Genel Yönetim", "oran": "%6"}, {"ad": "Kâr", "oran": "%10"}]})
    assert "804.906,19" in m and "KDV hariç" in m


def test_regresyon_basarisiz_is_basarili_gosterilmez():
    from muhasebe.agent import Tur, _basarisiz_is_aciklamasi

    tur = Tur("dağıt", yanit="GENEL giderleri dağıtıldı. Toplam değişmedi.", olaylar=[
        {"arac": "oransal_dagit", "parametreler": {}, "sonuc": "HATA: 'X' adında sayfa yok.", "basarili": False}])
    aciklama = _basarisiz_is_aciklamasi(tur)
    assert aciklama and "yapamadım" in aciklama and "sayfa yok" in aciklama


def test_regresyon_icmalde_istenmeyen_suzme_reddedilir():
    """Model 'KDV'siz özet tablo' isteğinde kendiliğinden gider türü süzmesi ekledi; toplam yanlış çıktı (Tur 3)."""
    from muhasebe.tools import AracHatasi, calistir

    o, _ = _hazir(3)
    o.c.son_istek = "KDV'siz tutarlarla proje-gider türü özet tablosu yap"
    with pytest.raises(AracHatasi, match="süzme istemedi"):
        calistir(o.c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu", "Gider Türü"],
                                        "kosul": "`Gider Türü` in ['Personel', 'Hizmet']"})
    o.c.son_istek = "Sadece hizmet giderlerinin icmalini hazırla"
    assert "Genel toplam" in calistir(o.c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"],
                                                             "kosul": "`Gider Türü` == 'Hizmet'"})


def test_regresyon_plan_ilerlemesi_arac_kopyalarindan_etkilenmez():
    """Plan nesnesi araç denemelerinde kopyalanınca adımlar yanlış işaretleniyordu: '6 maddeden 3' (Tur 4)."""
    from muhasebe.planlayici import plan_olustur, yazi_analizi
    from muhasebe.tools import calistir

    o = oturum("giderler_2026.xlsx", "talimat_yazisi.docx")
    o.c.plan = plan_olustur(yazi_analizi(o.c.belgeler["talimat_yazisi.docx"].metin), "Giderler", None, [])
    plan = o.c.plan
    plan.onaylandi = True
    plan.durdur = True  # onaydan sonra sonraki adımlar (model) çalışmasın; bu test yalnızca işaretlemeyi sınar
    plan.adimlar[0].durum = "yapiliyor"
    calistir(o.c, "mukerrer_sil", {"sayfa": "Giderler"})
    assert o.c.plan is plan
    o.onayla()
    assert plan.adimlar[0].durum == "tamam" and "F-002" in plan.adimlar[0].sonuc


def test_regresyon_ic_talimat_metni_cevaptan_atilir():
    from muhasebe.agent import _temizle

    assert _temizle("PLAN ADIMI 4/6 (yazıdaki madde 4): İcmal hazırlandı.") == "İcmal hazırlandı."


def test_regresyon_es_anlamli_sutun_adi():
    """Model ikinci veri setinde örnekteki 'Gider Türü' adını kullandı; sütun 'Masraf Tipi' (Tur 5)."""
    o = oturum("ikinci_set.xlsx", "ikinci_set_yazisi.docx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Masraf Listesi"})
    m = _uygula(o, "satirlari_tasi", {"sayfa": "Masraf Listesi", "kosul": "`Gider Türü` == 'Temsil Ağırlama'",
                                      "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Kabul edilmeyen gider"})
    assert "BN-1006" in m
    m = _uygula(o, "oransal_dagit", {"sayfa": "Masraf Listesi", "dagitilacak": "GENEL",
                                     "anahtar_kosul": "`Gider Türü` == 'Personel'", "grup_sutunu": "Proje Kodu"})
    assert "ASL-10" in m and "dağıtım sonrası" in m


def test_regresyon_dagitim_istegi_baska_aracla_yapilamaz():
    """Model 'bölüştür' isteğinde GENEL'i değer değiştirerek tek projeye aktardı (K14 dagit-2, Tur 5)."""
    from muhasebe.agent import yonlendirme_hatasi

    m = "GENEL'deki tutarı iki projeye bölüştür, anahtar personel giderleri olsun"
    assert yonlendirme_hatasi(m, "bul_degistir") and yonlendirme_hatasi(m, "hesaplanan_sutun")
    assert yonlendirme_hatasi(m, "oransal_dagit") is None and yonlendirme_hatasi(m, "sayfa_onizle") is None
    assert yonlendirme_hatasi("Sütun adını değiştir", "sutunlari_duzenle") is None


def test_regresyon_ayni_hedef_iki_kez_yazilirsa_pay_ikilenmez():
    """K14 dagit-2: SSB-01 705.500,50 çıktı (=690.314,06 + SSB-02'nin payı); hedef listesi tekrarlıydı (Tur 5)."""
    from muhasebe.tools import AracHatasi

    o, _ = _hazir(2)
    with pytest.raises(AracHatasi, match="birden fazla kez"):
        _uygula(o, "oransal_dagit", {"sayfa": "Giderler", "dagitilacak": "GENEL", "hedefler": ["SSB-01", "SSB-01"],
                                     "anahtar_kosul": "`Gider Türü` == 'Personel'"})
    t = o.c.sayfalar["Giderler"].groupby("Proje Kodu")["Matrah"].sum()
    assert para(t["SSB-01"]) == Decimal("673500.50"), "hatalı çağrı hiçbir şeyi değiştirmemeli"


def test_regresyon_dagitim_kdv_dahil_sutun_secilse_de_tum_tutarlar_bolunur():
    """K14 dagit-2: model tutar_sutunu='Toplam' verdi; yalnız Toplam bölündü, Matrah 32.000 kaldı (Tur 6)."""
    o, _ = _hazir(2)
    m = _uygula(o, "oransal_dagit", {"sayfa": "Giderler", "dagitilacak": "GENEL", "tutar_sutunu": "Toplam",
                                     "anahtar_kosul": "`Gider Türü` == 'Personel'"})
    df = o.c.sayfalar["Giderler"]
    t = df.groupby("Proje Kodu")[["Matrah", "KDV", "Toplam"]].sum()
    assert para(t.loc["SSB-01", "Matrah"]) == Decimal("690314.06") and "690.314,06" in m
    bolunen = df[df["Fatura No"] == "F-008"]
    assert para(bolunen["Matrah"].sum()) == Decimal("32000") and para(bolunen["Toplam"].sum()) == Decimal("38400")
    assert all(para(r["Toplam"]) == para(r["Matrah"] + r["KDV"]) for _, r in bolunen.iterrows())


# ----------------------------------------------------------------------------- Plan uygulandıktan sonra soru
def _plani_uygulanmis_oturum():
    """Yazı özetlenip plan onaylanmış ve 6 madde araçlarla uygulanmış oturum (modelsiz)."""
    o = oturum("giderler_2026.xlsx", "talimat_yazisi.pdf")
    o.mesaj("Yazıda istenenlerin hepsini yap")
    plan = o.c.plan
    o.c.plan = None  # araçlar modelsiz uygulanırken plan yürütücüsü devreye girmesin
    for adim, (a, p) in zip(plan.adimlar, ADIMLAR):
        o.c.madde = f"Madde {adim.no}"
        sonuc = _uygula(o, a, dict(p))
        adim.durum, adim.sonuc = "tamam", sonuc.splitlines()[0][:200]
    plan.onaylandi = True
    o.c.plan = plan
    return o, plan


def test_regresyon_uygulanmis_plan_sonrasi_ne_isteniyordu_sorusu_plani_bastan_kurmaz():
    """Kullanıcı: 'şimdi bu da bizden ne isteniyordu ve sen ne yaptın' → asistan 6 maddeyi yeniden uygulamayı
    önerdi (yapılanları unuttu)."""
    o, plan = _plani_uygulanmis_oturum()
    once = o.c.anlik()
    tur = o.mesaj("şimdi bu da bizden ne isteniyordu ve sen ne yaptın")
    assert o.c.plan is plan and plan.bitti, "uygulanmış plan sıfırlanmamalı"
    assert not o.bekleyen and not tur.onay_bekliyor, "tekrar uygulama onayı istenmemeli"
    assert "6 tanesi uygulandı" in tur.yanit and "hepsi uygulandı" in tur.yanit
    assert "ister misiniz" not in tur.yanit
    assert "F-002" in tur.yanit and "Yapılan işlemler" in tur.yanit
    assert not o.c.degisenler(once)


def test_regresyon_uygulanmis_plani_tekrar_yap_denince_ikinci_kez_uygulamaz():
    o, plan = _plani_uygulanmis_oturum()
    once = o.c.anlik()
    tur = o.mesaj("Yazıda istenenlerin hepsini yap")
    assert "tekrar uygulamadım" in tur.yanit and not o.bekleyen and not o.c.degisenler(once)


def test_regresyon_ne_yaptin_sorusu_islem_kaydindan_cevaplanir():
    o = oturum("giderler_2026.xlsx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    tur = o.mesaj("ne yaptın?")
    assert "Mükerrer" in tur.yanit and "F-002" in tur.yanit and not tur.olaylar


def test_regresyon_geri_al_is_listesini_de_geri_ceker():
    """Kullanıcı: tevkifat ve hakediş geri alındığı halde iş listesi '5/6 tamamlandı' gösteriyordu."""
    o, plan = _plani_uygulanmis_oturum()
    assert sum(a.durum == "tamam" for a in plan.adimlar) == 6
    o.geri_al()  # hakediş
    o.geri_al()  # tevkifat
    durum = {a.no: a.durum for a in plan.adimlar}
    assert durum[6] == "bekliyor" and durum[5] == "bekliyor" and durum[4] == "tamam"
    rapor = o.mesaj("Yazıda ne isteniyordu, sen ne yaptın?").yanit
    assert "4 tanesi uygulandı" in rapor and "Tamamlanmayan maddeler" in rapor


def test_regresyon_dagitim_anahtari_yanlissa_istekten_bulunur():
    """İkinci set madde 3: model anahtarı önceki maddeden kopyaladı (`Masraf Tipi` == 'Temsil ve Ağırlama')."""
    o = oturum("ikinci_set.xlsx", "ikinci_set_yazisi.docx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Masraf Listesi"})
    _uygula(o, "satirlari_tasi", {"sayfa": "Masraf Listesi", "kosul": "`Masraf Tipi` == 'Temsil Ağırlama'",
                                  "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Kabul edilmeyen gider"})
    o.c.son_istek = ("GENEL koduyla izlenen masraflar ASL-10 ve ASL-20 projelerine personel masrafları oranında "
                     "paylaştırılacaktır.")
    m = _uygula(o, "oransal_dagit", {"sayfa": "Masraf Listesi", "dagitilacak": "'GENEL'", "grup_sutunu": "Proje",
                                     "hedefler": ["ASL-10", "ASL-20"], "tutar_sutunu": "Genel Toplam",
                                     "anahtar_kosul": "`Masraf Tipi` == 'Temsil ve Ağırlama'"})
    from conftest import ikinci_set_beklenen
    b = ikinci_set_beklenen()
    t = o.c.sayfalar["Masraf Listesi"].groupby("Proje")["Tutar (KDV Hariç)"].sum()
    assert "Personel" in m and all(para(t[p]) == v for p, v in b["sonrasi"].items())


def test_regresyon_adsiz_oranlar_istekten_adlandirilir():
    """Model hakediş oranlarını adsız verdi; sütunlar 'Ek (%5)', 'Ek (%12)' oldu."""
    o, _ = _hazir(3)
    o.c.son_istek = "Toplam gider tutarına %6 genel yönetim gideri, bulunan tutara da %10 kâr eklenecek."
    _uygula(o, "hakedis_hesapla", {"sayfa": "Giderler", "grup_sutunu": "Proje Kodu", "oranlar": ["%6", "%10"]})
    sutunlar = list(o.c.sayfalar["Hakediş"].columns)
    assert "Genel Yönetim Gideri (%6)" in sutunlar and "Kâr (%10)" in sutunlar, sutunlar
