import pandas as pd
import pytest

from muhasebe import excel_io, recipes
from muhasebe.tools import ARACLAR, AracHatasi, Oturum, calistir


@pytest.fixture
def oturum():
    return Oturum(df=pd.DataFrame({
        "Cari": ["A", "B", "A", None],
        "Tutar": [100.0, 200.0, 50.0, None],
        "Not": ["x", "y", "z", None],
    }))


def test_sutun_sil_ve_adim_kaydi(oturum):
    calistir(oturum, "sutun_sil", {"sutunlar": ["Not"]})
    assert list(oturum.df.columns) == ["Cari", "Tutar"]
    assert oturum.adimlar == [{"arac": "sutun_sil", "parametreler": {"sutunlar": ["Not"]}}]


def test_bilgi_araci_adim_kaydetmez(oturum):
    calistir(oturum, "tablo_bilgisi")
    assert oturum.adimlar == []


def test_olmayan_sutun_anlasilir_hata(oturum):
    with pytest.raises(AracHatasi, match="Bulunamayan"):
        calistir(oturum, "sutun_sil", {"sutunlar": ["Yok"]})


def test_hesaplanan_sutun(oturum):
    calistir(oturum, "hesaplanan_sutun_ekle", {"yeni_sutun": "KDV", "formul": "`Tutar` * 0.20"})
    assert oturum.df["KDV"].iloc[1] == pytest.approx(40.0)


@pytest.mark.parametrize("formul", ["__import__('os')", "`Tutar`.sum()", "abs(`Tutar`)", "@x"])
def test_guvensiz_formul_reddedilir(oturum, formul):
    with pytest.raises(AracHatasi):
        calistir(oturum, "hesaplanan_sutun_ekle", {"yeni_sutun": "X", "formul": formul})


def test_turkce_sayi_cevirme():
    o = Oturum(df=pd.DataFrame({"Tutar": ["1.234,50", "₺10,00"]}))
    calistir(o, "toplam_satiri_ekle", {"sutunlar": ["Tutar"]})
    assert o.cikti()["Tutar"].iloc[-1] == pytest.approx(1244.5)


def test_filtre_ve_grupla(oturum):
    calistir(oturum, "bos_satirlari_temizle")
    calistir(oturum, "filtrele", {"sutun": "Tutar", "operator": ">", "deger": 60})
    assert len(oturum.df) == 2
    calistir(oturum, "grupla_topla", {"grup_sutunlari": ["Cari"], "toplanacak_sutunlar": ["Tutar"]})
    assert dict(zip(oturum.df["Cari"], oturum.df["Tutar"])) == {"A": 100.0, "B": 200.0}


def test_tum_semalar_gecerli():
    for a in ARACLAR.values():
        s = a.sema()
        assert s["function"]["name"] == a.ad
        assert set(a.zorunlu) <= set(s["function"]["parameters"]["properties"])


def test_tarif_kaydet_yukle_uygula(tmp_path, oturum):
    calistir(oturum, "sutun_sil", {"sutunlar": ["Not"]})
    recipes.kaydet("Deneme Tarifi", oturum.adimlar, klasor=tmp_path)
    [tarif] = recipes.listele(tmp_path)
    sonuc = recipes.uygula(tarif, pd.DataFrame({"Cari": ["A"], "Tutar": [1], "Not": ["n"]}))
    assert list(sonuc.df.columns) == ["Cari", "Tutar"]


def test_ornek_tarif_ve_excel_yazma(tmp_path):
    df = pd.DataFrame({
        "Cari Ünvan": ["A", "A", "B", None], "Tutar": [100, 100, 50, None], "KDV Oranı": [0.2, 0.2, 0.1, None],
    })
    tarif = next(t for t in recipes.listele() if t["ad"].startswith("Örnek"))
    o = recipes.uygula(tarif, df)
    assert o.cikti()["Genel Toplam"].iloc[-1] == pytest.approx(175.0)  # 120 (tekrar silindi) + 55
    veri = excel_io.yaz(o.cikti(), o.bicimler, tmp_path / "s.xlsx")
    assert veri[:2] == b"PK"


def test_grupla_bos_anahtarli_satirlari_atlar(oturum):
    mesaj = calistir(oturum, "grupla_topla", {"grup_sutunlari": ["Cari"], "toplanacak_sutunlar": ["Tutar"]})
    assert oturum.df["Cari"].isna().sum() == 0
    assert "1 satır dahil edilmedi" in mesaj
