"""Toplam satırı, sonraki işlemlerden sonra da doğru ve en altta kalmalı."""
import pandas as pd
import pytest

from muhasebe import excel_io
from muhasebe.tools import Oturum, calistir


@pytest.fixture
def oturum():
    o = Oturum(df=pd.DataFrame({"Cari": ["A", "B", "C", "D"], "Tutar": [100.0, 400.0, 250.0, 50.0]}))
    calistir(o, "toplam_satiri_ekle", {"sutunlar": ["Tutar"]})
    return o


def _son_satir(o):
    return o.cikti().iloc[-1]


def test_toplam_veride_saklanmaz(oturum):
    assert len(oturum.df) == 4
    assert len(oturum.cikti()) == 5
    assert _son_satir(oturum)["Cari"] == "TOPLAM"
    assert _son_satir(oturum)["Tutar"] == pytest.approx(800.0)


def test_azalan_siralamada_toplam_en_altta_kalir(oturum):
    calistir(oturum, "sirala", {"sutunlar": ["Tutar"], "artan": False})
    cikti = oturum.cikti()
    assert list(cikti["Cari"]) == ["B", "C", "A", "D", "TOPLAM"]


def test_filtreden_sonra_toplam_guncellenir(oturum):
    calistir(oturum, "filtrele", {"sutun": "Tutar", "operator": ">", "deger": 100})
    assert len(oturum.df) == 2
    assert _son_satir(oturum)["Tutar"] == pytest.approx(650.0)  # eski toplam 800 olmamalı


def test_toplam_sutunu_silinirse_toplam_satiri_kalkar(oturum):
    calistir(oturum, "sutun_sil", {"sutunlar": ["Tutar"]})
    assert len(oturum.cikti()) == len(oturum.df)


def test_toplam_satiri_kaldirilabilir(oturum):
    calistir(oturum, "toplam_satirini_kaldir")
    assert len(oturum.cikti()) == 4


def test_gruplamada_toplam_dogru():
    o = Oturum(df=pd.DataFrame({"Cari": ["A", "A", "B"], "Tutar": [10.0, 20.0, 5.0]}))
    calistir(o, "toplam_satiri_ekle", {"sutunlar": ["Tutar"]})
    calistir(o, "grupla_topla", {"grup_sutunlari": ["Cari"], "toplanacak_sutunlar": ["Tutar"]})
    assert list(o.cikti()["Cari"]) == ["A", "B", "TOPLAM"]
    assert _son_satir(o)["Tutar"] == pytest.approx(35.0)


def test_excele_toplam_satiri_yazilir(oturum, tmp_path):
    calistir(oturum, "sirala", {"sutunlar": ["Tutar"], "artan": False})
    excel_io.yaz(oturum.cikti(), oturum.bicimler, tmp_path / "t.xlsx")
    okunan = pd.read_excel(tmp_path / "t.xlsx")
    assert okunan.iloc[-1]["Cari"] == "TOPLAM"
    assert okunan.iloc[-1]["Tutar"] == pytest.approx(800.0)


def test_tarif_ile_toplam_sonra_siralama():
    from muhasebe import recipes
    tarif = {"adimlar": [
        {"arac": "toplam_satiri_ekle", "parametreler": {"sutunlar": ["Tutar"]}},
        {"arac": "sirala", "parametreler": {"sutunlar": ["Tutar"], "artan": False}},
    ]}
    o = recipes.uygula(tarif, pd.DataFrame({"Cari": ["A", "B"], "Tutar": [1.0, 2.0]}))
    assert list(o.cikti()["Cari"]) == ["B", "A", "TOPLAM"]
