import pandas as pd
import pytest

from muhasebe.agent import TarifDuzenleyici
from muhasebe.tools import AracHatasi

DF = pd.DataFrame({"Cari": ["B", "A"], "Tutar": [10, 20], "Not": ["x", "y"]})
TARIF = {"ad": "t", "adimlar": [
    {"arac": "sutun_sil", "parametreler": {"sutunlar": ["Not"]}},
    {"arac": "sirala", "parametreler": {"sutunlar": ["Tutar"], "artan": False}},
]}


def test_degistir_sadece_o_adimi_degistirir():
    d = TarifDuzenleyici(TARIF, DF)
    d.calistir("adim_degistir", {"sira": 2, "parametreler": {"sutunlar": ["Cari"], "artan": True}})
    assert d.adimlar[0] == TARIF["adimlar"][0]
    assert list(d.sonuc.df["Cari"]) == ["A", "B"]
    assert TARIF["adimlar"][1]["parametreler"]["sutunlar"] == ["Tutar"]  # orijinal değişmez


def test_hatali_degisiklik_geri_alinir():
    d = TarifDuzenleyici(TARIF, DF)
    with pytest.raises(AracHatasi, match="uygulanmadı"):
        d.calistir("adim_ekle", {"sira": 3, "arac": "sutun_sil", "parametreler": {"sutunlar": ["Yok"]}})
    assert len(d.adimlar) == 2


def test_ekle_sil_tasi():
    d = TarifDuzenleyici(TARIF, DF)
    d.calistir("adim_ekle", {"sira": 3, "arac": "toplam_satiri_ekle", "parametreler": {"sutunlar": ["Tutar"]}})
    assert d.sonuc.cikti()["Tutar"].iloc[-1] == 30
    d.calistir("adim_tasi", {"sira": 1, "yeni_sira": 3})
    assert d.adimlar[-1]["arac"] == "sutun_sil"
    d.calistir("adim_sil", {"sira": 3})
    assert "Not" in d.sonuc.df.columns


def test_tablo_araci_tarif_modunda_reddedilir():
    with pytest.raises(AracHatasi):
        TarifDuzenleyici(TARIF, DF).calistir("sutun_sil", {"sutunlar": ["Cari"]})
