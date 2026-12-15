"""Formül dili testleri."""
import pandas as pd
import pytest

from muhasebe.ifade import hesapla, maske
from muhasebe.yardimci import AracHatasi, sayiya_cevir

DF = pd.DataFrame({
    "Tutar": [100.0, 25000.0, 9999.99, None],
    "İl": ["Konya", "ANKARA", "konya ", "İzmir"],
    "Tarih": pd.to_datetime(["2026-10-01", "2026-10-15", "2026-11-03", "2026-11-30"]),
    "Metin Tutar": ["1.234,56", "1,234.56", "1234.56", "(500)"],
    "Kod": [153.0, 770.0, 255.0, 153.0],
})


def test_aritmetik_ve_metin_sayi():
    assert list(hesapla(DF, "`Tutar` * 0.2").fillna(-1)) == [20.0, 5000.0, pytest.approx(1999.998), -1]
    assert list(hesapla(DF, "`Metin Tutar` + 0")) == [1234.56, 1234.56, 1234.56, -500.0]


def test_eger_ve_turkce_operatorler():
    sonuc = hesapla(DF, "EĞER(`Tutar` >= 10000; 'Büyük'; 'Küçük')")
    assert list(sonuc) == ["Küçük", "Büyük", "Küçük", "Küçük"]
    assert list(maske(DF, "`İl` = 'konya' ve `Tutar` > 50")) == [True, False, True, False]


def test_metin_esitligi_harf_ve_bosluk_duyarsiz():
    assert list(maske(DF, "`İl` == 'Ankara'")) == [False, True, False, False]
    assert list(maske(DF, "`İl` in ['izmir', 'KONYA']")) == [True, False, True, True]


def test_tarih_karsilastirma_ve_fonksiyonlar():
    assert list(maske(DF, "`Tarih` >= '01.11.2026'")) == [False, False, True, True]
    assert list(hesapla(DF, "AYADI(`Tarih`)")) == ["Ekim", "Ekim", "Kasım", "Kasım"]
    assert list(hesapla(DF, "CEYREK(`Tarih`)")) == [4, 4, 4, 4]


def test_toplam_payi_ve_birlestir():
    pay = hesapla(DF, "YUVARLA(`Tutar` / TOPLA(`Tutar`) * 100, 2)")
    assert pay.iloc[1] == pytest.approx(71.24, abs=0.01)
    assert hesapla(DF, "BIRLESTIR(`Kod`, ' - ', `İl`)").iloc[0] == "153 - Konya"


def test_tirnaksiz_sutun_adi_ve_icerir():
    assert list(maske(DF, "Tutar > 1000")) == [False, True, True, False]
    assert list(maske(DF, "ICERIR(`İl`, 'kon')")) == [True, False, True, False]
    assert list(maske(DF, "BOS(`Tutar`)")) == [False, False, False, True]


@pytest.mark.parametrize("formul", [
    "__import__('os')", "`Tutar`.__class__", "open('x')", "(lambda: 1)()", "[x for x in `Tutar`]",
])
def test_guvensiz_formuller_reddedilir(formul):
    with pytest.raises(AracHatasi):
        hesapla(DF, formul)


def test_anlasilir_hatalar():
    with pytest.raises(AracHatasi, match="Bunu mu demek"):
        hesapla(DF, "`Tutr` * 2")
    with pytest.raises(AracHatasi, match="fonksiyonu yok"):
        hesapla(DF, "OLMAYAN(`Tutar`)")


def test_sayiya_cevir_bicimleri():
    s = pd.Series(["1.234,56", "1,234.56", "12,5", "1.000", "₺ 2.500,00", "abc", None, "(10,00)"])
    assert list(sayiya_cevir(s).fillna(-1)) == [1234.56, 1234.56, 12.5, 1000.0, 2500.0, -1, -1, -10.0]
