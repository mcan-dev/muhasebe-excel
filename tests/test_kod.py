"""Korumalı kod çalıştırma testleri."""
import pandas as pd
import pytest

from muhasebe import kod
from muhasebe.yardimci import AracHatasi

SAYFALAR = {"A": pd.DataFrame({"x": [1, 2, 3]})}


def test_basit_kod_calisir_ve_sayfa_ekler():
    yeni, cikti = kod.calistir(SAYFALAR, "df = sayfalar['A']\nsayfalar['B'] = df[df.x > 1]\nprint(len(df))")
    assert list(yeni["B"]["x"]) == [2, 3]
    assert cikti == "3"
    assert list(SAYFALAR) == ["A"]  # orijinal sözlük değişmez


@pytest.mark.parametrize("zararli", [
    "import os",
    "from os import system",
    "open('x.txt', 'w')",
    "sayfalar['A'].to_csv('x.csv')",
    "sayfalar['A'].to_excel('x.xlsx')",
    "pd.read_csv('C:/x.csv')",
    "pd.read_pickle('x')",
    "np.load('x.npy')",
    "sayfalar['A'].__class__",
    "getattr(pd, 'read_csv')",
    "eval('1+1')",
    "pd.eval('1+1')",
    "sayfalar['A'].query('x > 1')",
    "'{0.__class__}'.format(1)",
    "np.lib.npyio",
    "sayfalar['A'].values.tofile('x')",
    "x = '__import__'",
])
def test_zararli_kod_engellenir(zararli):
    with pytest.raises(AracHatasi):
        kod.calistir(SAYFALAR, zararli)


def test_calisma_hatasi_anlasilir():
    with pytest.raises(AracHatasi, match="KeyError"):
        kod.calistir(SAYFALAR, "sayfalar['Yok']")
