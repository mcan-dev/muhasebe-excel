"""Birden fazla dosyayla çalışan araçların testleri."""
import pandas as pd
import pytest

from muhasebe import excel_io, recipes
from muhasebe.tools import AracHatasi, Oturum, calistir


def _oturum(ana: pd.DataFrame, *ekler: pd.DataFrame) -> Oturum:
    adlar = {f"dosya{i}": t for i, t in enumerate(ekler, start=2)}
    return Oturum(df=ana, ekler=adlar, ek_adlari={k: f"{k}.xlsx" for k in adlar})


# --------------------------------------------------------------------------- #
# Cari mutabakat: anahtar (fatura no) ile
# --------------------------------------------------------------------------- #
BIZ = pd.DataFrame({
    "Fatura No": ["A001", "A002", "A003", "A004", "A005"],
    "Tutar": [100.0, 250.0, 300.0, 80.0, 40.0],
    "Tarih": pd.to_datetime(["2026-10-01", "2026-10-05", "2026-10-07", "2026-10-09", "2026-10-11"]),
})
KARSI = pd.DataFrame({
    "Belge No": ["a001 ", "A002", "A003", "A006"],     # boşluk ve küçük harf farkı olmalı
    "Borç": ["100,00", "250,00", "310,00", "75,00"],  # Türkçe yazılmış tutarlar
    "Belge Tarihi": ["01.10.2026", "20.10.2026", "07.10.2026", "12.10.2026"],
})


def _durumlar(o: Oturum) -> dict:
    return o.df["Durum"].value_counts().to_dict()


def test_cari_mutabakat_anahtarla():
    o = _oturum(BIZ.copy(), KARSI.copy())
    mesaj = calistir(o, "mutabakat", {
        "tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
        "anahtar_eslesme": {"Fatura No": "Belge No"},
    })
    assert _durumlar(o) == {"Eşleşti": 2, "Tutar farkı": 1, "Sadece bizde": 2, "Sadece karşı tarafta": 1}
    fark_satiri = o.df[o.df["Durum"] == "Tutar farkı"].iloc[0]
    assert fark_satiri["Fatura No"] == "A003"
    assert fark_satiri["Fark"] == pytest.approx(-10.0)
    assert "Tutar farklarının toplamı: -10.00" in mesaj
    karsi = o.df[o.df["Durum"] == "Sadece karşı tarafta"].iloc[0]
    assert karsi["Karşı: Belge No"] == "A006"
    assert list(o.df.columns)[0] == "Durum"


def test_tarih_farki_tespit_edilir():
    o = _oturum(BIZ.copy(), KARSI.copy())
    calistir(o, "mutabakat", {
        "tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
        "anahtar_eslesme": {"Fatura No": "Belge No"},
        "tarih_sutunu": "Tarih", "karsi_tarih_sutunu": "Belge Tarihi", "tarih_toleransi_gun": 3,
    })
    satir = o.df[o.df["Fatura No"] == "A002"].iloc[0]
    assert satir["Durum"] == "Tarih farkı"  # 05.10 ile 20.10 arası 15 gün


def test_ayni_fatura_no_iki_kez_gecerse_sirayla_eslesir():
    biz = pd.DataFrame({"No": ["X", "X"], "Tutar": [10.0, 20.0]})
    karsi = pd.DataFrame({"No": ["X"], "Tutar": [10.0]})
    o = _oturum(biz, karsi)
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Tutar",
                              "anahtar_eslesme": {"No": "No"}})
    assert _durumlar(o) == {"Eşleşti": 1, "Sadece bizde": 1}


def test_sayisal_ve_bas_sifirli_anahtarlar_eslesir():
    biz = pd.DataFrame({"No": [1001.0, 1002.0], "Tutar": [5.0, 6.0]})
    karsi = pd.DataFrame({"No": ["0001001", "1002"], "Tutar": [5.0, 6.0]})
    o = _oturum(biz, karsi)
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Tutar",
                              "anahtar_eslesme": {"No": "No"}})
    assert _durumlar(o) == {"Eşleşti": 2}


# --------------------------------------------------------------------------- #
# Banka mutabakatı: ortak anahtar yok, tutar + tarih toleransı, ters işaret
# --------------------------------------------------------------------------- #
def test_banka_mutabakati_tutar_ve_tarihle():
    defter = pd.DataFrame({
        "Tarih": pd.to_datetime(["2026-10-01", "2026-10-03", "2026-10-03", "2026-10-10"]),
        "Açıklama": ["Kira", "Elektrik", "Su", "Maaş"],
        "Tutar": [5000.0, 820.5, 820.5, 30000.0],
    })
    banka = pd.DataFrame({
        "İşlem Tarihi": pd.to_datetime(["2026-10-02", "2026-10-05", "2026-10-30", "2026-10-04"]),
        "Açıklama": ["KIRA ODEMESI", "FATURA", "MAAS", "FATURA"],
        "Tutar": [-5000.0, -820.5, -30000.0, -820.5],
    })
    o = _oturum(defter, banka)
    calistir(o, "mutabakat", {
        "tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Tutar",
        "tarih_sutunu": "Tarih", "karsi_tarih_sutunu": "İşlem Tarihi",
        "tarih_toleransi_gun": 3, "karsi_isaret_ters": True,
    })
    # Kira + iki fatura eşleşir; maaş 20 gün farklı olduğu için eşleşmez.
    assert _durumlar(o) == {"Eşleşti": 3, "Sadece bizde": 1, "Sadece karşı tarafta": 1}
    assert o.df.loc[o.df["Durum"] == "Sadece bizde", "Açıklama"].tolist() == ["Maaş"]


def test_ters_verilen_anahtar_eslesmesi_duzeltilir():
    o = _oturum(BIZ.copy(), KARSI.copy())
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
                              "anahtar_eslesme": {"Belge No": "Fatura No"}})
    assert _durumlar(o)["Eşleşti"] == 2


def test_yanlis_isaret_ayari_durdurulur_ve_tablo_degismez():
    biz = pd.DataFrame({"No": ["1", "2", "3"], "Tutar": [10.0, 20.0, 30.0]})
    karsi = pd.DataFrame({"No": ["1", "2", "3"], "Tutar": [10.0, 20.0, 30.0]})
    o = _oturum(biz, karsi)
    with pytest.raises(AracHatasi, match="karsi_isaret_ters=false yapıp"):
        calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Tutar",
                                  "anahtar_eslesme": {"No": "No"}, "karsi_isaret_ters": True})
    assert "Durum" not in o.df.columns and o.adimlar == []


def test_mutabakat_hatali_sutun_anlasilir_hata():
    o = _oturum(BIZ.copy(), KARSI.copy())
    with pytest.raises(AracHatasi, match="dosya2 içinde bulunamayan"):
        calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Yok"})
    with pytest.raises(AracHatasi, match="adında bir dosya yok"):
        calistir(o, "mutabakat", {"tablo": "dosya9", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç"})


def test_mutabakat_excel_sayfalari(tmp_path):
    o = _oturum(BIZ.copy(), KARSI.copy())
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
                              "anahtar_eslesme": {"Fatura No": "Belge No"}})
    excel_io.yaz_sayfalar(o.sayfalar(), o.bicimler, tmp_path / "m.xlsx")
    sayfalar = pd.ExcelFile(tmp_path / "m.xlsx").sheet_names
    assert sayfalar[:2] == ["Sonuç", "Özet"]
    assert {"Eşleşti", "Tutar farkı", "Sadece bizde", "Sadece karşı tarafta"} <= set(sayfalar)
    ozet = pd.read_excel(tmp_path / "m.xlsx", sheet_name="Özet").set_index("Durum")
    assert ozet.loc["Eşleşti", "Kayıt sayısı"] == 2
    assert ozet.loc["Tutar farkı", "Fark"] == pytest.approx(-10.0)


def test_mutabakat_sonrasi_filtre_ozeti_gunceller():
    o = _oturum(BIZ.copy(), KARSI.copy())
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
                              "anahtar_eslesme": {"Fatura No": "Belge No"}})
    calistir(o, "filtrele", {"sutun": "Durum", "operator": "!=", "deger": "Eşleşti"})
    assert "Eşleşti" not in o.sayfalar()
    assert o.mutabakat_ozeti().set_index("Durum").loc["Eşleşti", "Kayıt sayısı"] == 0


# --------------------------------------------------------------------------- #
# Birleştirme ve bilgi getirme
# --------------------------------------------------------------------------- #
def test_alt_alta_ekle_kaynak_ve_eslesme():
    ekim = pd.DataFrame({"Cari": ["A"], "Tutar": [10.0]})
    kasim = pd.DataFrame({"Cari Adı": ["B"], "Tutar": [20.0]})
    o = _oturum(ekim, kasim)
    mesaj = calistir(o, "alt_alta_ekle", {"tablo": "dosya2", "eslesme": {"Cari Adı": "Cari"},
                                          "kaynak_sutunu": "Kaynak"})
    assert list(o.df["Cari"]) == ["A", "B"]
    assert list(o.df["Kaynak"]) == ["Ana dosya", "dosya2.xlsx"]
    assert "UYARI" not in mesaj


def test_alt_alta_ekle_farkli_sutun_uyarir():
    o = _oturum(pd.DataFrame({"Cari": ["A"]}), pd.DataFrame({"Firma": ["B"]}))
    mesaj = calistir(o, "alt_alta_ekle", {"tablo": "dosya2"})
    assert "UYARI" in mesaj and "Firma" in mesaj


def test_bilgi_getir_duseyara():
    kayit = pd.DataFrame({"Hesap Kodu": [153, 770, 999], "Tutar": [1.0, 2.0, 3.0]})
    plan = pd.DataFrame({"Kod": ["153", "770", "770"], "Hesap Adı": ["Ticari Mallar", "Genel Yön.", "Mükerrer"]})
    o = _oturum(kayit, plan)
    mesaj = calistir(o, "bilgi_getir", {"tablo": "dosya2", "anahtar_eslesme": {"Hesap Kodu": "Kod"},
                                        "getirilecek_sutunlar": ["Hesap Adı"]})
    assert list(o.df["Hesap Adı"].fillna("-")) == ["Ticari Mallar", "Genel Yön.", "-"]
    assert len(o.df) == 3
    assert "1 satırda karşılık yok" in mesaj and "tekrar" in mesaj


def test_tarif_coklu_dosyayla_tekrar_uygulanir():
    o = _oturum(BIZ.copy(), KARSI.copy())
    calistir(o, "mutabakat", {"tablo": "dosya2", "tutar_sutunu": "Tutar", "karsi_tutar_sutunu": "Borç",
                              "anahtar_eslesme": {"Fatura No": "Belge No"}})
    calistir(o, "filtrele", {"sutun": "Durum", "operator": "!=", "deger": "Eşleşti"})
    tarif = {"adimlar": o.adimlar}
    tekrar = recipes.uygula(tarif, BIZ.copy(), {"dosya2": KARSI.copy()})
    assert len(tekrar.df) == len(o.df) == 4
