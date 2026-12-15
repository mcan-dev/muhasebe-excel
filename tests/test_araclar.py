"""Araç testleri: çok sayfalı işlemler, geri alma, hata durumunda değişmeme ve Excel çıktısı."""
import io

import pandas as pd
import pytest

from muhasebe import excel_io
from muhasebe.calisma import Calisma
from muhasebe.tools import AracHatasi, calistir


def _kitap() -> Calisma:
    ekim = pd.DataFrame({
        "Fiş No": ["1", "2", "3", "4"],
        "Tarih": pd.to_datetime(["2026-10-02", "2026-10-05", "2026-10-09", "2026-10-20"]),
        "Birim Kodu": ["B01", "B02", "B01", "B01"],
        "Ekonomik Kod": ["03.2.1", "03.2.1", "03.5.1", "03.2.1"],
        "Firma": ["X Ltd", "Y AŞ", "X Ltd", None],
        "VKN": ["111", "222", "111", None],
        "Tutar": [1000.0, 25000.0, 500.0, 12000.0],
        "KDV": [200.0, 5000.0, 100.0, 2400.0],
    })
    kasim = ekim.copy()
    kasim["Fiş No"] = ["5", "6", "7", "8"]
    kasim["Tarih"] = kasim["Tarih"] + pd.Timedelta(days=31)
    kasim["Tutar"] = [2000.0, 300.0, 700.0, 50000.0]
    birimler = pd.DataFrame({"Birim Kodu": ["B01", "B02"], "Birim Adı": ["Strateji", "Bilgi İşlem"]})
    kodlar = pd.DataFrame({"Ekonomik Kod": ["03.2.1", "03.5.1"], "Ekonomik Kod Adı": ["Kırtasiye", "Haberleşme"]})
    return Calisma(sayfalar={"Ekim": ekim, "Kasım": kasim, "Birimler": birimler, "Ekonomik Kodlar": kodlar},
                   aktif="Ekim")


def test_icmal_senaryosu_adim_adim():
    """Üst yazıdaki 'birim + ekonomik kod bazında, aylar ayrı sütunda' icmal tablosu."""
    c = _kitap()
    calistir(c, "alt_alta_birlestir", {"sayfalar": ["Ekim", "Kasım"], "hedef_sayfa": "Tüm Kayıtlar",
                                       "kaynak_sutunu": "Ay"})
    calistir(c, "sayfalari_birlestir", {"sol_sayfa": "Tüm Kayıtlar", "sag_sayfa": "Birimler",
                                        "anahtarlar": {"Birim Kodu": "Birim Kodu"}, "getirilecek_sutunlar": ["Birim Adı"]})
    calistir(c, "sayfalari_birlestir", {"sol_sayfa": "Tüm Kayıtlar", "sag_sayfa": "Ekonomik Kodlar",
                                        "anahtarlar": {"Ekonomik Kod": "Ekonomik Kod"}})
    calistir(c, "rapor_olustur", {"kaynak_sayfalar": ["Tüm Kayıtlar"], "hedef_sayfa": "İcmal",
                                  "satirlar": ["Birim Adı", "Ekonomik Kod", "Ekonomik Kod Adı"], "degerler": ["Tutar"],
                                  "sutunlara_ac": "Ay", "toplam_sutunu": "Toplam", "toplam_satiri": True})
    calistir(c, "hesaplanan_sutun", {"sayfa": "İcmal", "sutun": "Sıra No", "formul": "1"})
    calistir(c, "ozel_islem", {"aciklama": "Sıra numarası", "kod":
                               "df = sayfalar['İcmal']\ndf['Sıra No'] = range(1, len(df) + 1)\nsayfalar['İcmal'] = df"})
    calistir(c, "sutunlari_duzenle", {"sayfa": "İcmal", "yeniden_adlandir": {"Birim Adı": "Harcama Birimi"},
                                      "sira": ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı",
                                               "Ekim", "Kasım", "Toplam"]})
    icmal = c.sayfalar["İcmal"]
    assert list(icmal.columns) == ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim",
                                   "Kasım", "Toplam"]
    satir = icmal[(icmal["Harcama Birimi"] == "Strateji") & (icmal["Ekonomik Kod"] == "03.2.1")].iloc[0]
    assert (satir["Ekim"], satir["Kasım"], satir["Toplam"]) == (13000.0, 52000.0, 65000.0)
    cikti = c.cikti("İcmal")
    assert cikti.iloc[-1]["Toplam"] == pytest.approx(91500.0)  # tüm tutarların toplamı
    assert cikti.iloc[-1]["Sıra No"] == "GENEL TOPLAM"
    # Kaynak sayfalar korunur
    assert len(c.sayfalar["Ekim"]) == 4 and "Birim Adı" not in c.sayfalar["Ekim"].columns


def test_filtre_yeni_sayfaya_ve_kaynak_degismez():
    c = _kitap()
    calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "`Tutar` >= 10000", "hedef_sayfa": "10 Bin Üzeri"})
    assert list(c.sayfalar["10 Bin Üzeri"]["Fiş No"]) == ["2", "4"]
    assert len(c.sayfalar["Ekim"]) == 4
    assert c.aktif == "10 Bin Üzeri"


def test_eslesmeyen_ve_bos_vkn():
    c = _kitap()
    calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "BOS(`VKN`)", "hedef_sayfa": "VKN Eksik"})
    assert list(c.sayfalar["VKN Eksik"]["Fiş No"]) == ["4"]
    c.sayfalar["Birimler"] = c.sayfalar["Birimler"].iloc[:1]
    calistir(c, "sayfalari_birlestir", {"sol_sayfa": "Ekim", "sag_sayfa": "Birimler",
                                        "anahtarlar": {"Birim Kodu": "Birim Kodu"}, "tur": "eslesmeyen",
                                        "hedef_sayfa": "Tanımsız Birim"})
    assert list(c.sayfalar["Tanımsız Birim"]["Fiş No"]) == ["2"]


def test_hata_olursa_hicbir_sey_degismez_ve_gecmise_yazilmaz():
    c = _kitap()
    c.yeni_tur()
    with pytest.raises(AracHatasi, match="Bunu mu demek"):
        calistir(c, "hesaplanan_sutun", {"sayfa": "Ekim", "sutun": "X", "formul": "`Tutr` * 2"})
    assert "X" not in c.sayfalar["Ekim"].columns
    assert c.gecmis == []


def test_geri_al_onceki_tura_doner():
    c = _kitap()
    c.yeni_tur()
    calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "`Tutar` > 1000"}, onayli=True)
    calistir(c, "sirala", {"sayfa": "Ekim", "sutunlar": ["Tutar"], "azalan": True})
    c.yeni_tur()
    calistir(c, "sayfa_sil", {"sayfalar": ["Kasım"]})
    assert "Kasım" in c.sayfalar and c.bekleyen, "sayfa silme önce onay ister"
    calistir(c, "sayfa_sil", {"sayfalar": ["Kasım"]}, onayli=True)
    assert "Kasım" not in c.sayfalar
    calistir(c, "geri_al")
    assert "Kasım" in c.sayfalar and list(c.sayfalar["Ekim"]["Fiş No"]) == ["2", "4"]
    calistir(c, "geri_al")
    assert len(c.sayfalar["Ekim"]) == 4


def test_kosullu_sutun_ve_ara_toplam():
    c = _kitap()
    calistir(c, "kosullu_sutun", {"sayfa": "Ekim", "sutun": "Sınıf", "kurallar": [
        {"kosul": "`Tutar` >= 20000", "deger": "Büyük"}, {"kosul": "`Tutar` >= 1000", "deger": "Orta"}],
        "varsayilan": "Küçük"})
    assert list(c.sayfalar["Ekim"]["Sınıf"]) == ["Orta", "Büyük", "Küçük", "Orta"]
    calistir(c, "sirala", {"sayfa": "Ekim", "sutunlar": ["Birim Kodu"]})
    calistir(c, "ara_toplam_ekle", {"sayfa": "Ekim", "grup_sutunu": "Birim Kodu", "toplanacak_sutunlar": ["Tutar"]})
    df = c.sayfalar["Ekim"]
    assert df[df["Birim Kodu"] == "B01 Toplamı"]["Tutar"].iloc[0] == 13500.0


def test_genisten_uzuna_ve_sayfalara_bol():
    c = Calisma(sayfalar={"Bütçe": pd.DataFrame({"Birim": ["A", "B"], "Ocak": [1, 2], "Şubat": [3, 4]})})
    calistir(c, "genisten_uzuna", {"sabit_sutunlar": ["Birim"], "degisken_adi": "Ay", "deger_adi": "Tutar",
                                   "hedef_sayfa": "Uzun"})
    assert len(c.sayfalar["Uzun"]) == 4
    calistir(c, "sayfalara_bol", {"sayfa": "Uzun", "sutun": "Birim"})
    assert list(c.sayfalar["A"]["Tutar"]) == [1, 3]


def test_sayfa_adi_harf_duyarsiz_ve_uzun_ad_hatasi():
    c = _kitap()
    assert "Kasım" in calistir(c, "sayfa_onizle", {"sayfa": "kasım"})
    with pytest.raises(AracHatasi, match="31 karakter"):
        calistir(c, "sayfa_olustur", {"ad": "Bu çok çok uzun bir sayfa adıdır ve sığmaz"})


def test_excel_ciktisi_tum_sayfalar_ve_toplam():
    c = _kitap()
    calistir(c, "toplam_satiri", {"sayfa": "Ekim", "sutunlar": ["Tutar", "KDV"]})
    veri = excel_io.yaz(c)
    kitap = pd.ExcelFile(io.BytesIO(veri))
    assert kitap.sheet_names == ["Ekim", "Kasım", "Birimler", "Ekonomik Kodlar", "İşlem Kaydı"]
    from openpyxl import load_workbook
    ws = load_workbook(io.BytesIO(veri))["Ekim"]
    son = [h.value for h in ws[ws.max_row]]
    assert son[0] == "TOPLAM" and any(isinstance(v, str) and v.startswith("=SUM(") for v in son)
    assert pd.read_excel(kitap, "Ekim")["Tutar"].iloc[:-1].sum() == 38500.0


def test_rapor_olustur_tek_adimda_icmal_ve_otomatik_ad_getirme():
    """Model ad_getir vermeyi unutsa bile Birim Adı / Ekonomik Kod Adı ortak kodla getirilir."""
    c = _kitap()
    mesaj = calistir(c, "rapor_olustur", {
        "hedef_sayfa": "İcmal", "kaynak_sayfalar": ["Ekim", "Kasım"],
        "satirlar": ["Birim Adı", "Ekonomik Kod", "Ekonomik Kod Adı"], "degerler": ["Tutar"],
        "sutunlara_ac": "Ay", "toplam_sutunu": "Toplam", "sutun_adlari": {"Birim Adı": "Harcama Birimi"},
        "sutun_sirasi": ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım", "Toplam"],
        "toplam_satiri": True})
    df = c.sayfalar["İcmal"]
    assert list(df.columns) == ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım",
                                "Toplam"]
    assert list(df["Sıra No"]) == [1, 2, 3]
    assert list(df["Harcama Birimi"]) == ["Bilgi İşlem", "Strateji", "Strateji"]  # birim adına göre sıralı
    assert df["Toplam"].sum() == 91500.0
    assert "otomatik" in mesaj and "GENEL TOPLAM" == c.cikti("İcmal").iloc[-1]["Sıra No"]
    assert c.bicimler["İcmal"]["Ekim"] == "para"


def test_rapor_olustur_ayrintili_liste():
    c = _kitap()
    calistir(c, "rapor_olustur", {
        "hedef_sayfa": "10 Bin Üzeri", "kaynak_sayfalar": ["Ekim", "Kasım"], "kosul": "`Tutar` >= 10000",
        "sutun_sirasi": ["Fiş No", "Tarih", "Birim Adı", "Firma", "Tutar"], "siralama": ["Tarih"]})
    df = c.sayfalar["10 Bin Üzeri"]
    assert list(df["Fiş No"]) == ["2", "4", "8"]
    assert list(df["Birim Adı"]) == ["Bilgi İşlem", "Strateji", "Strateji"]


def test_rapor_eksik_parametreleri_sablondan_tamamlar():
    """Modelin gerçekte yaptığı eksik çağrı: sutunlara_ac yok, Ekonomik Kod gruplamada unutulmuş."""
    c = _kitap()
    calistir(c, "rapor_olustur", {
        "hedef_sayfa": "İcmal", "kaynak_sayfalar": ["Ekim", "Kasım"], "kaynak_sutunu_adi": "Ay", "kosul": "true",
        "satirlar": ["Birim Adı", "Ekonomik Kod Adı"], "degerler": ["Tutar", "KDV"], "sira_no": True,
        "sutun_adlari": {"Birim Adı": "Harcama Birimi"}, "toplam_satiri": True,
        "sutun_sirasi": ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım", "Toplam"]})
    df = c.sayfalar["İcmal"]
    assert list(df.columns) == ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım",
                                "Toplam"]
    assert df["Ekonomik Kod"].notna().all() and df["Toplam"].sum() == 91500.0


def test_rapor_verisi_olmayan_sablon_sutununda_hata_verir():
    c = _kitap()
    with pytest.raises(AracHatasi, match="veri bulunamadı: Onay Tarihi"):
        calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"],
                                      "sutun_sirasi": ["Fiş No", "Onay Tarihi"]})
    calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"],
                                  "sutun_sirasi": ["Fiş No", "Onay Tarihi"], "bos_sutunlar": ["Onay Tarihi"]})
    assert c.sayfalar["L"]["Onay Tarihi"].isna().all()


def test_turkce_alfabetik_siralama():
    c = Calisma(sayfalar={"S": pd.DataFrame({"Ad": ["Zeki", "İdari", "Çorum", "Bilgi", "Şube", "Ilgaz"]})})
    calistir(c, "sirala", {"sutunlar": ["Ad"]})
    assert list(c.sayfalar["S"]["Ad"]) == ["Bilgi", "Çorum", "Ilgaz", "İdari", "Şube", "Zeki"]


def test_sablon_adlari_kelime_bazinda_eslesir_ve_deger_gruptan_cikar():
    c = _kitap()
    calistir(c, "rapor_olustur", {
        "hedef_sayfa": "KDV Listesi", "kaynak_sayfalar": ["Ekim", "Kasım"], "kosul": "DOLU(VKN)",
        "satirlar": ["Firma", "VKN", "KDV"], "degerler": ["Tutar", "KDV"],
        "sutun_sirasi": ["Firma Ünvanı", "VKN", "Tutar", "KDV"], "siralama": ["Tutar"], "azalan": True})
    df = c.sayfalar["KDV Listesi"]
    assert list(df.columns) == ["Firma Ünvanı", "VKN", "Tutar", "KDV"]
    assert list(df["Firma Ünvanı"]) == ["Y AŞ", "X Ltd"]


def test_sorgula_hicbir_seyi_degistirmez():
    c = _kitap()
    once = {k: v.copy() for k, v in c.sayfalar.items()}
    cevap = calistir(c, "sorgula", {"kaynak_sayfalar": ["Ekim", "Kasım"], "satirlar": ["Birim Adı"],
                                    "degerler": ["Tutar"], "siralama": ["Tutar"], "azalan": True})
    assert cevap.index("Strateji") < cevap.index("Bilgi İşlem") and "91.500,00" in cevap
    assert list(c.sayfalar) == list(once) and all(c.sayfalar[k].equals(once[k]) for k in once)


def test_formulde_tirnaksiz_bosluklu_sutun_adi():
    from muhasebe.ifade import maske
    df = pd.DataFrame({"Birim Adı": ["A", ""], "Tutar (KDV Hariç)": [5, 15]})
    assert list(maske(df, "Birim Adı != '' and Tutar (KDV Hariç) > 1")) == [True, False]


def test_ayni_adli_sutun_olusturan_yeniden_adlandirma_reddedilir():
    c = _kitap()
    with pytest.raises(AracHatasi, match="zaten var"):
        calistir(c, "rapor_olustur", {"hedef_sayfa": "R", "kaynak_sayfalar": ["Ekim"],
                                      "sutun_adlari": {"Firma": "VKN"}})
    with pytest.raises(AracHatasi, match="Aynı adlı"):
        calistir(c, "sutunlari_duzenle", {"sayfa": "Ekim", "yeniden_adlandir": {"Firma": "VKN"}})


def test_listede_toplam_satiri_sayisal_sutunlardan():
    c = _kitap()
    calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"], "satirlar": ["Fiş No", "Tutar"],
                                  "toplam_satiri": True})
    assert c.toplamlar["L"]["sutunlar"] == ["Tutar", "KDV"] or c.toplamlar["L"]["sutunlar"] == ["Tutar"]
    assert c.cikti("L").iloc[-1]["Tutar"] == 38500.0


def test_sablonda_istenmeyen_sutunlara_acma_yok_sayilir():
    c = _kitap()
    m = calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"], "degerler": ["Tutar"],
                                      "sutunlara_ac": "Firma", "sutun_sirasi": ["Fiş No", "Tutar"]})
    assert "yok sayıldı" in m
    assert list(c.sayfalar["L"].columns) == ["Fiş No", "Tutar"]


def test_toplam_satiri_olmayan_sutunlari_atlar():
    c = _kitap()
    m = calistir(c, "toplam_satiri", {"sayfa": "Ekim", "sutunlar": ["Ekim", "Kasım"]})
    assert "atlandı" in m and "Tutar" in c.toplamlar["Ekim"]["sutunlar"]


def test_sablondaki_kucuk_yazim_hatasi_eslesir():
    c = _kitap()
    m = calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"],
                                      "sutun_sirasi": ["Fiş No", "Tutarr"]})
    assert "'Tutarr' için 'Tutar'" in m
    assert list(c.sayfalar["L"].columns) == ["Fiş No", "Tutar"]


def test_sayfa_onizle_siralar():
    c = _kitap()
    cevap = calistir(c, "sayfa_onizle", {"sayfa": "Ekim", "siralama": "Tutar", "azalan": True, "satir_sayisi": 1,
                                        "sutunlar": ["Firma"]})
    en_buyuk = c.sayfalar["Ekim"].sort_values("Tutar", ascending=False).iloc[0]["Firma"]
    assert en_buyuk in cevap and "Tutar" in cevap


def test_sablonda_eski_adla_anilan_yeniden_adlandirilmis_sutun():
    c = _kitap()
    calistir(c, "rapor_olustur", {"hedef_sayfa": "L", "kaynak_sayfalar": ["Ekim"],
                                  "sutun_adlari": {"Firma": "Firma Ünvanı"}, "sutun_sirasi": ["Fiş No", "Firma", "Tutar"]})
    assert list(c.sayfalar["L"].columns) == ["Fiş No", "Firma Ünvanı", "Tutar"]
