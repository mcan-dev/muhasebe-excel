"""Ajanın model gerektirmeyen kısımları: geçmiş biçimi ve cevap doğrulama."""
import pandas as pd

from muhasebe.agent import Tur, _dogrulama_notu, _gecmis_mesajlari
from muhasebe.calisma import Calisma


def _calisma():
    return Calisma(sayfalar={"Ekim": pd.DataFrame({"x": [1]}), "İcmal": pd.DataFrame({"y": [2]})})


def test_olusmayan_sayfa_icin_uyari_eklenir():
    c = _calisma()
    tur = Tur("hazırla", yanit="**İcmal** ve **KDV Listesi** hazırlandı.", olaylar=[
        {"arac": "rapor_olustur", "parametreler": {"hedef_sayfa": "VKN Eksik"}, "sonuc": "HATA", "basarili": False}])
    not_ = _dogrulama_notu(c, tur)
    assert "'KDV Listesi'" in not_ and "'VKN Eksik'" in not_ and "İcmal" not in not_


def test_her_sey_yolundaysa_uyari_yok():
    c = _calisma()
    tur = Tur("hazırla", yanit="'İcmal' sayfası hazırlandı.")
    assert _dogrulama_notu(c, tur) == ""


def test_gecmiste_arac_cagrilari_degil_sayfa_ozeti_verilir():
    tur = Tur("hazırla", yanit="Tamam", degisen_sayfalar=["İcmal"], olaylar=[
        {"arac": "rapor_olustur", "parametreler": {"hedef_sayfa": "İcmal"}, "sonuc": "ok", "basarili": True}])
    mesajlar = _gecmis_mesajlari([tur])
    assert "rapor_olustur" not in mesajlar[1]["content"] and "[Bu turda" not in mesajlar[1]["content"]


def test_koruma_anilmayan_sayfalari_korur():
    from muhasebe.agent import korunacak_sayfalar
    c = Calisma(sayfalar={k: pd.DataFrame({"x": [1]}) for k in
                          ["Ekim", "Kasım", "Harcama İcmali", "10.000 TL Üzeri Harcamalar"]})
    assert korunacak_sayfalar(c, "10.000 TL üzeri listesinde birim adı görünsün", []) == {
        "Ekim", "Kasım", "Harcama İcmali"}
    assert "Harcama İcmali" not in korunacak_sayfalar(c, "İcmal tablosuna KDV ekle", [])
    assert korunacak_sayfalar(c, "Ek talimattaki KDV listesini hazırla", []) == set(c.sayfalar)
    son = Tur("x", degisen_sayfalar=["Harcama İcmali"])
    assert "Harcama İcmali" not in korunacak_sayfalar(c, "Tabloda toplam yanlış, düzelt", [son])
    assert korunacak_sayfalar(c, "Geri al", []) == set()


def test_korunan_sayfa_degistirilemez_ama_yeni_sayfa_yazilabilir():
    import pytest
    from muhasebe.tools import AracHatasi, calistir
    c = Calisma(sayfalar={"Ekim": pd.DataFrame({"Tutar": [5.0, 50.0]})})
    c.korunan = {"Ekim"}
    with pytest.raises(AracHatasi, match="korunuyor"):
        calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "`Tutar` > 10"})
    calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "`Tutar` > 10", "hedef_sayfa": "Büyük"})
    assert len(c.sayfalar["Ekim"]) == 2 and len(c.sayfalar["Büyük"]) == 1
    assert "yok sayıldı: topyeksi" in calistir(c, "sayfa_onizle", {"sayfa": "Ekim", "topyeksi": 1})


def test_aracsiz_rakamli_cevap_bir_kez_duzeltilir():
    from muhasebe.agent import _cevap_denetimi
    c = _calisma()
    verilen = set()
    tur = Tur("Kasım en yüksek birim?")
    assert "hiçbir aracı" in _cevap_denetimi(c, tur, "En yüksek Birim 4", verilen)
    assert _cevap_denetimi(c, tur, "En yüksek Birim 4", verilen) is None
    tur2 = Tur("x", olaylar=[{"arac": "sorgula", "parametreler": {}, "sonuc": "Tutar toplamı: 159.999,17",
                              "basarili": True}])
    assert _cevap_denetimi(c, tur2, "Toplam 159.999,17", set()) is None


def test_arac_sonucunda_olmayan_tutar_duzeltilir():
    from muhasebe.agent import _cevap_denetimi
    tur = Tur("x", olaylar=[{"arac": "sorgula", "parametreler": {}, "sonuc": "Tutar toplamı: 159.999,17",
                             "basarili": True}])
    assert "159999.18" in _cevap_denetimi(_calisma(), tur, "Toplam 159.999,18", set())


def test_olusmayan_hedef_sayfa_icin_yeniden_denetilir():
    from muhasebe.agent import _cevap_denetimi
    c = _calisma()
    tur = Tur("x", olaylar=[
        {"arac": "rapor_olustur", "parametreler": {"hedef_sayfa": "KDV Listesi"}, "sonuc": "HATA", "basarili": False},
        {"arac": "rapor_olustur", "parametreler": {"hedef_sayfa": "İcmal"}, "sonuc": "ok", "basarili": True}])
    assert "KDV Listesi" in _cevap_denetimi(c, tur, "Hazır.", set())


def test_taklit_edilen_sistem_notu_temizlenir():
    from muhasebe.agent import _temizle
    assert _temizle("Hazır.\n\n[Bu turda değişen/oluşan sayfalar: A. İş tamamlandı.]") == "Hazır."


def test_son_cagri_hataliysa_bir_kez_yeniden_denetilir():
    from muhasebe.agent import _cevap_denetimi
    c = _calisma()
    tur = Tur("x", olaylar=[{"arac": "sorgula", "parametreler": {}, "sonuc": "ok", "basarili": True},
                            {"arac": "toplam_satiri", "parametreler": {}, "sonuc": "HATA", "basarili": False}])
    verilen = set()
    assert "hata verdi" in _cevap_denetimi(c, tur, "Tamamlandı.", verilen)
    assert _cevap_denetimi(c, tur, "Tamamlandı.", verilen) is None


def test_mesajda_anilan_belge_secilir():
    from muhasebe.agent import ilgili_belgeler
    from muhasebe.calisma import Belge
    c = _calisma()
    for ad in ["ust_yazi_harcama_icmali.pdf", "ek_talimat_kdv_listesi.docx"]:
        c.belgeler[ad] = Belge(ad=ad, tur="pdf", metin="x")
    assert ilgili_belgeler(c, "Ek talimattaki KDV listesini hazırla") == {"ek_talimat_kdv_listesi.docx"}
    assert ilgili_belgeler(c, "Yazıda istenen icmali hazırla") == {"ust_yazi_harcama_icmali.pdf"}
    assert ilgili_belgeler(c, "Belgeleri oku") == set()


def test_tirnakli_kalin_sayfa_adi_yanlis_uyari_vermez():
    c = _calisma()
    assert _dogrulama_notu(c, Tur("x", yanit='**"İcmal"** sayfasına bakalım.')) == ""


def test_degisen_sayfalar_kopyadan_etkilenmez():
    from muhasebe.tools import calistir
    c = Calisma(sayfalar={"Ekim": pd.DataFrame({"Tutar": [5.0, 50.0]}), "Kasım": pd.DataFrame({"Tutar": [1.0]})})
    once = c.anlik()
    calistir(c, "filtrele", {"sayfa": "Ekim", "kosul": "`Tutar` > 10", "hedef_sayfa": "Büyük"})
    assert c.degisenler(once) == ["Büyük"]
    once = c.anlik()
    calistir(c, "toplam_satiri", {"sayfa": "Kasım"})
    assert c.degisenler(once) == ["Kasım"]


def test_bos_cevapta_eksik_istekler_sorulur():
    from muhasebe.agent import _cevap_denetimi
    tur = Tur("x", olaylar=[{"arac": "rapor_olustur", "parametreler": {}, "sonuc": "ok", "basarili": True}])
    verilen = set()
    assert "HER isteği" in _cevap_denetimi(_calisma(), tur, "", verilen)
    assert _cevap_denetimi(_calisma(), tur, "", verilen) is None


def test_onay_mesajlari_taninir():
    from muhasebe.agent import onay_mesaji_mi
    for m in ["evet", "Tamam, devam et", "olur yap", "Evet lütfen"]:
        assert onay_mesaji_mi(m), m
    for m in ["evet ama sadece Ekim", "İcmal tablosunu hazırla", ""]:
        assert not onay_mesaji_mi(m), m


def test_onay_turunda_soru_kacisi_verilmez():
    from muhasebe.agent import _cevap_denetimi
    assert "Soru sorma" in _cevap_denetimi(_calisma(), Tur("evet"), "Hangi tabloyu istersiniz?", set())


def test_belge_oku_tablo_icerigini_gosterir():
    from muhasebe.calisma import Belge
    from muhasebe.tools import calistir
    c = _calisma()
    tablolar = [pd.DataFrame({"Kalem": [f"K{i}"], "Tutar": [i]}) for i in range(45)]
    c.belgeler["cetvel.docx"] = Belge(ad="cetvel.docx", tur="word", metin="Ekli 45 tablo", tablolar=tablolar)
    liste = calistir(c, "belge_oku", {})
    assert "Tablo 25:" in liste and "Tablo 26:" not in liste and "toplam 45 tablo" in liste
    assert "K44" in calistir(c, "belge_oku", {"belge": "cetvel", "tablo_no": 45})
    assert "Tablo 12:" in c.ozet_metni() and "Tablo 13:" not in c.ozet_metni()


def test_yazi_sorusu_aracsiz_cevaplanabilir_veri_sorusu_cevaplanamaz():
    """Kullanıcı: 'dosyada bunlardan başka bir şey isteniyor mu bizde' → model iç denetim uyarısını kullanıcıya yazdı."""
    from muhasebe.agent import _cevap_denetimi, _temizle
    from muhasebe.calisma import Belge
    c = _calisma()
    c.belgeler["yazi.pdf"] = Belge(ad="yazi.pdf", tur="pdf", metin="1) Mükerrer faturalar çıkarılacaktır.")
    soru = Tur("dosyada bunlardan başka bir şey isteniyor mu bizde")
    assert _cevap_denetimi(c, soru, "Hayır, yazıdaki 6 isteğin hepsi yapıldı.", set()) is None
    assert _cevap_denetimi(c, Tur("Kasım en yüksek birim?"), "En yüksek Birim 4", set()) is not None
    sizan = ("İsteklerin tamamlandığını belirttiğim için sistem denetimi uyarısını alıyorum. Bu mesajda hiçbir aracı "
             "başarıyla çalıştırmadım. Yazıda başka istek yok.")
    assert _temizle(sizan) == "Yazıda başka istek yok."


def test_soru_ve_is_ayrimi():
    """Sorular hiçbir şeyi değiştirmez; 'tevkifat hangi faturalara uygulandı?' tevkifatı yeniden hesaplatmamalı."""
    from muhasebe.agent import bilgi_sorusu_mu
    for m in ["dosyada bunlardan başka bir şey isteniyor mu bizde", "son tarih ne zaman, listeyi kime göndereceğiz?",
              "tevkifat hangi faturalara uygulandı?", "İcmal sayfasındaki proje toplamlarını söyle"]:
        assert bilgi_sorusu_mu(m), m
    for m in ["Mükerrer kayıt var mı? Varsa sil.", "Mükerrer faturaları sil", "Hizmet alımlarına tevkifat hesapla",
              "Yazıda istenenlerin hepsini yap"]:
        assert not bilgi_sorusu_mu(m), m
