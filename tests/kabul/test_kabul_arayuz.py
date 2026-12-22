"""Arayüz testleri (Streamlit AppTest). K12: Türkçe metinler, onay düğmeleri, ilerleme; H8: Yeni iş başlat."""
from __future__ import annotations

import re
import shutil
import tempfile
from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from muhasebe.agent import Tur

from conftest import KOK, VERI

INGILIZCE = re.compile(r"\b(Upload|Browse|Drag|drop|per file|None|empty|Download|Search|Error|Traceback|Exception)\b")


def _klasor() -> Path:
    """Kullanıcının çalışma klasörü yerine geçen geçici klasör: bir Excel ve bir yazı."""
    k = Path(tempfile.mkdtemp(prefix="muhasebe_klasor_"))
    for d in ["giderler_2026.xlsx", "talimat_yazisi.docx"]:
        shutil.copy2(VERI / d, k / d)
    return k


def _uygulama():
    at = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()
    o = at.session_state["oturum"]
    o.klasor_sec(_klasor())
    o._klasoru_esitle("")  # klasördeki tek Excel ve tek yazı açılır
    return at.run(), o


def _gorunen_metin(at) -> str:
    parcalar = [m.value for m in at.markdown] + [b.label for b in at.button] + [c.value for c in at.caption]
    parcalar += [e.value for e in at.error] + [w.value for w in at.warning] + [i.value for i in at.info]
    return "\n".join(map(str, parcalar))


def test_k12_yazi_ozeti_onay_dugmeleri_ve_turkce_metin():
    at, o = _uygulama()
    at.session_state["bekleyen_mesaj"] = "Yazıyı özetle, bizden ne isteniyor?"
    at.run()
    assert not at.exception
    etiketler = [b.label for b in at.button]
    assert "Onayla" in etiketler and "Vazgeç" in etiketler
    metin = _gorunen_metin(at)
    assert "18.12.2026" in metin and not INGILIZCE.search(metin), INGILIZCE.search(metin)


def test_h8_yeni_is_baslat_her_seyi_temizler():
    at, o = _uygulama()
    at.session_state["bekleyen_mesaj"] = "Yazıyı özetle"
    at.run()
    yeni = next(b for b in at.button if "Yeni iş başlat" in b.label)
    yeni.click().run()
    assert not at.exception
    o2 = at.session_state["oturum"]
    assert o2 is not o and not o2.c.sayfalar and not o2.c.belgeler and not o2.turlar
    assert o2.klasor == o.klasor  # klasör seçili kalır; yalnızca sohbet ve bellekteki durum temizlenir


@pytest.mark.model
def test_k12_plan_onayi_arayuzde_ilerlemeyle_calisir():
    """Tur 6: ilerleme göstergesi Streamlit iç özelliğine baktığı için arayüzde plan onayı hata veriyordu."""
    at, o = _uygulama()
    at.session_state["bekleyen_mesaj"] = "Yazıda istenenlerin hepsini yap"
    at.run()
    at.session_state["bekleyen_eylem"] = "onayla"
    at.run()
    assert not at.exception
    assert "Adım 1/6" in o.turlar[-1].yanit and o.bekleyen, o.turlar[-1].yanit
    assert "ulaşılamadı" not in o.turlar[-1].yanit


def test_k12_yuzde_adli_tutar_sutunu_bilimsel_gosterimle_cikmaz():
    """Tur 6: 'Genel Yönetim Gideri (%6)' tutar sütunu oran sanılıp 4,142e+04 diye gösteriliyordu."""
    import pandas as pd

    from muhasebe.gorunum import oran_mi, turkce_sayi

    df = pd.DataFrame({"Genel Yönetim Gideri (%6)": [41418.84], "KDV Oranı": [0.2], "KDV %": [20]})
    assert not oran_mi(df, "Genel Yönetim Gideri (%6)") and oran_mi(df, "KDV Oranı") and oran_mi(df, "KDV %")
    assert turkce_sayi(41418.84) == "41.418,84" and turkce_sayi(None) == ""


def test_sayfa_yenilenince_calisma_geri_gelir():
    """Kullanıcı: 'her sayfa yenilendiğinde neden her şey sıfırdan başlıyor'. Yenileme = yeni tarayıcı oturumu."""
    at, o = _uygulama()
    at.session_state["bekleyen_mesaj"] = "Yazıyı özetle"
    at.run()
    assert not at.exception and o.turlar
    yeni = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()  # sayfa yenilendi
    assert not yeni.exception
    o2 = yeni.session_state["oturum"]
    assert set(o2.c.sayfalar) == set(o.c.sayfalar) and len(o2.turlar) == len(o.turlar)
    assert o2.c.plan is not None and any("Onayla" == b.label for b in yeni.button)
    # "Yeni iş başlat" kaydı da siler: sonraki yenilemede boş başlar
    next(b for b in yeni.button if "Yeni iş başlat" in b.label).click().run()
    son = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()
    assert not son.session_state["oturum"].c.sayfalar and not son.session_state["oturum"].turlar


def test_hizli_eylem_dugmeleri_duruma_gore_gorunur():
    at, o = _uygulama()
    etiketler = [b.label for b in at.button]
    assert "Yazıyı özetle" in etiketler and "Yazıdakilerin hepsini uygula" in etiketler
    next(b for b in at.button if b.label == "Yazıyı özetle").click().run()
    assert not at.exception and o.c.plan is not None and "Onayla" in [b.label for b in at.button]


def test_toplam_satirinda_oran_sutunu_toplanmaz_ve_bos_hucre_none_yazmaz():
    """Kullanıcı ekranında toplam satırında 'KDV %' 150,00 ve boş hücrelerde 'None' görünüyordu."""
    import pandas as pd

    from muhasebe.calisma import Calisma

    c = Calisma(sayfalar={"L": pd.DataFrame({"Proje": ["A", "B"], "KDV %": [20, 10], "Tutar": [100.0, 50.0]})})
    c.toplamlar["L"] = {"sutunlar": ["KDV %", "Tutar"], "etiket": "GENEL TOPLAM"}
    satir = c.toplam_satiri("L")
    assert "KDV %" not in satir and satir["Tutar"] == 150.0

    at, o = _uygulama()
    o.c.toplamlar["Giderler"] = {"sutunlar": ["Matrah", "KDV Oranı"], "etiket": "GENEL TOPLAM"}
    at.run()
    assert not at.exception


def test_bicimlendiriciler_her_degere_dayanikli():
    """Toplam satırında boş metin ('') oran biçimlendiricisine gidince ekran hata veriyordu (Tur: arayüz esnekliği)."""
    import numpy as np
    import pandas as pd

    from muhasebe.gorunum import oran_gosterimi, turkce_sayi

    for f in (turkce_sayi, oran_gosterimi):
        for v in [None, "", "GENEL TOPLAM", np.nan, pd.NA, pd.NaT, 20, 0.2, np.float64(1234.5), np.int64(7), True]:
            assert isinstance(f(v), str)
    assert turkce_sayi(1234567.891) == "1.234.567,89" and oran_gosterimi(0.2) == "0,2" and turkce_sayi(None) == ""
    # Gerçek Styler çıktısı (Streamlit'in tabloyu çizerken yaptığı) hata vermemeli ve 'None' yazmamalı
    df = pd.DataFrame({"Proje": ["A", "GENEL TOPLAM"], "KDV Oranı": [0.2, None], "Tutar": [100.0, 100.0]})
    g = df.astype(object).where(df.notna(), "")
    html = g.style.format(subset=["Tutar"], formatter=turkce_sayi).format(
        subset=["KDV Oranı"], formatter=oran_gosterimi).to_html()
    assert "None" not in html and "100,00" in html


def test_klasor_secilmeden_karsilama_ekrani_ve_dosya_yukleme_yok():
    """Kullanıcı: dosya seçme / tablo önizleme / indirme olmayacak; uygulama seçilen klasörde çalışacak."""
    from muhasebe import kayit, klasor
    kayit.sil()  # önceki testlerin kayıtlı çalışması ve son klasörü yok sayılır: ilk açılış
    klasor.son_klasoru_kaydet(None)
    at = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()
    assert not at.exception
    etiketler = [b.label for b in at.button]
    assert "Klasör seç" in etiketler
    assert not at.get("file_uploader") and not at.get("download_button") and not at.get("dataframe")
    assert not INGILIZCE.search(_gorunen_metin(at))


def test_calisma_ekraninda_yalniz_sohbet_var_tablo_ve_indirme_yok():
    at, o = _uygulama()
    assert not at.exception
    assert not at.get("file_uploader") and not at.get("download_button") and not at.get("dataframe")
    metin = _gorunen_metin(at)
    assert o.klasor.name in metin and "giderler_2026.xlsx" in metin
    assert "Geri al" in [b.label for b in at.button]


def test_geri_al_dugmesi_dosyayi_da_geri_dondurur():
    from muhasebe.excel_okuyucu import excel_oku
    from muhasebe.tools import calistir
    at, o = _uygulama()
    x = o.klasor / "giderler_2026.xlsx"
    o.c.yeni_tur()
    calistir(o.c, "mukerrer_sil", {"sayfa": "Giderler"}, onayli=True)
    o._kaydet(Tur(kullanici="Mükerrerleri sil", yanit="Silindi."))
    satir = lambda: {a: len(df) for a, df, _ in excel_oku(x.read_bytes(), x.name)[0]}["Giderler"]  # noqa: E731
    assert satir() == 13
    at.run()
    next(b for b in at.button if b.label == "Geri al").click().run()
    assert not at.exception and satir() == 14
    assert "Dosya da önceki haline getirildi" in o.turlar[-1].yanit


def test_dosya_listesi_sorusu_modelsiz_cevaplanir():
    at, o = _uygulama()
    at.session_state["bekleyen_mesaj"] = "Klasörde hangi dosyalar var?"
    at.run()
    assert not at.exception and "talimat_yazisi.docx" in o.turlar[-1].yanit


def _iki_maddelik_is(o):
    """İş listesi tek onayla uygulanmış gibi: iki madde, iki ayrı kayıt."""
    from muhasebe.planlayici import Adim, Plan
    from muhasebe.tools import calistir
    o.c.plan = Plan(adimlar=[Adim(1, "Mükerrer faturalar çıkarılacaktır.", durum="tamam"),
                             Adim(2, "İcmal tablosu hazırlanacaktır.", durum="tamam")], onaylandi=True)
    for no, arac, prm in [(1, "mukerrer_sil", {"sayfa": "Giderler"}),
                          (2, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"]})]:
        o.c.yeni_tur()
        o.c.madde = f"Madde {no}"
        calistir(o.c, arac, prm, onayli=True)
        o._kaydet(Tur(kullanici="", yanit="Yapıldı."))


def test_geri_al_menusu_tek_onayla_yapilanlarin_hepsini_geri_alir():
    """Kullanıcı: 'geri aldım ancak excel dosyası değişmemiş' (6 işlemden yalnızca sonuncusu geri alınmıştı)."""
    at, o = _uygulama()
    x = o.klasor / "giderler_2026.xlsx"
    ilk = x.read_bytes()
    _iki_maddelik_is(o)
    assert x.read_bytes() != ilk
    at.run()
    assert not at.exception
    next(b for b in at.button if b.label == "Hepsini geri al (2 işlem)").click().run()
    assert not at.exception and x.read_bytes() == ilk, "dosya ilk haline birebir dönmeli"
    assert "2 işlemin hepsi" in o.turlar[-1].yanit
    assert [a.durum for a in o.plan.adimlar] == ["bekliyor", "bekliyor"]


def test_yalniz_son_islem_geri_alinirsa_kalanlar_soylenir():
    at, o = _uygulama()
    _iki_maddelik_is(o)
    tur = o.mesaj("geri al")
    assert "1 işlem hâlâ dosyada duruyor" in tur.yanit and "İcmal" not in o.c.sayfalar
    assert "Geri alındı" in o.mesaj("hepsini geri al").yanit and len(o.c.sayfalar["Giderler"]) == 14
    assert "Geri alınacak bir işlem yok" in o.mesaj("tüm işlemleri geri al").yanit


def test_ayri_onaylanan_isler_birlikte_geri_alinmaz():
    from muhasebe.tools import calistir
    at, o = _uygulama()
    _iki_maddelik_is(o)
    o.c.madde = None
    o.c.yeni_tur()
    calistir(o.c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Gider Türü"], "hedef_sayfa": "Tür"}, onayli=True)
    assert len(o.c.geri_alinacaklar()) == 1
    o.geri_al()
    assert len(o.c.geri_alinacaklar()) == 2


def test_durdurulan_adim_kaldigi_yerden_surebilir():
    at, o = _uygulama()
    _iki_maddelik_is(o)
    o.plan.adimlar[1].durum = "yapiliyor"   # tabloya işlendi ama durum yazılmadan durduruldu
    from muhasebe.planlayici import Adim
    o.plan.adimlar.append(Adim(3, "Tevkifat hesaplanacaktır.", durum="yapiliyor"))
    tur = o.durduruldu()
    assert "devam" in tur.yanit and [a.durum for a in o.plan.adimlar] == ["tamam", "tamam", "bekliyor"]


def test_is_surerken_ikinci_islem_ayni_anda_baslamaz():
    """'Durdur'a basılınca eski iş arkada sürerken ikinci bir işlem başlıyor, iş listesi karışıyordu."""
    import tomllib
    ayar = tomllib.loads((KOK / ".streamlit" / "config.toml").read_text(encoding="utf-8"))
    assert ayar["runner"]["fastReruns"] is False


def test_excelde_ac_dugmesi_calisilan_dosyayi_acar_ve_sohbete_mesaj_yazmaz(monkeypatch):
    from muhasebe import klasor
    acilan = []
    monkeypatch.setattr(klasor, "programda_ac", lambda yol: acilan.append(yol) or True)
    at, o = _uygulama()
    assert "Excel'de aç" not in [b.label for b in at.button]  # henüz değişiklik yok
    _iki_maddelik_is(o)
    at.run()
    n = len(o.turlar)
    next(b for b in at.button if b.label == "Excel'de aç").click().run()
    assert not at.exception and acilan == [o.klasor / "giderler_2026.xlsx"] and len(o.turlar) == n


def test_cevaplar_sade_gosterilir_rakamlar_degismez():
    at, o = _uygulama()
    o.turlar.append(Tur(kullanici="", yanit="GENEL (32.000,00) '`Gider Türü` == 'Personel'' oranında.\n\n"
                                            "- SSB-02: 15.186,44\nTablo yazıldı.\n\nDevam etmek isterseniz, geçebiliriz."))
    o.turlar.append(Tur(kullanici="", yanit="- ✅ **1.** Mükerrer kayıtlar: silindi\n- ⚠️ **2.** Hakediş"))
    at.run()
    metin = _gorunen_metin(at)
    assert "GENEL (32.000,00) **Gider Türü: Personel** oranında" in metin and "Devam etmek" not in metin
    assert "- SSB-02: 15.186,44\n\nTablo yazıldı." in metin
    assert "\n2. :orange[:material/warning:] Hakediş" in metin


def test_is_bitince_devam_tabloyu_yeniden_yaptirmaz(monkeypatch):
    """Kullanıcı: 6 madde bitmişken 'devam' deyince İcmal gereksizce yeniden düzenlendi."""
    import muhasebe.oturum as om
    at, o = _uygulama()
    _iki_maddelik_is(o)
    x = o.klasor / "giderler_2026.xlsx"
    once = x.read_bytes()
    def olmamali(*a, **k):
        raise AssertionError("modele gidilmemeli")
    monkeypatch.setattr(om, "sor", olmamali)
    durdur = o.durduruldu()  # son adım bitmişken basıldı
    assert "2 maddeden 2 tanesi" in durdur.yanit and "devam" not in durdur.yanit
    tur = o.mesaj("devam")
    assert "Yapılacak iş kalmadı" in tur.yanit and "Giderler, İcmal" in tur.yanit
    assert x.read_bytes() == once
    # asistan bir şey önermişse 'evet' ona cevaptır, modele gider
    o.turlar.append(Tur(kullanici="", yanit="KDV dahil de hesaplayayım mı?"))
    monkeypatch.setattr(om, "sor", lambda c, m, *a, **k: Tur(kullanici=m, yanit="Modele gitti."))
    assert o.mesaj("evet").yanit == "Modele gitti." and o.c.madde is None


def test_degisen_sayfa_soylenir_ve_excel_o_sayfayla_acilir():
    """Kullanıcı: 'excel tablosunda bir değişim göremedim' (değişen sayfa İcmal'di, dosya Giderler'de açılıyordu)."""
    from openpyxl import load_workbook
    at, o = _uygulama()
    _iki_maddelik_is(o)
    assert o.turlar[-1].dosya_notu.endswith("(değişen sayfa: İcmal)")
    wb = load_workbook(o.klasor / "giderler_2026.xlsx")
    assert wb.active.title == "İcmal"
    assert [w.title for w in wb if w.sheet_view.tabSelected] == ["İcmal"]


def test_yalniz_siralama_da_degisiklik_sayilir():
    from muhasebe.tools import calistir
    at, o = _uygulama()
    o.c.yeni_tur()
    calistir(o.c, "sirala", {"sayfa": "Giderler", "sutunlar": ["Matrah"], "azalan": True}, onayli=True)
    tur = o._kaydet(Tur(kullanici="sırala", yanit="Sıralandı."))
    assert "(değişen sayfa: Giderler)" in tur.dosya_notu
    from muhasebe.excel_okuyucu import excel_oku
    x = o.klasor / "giderler_2026.xlsx"
    df = {a: d for a, d, _ in excel_oku(x.read_bytes(), x.name)[0]}["Giderler"]
    assert df["Matrah"].is_monotonic_decreasing, "sıralama dosyaya da yazılmalı"


def test_bagli_dosyalar_menude_gorunur_ve_kaldirilabilir():
    from openpyxl import Workbook
    from muhasebe.tools import calistir
    at, o = _uygulama()
    Workbook().save(o.klasor / "ozet.xlsx")
    o._klasoru_esitle("ozet.xlsx")
    o.c.yeni_tur()
    calistir(o.c, "dosyaya_ozetle", {"grup_sutunu": "Tedarikçi", "hedef_dosya": "ozet.xlsx"}, onayli=True)
    o._kaydet(Tur(kullanici="özetle", yanit="Özetlendi."))
    at.run()
    assert not at.exception and "Bağlı dosyalar" in _gorunen_metin(at)
    next(b for b in at.button if b.label == "Bağlantıyı kaldır").click().run()
    assert not at.exception and not o.c.baglantilar and "Bağlı dosyalar" not in _gorunen_metin(at)
