"""Arayüz testleri (Streamlit AppTest). K12: Türkçe metinler, onay düğmeleri, ilerleme; H8: Yeni iş başlat."""
from __future__ import annotations

import re

import pytest
from streamlit.testing.v1 import AppTest

from conftest import KOK, dosya

INGILIZCE = re.compile(r"\b(Upload|Browse|Drag|drop|per file|None|empty|Download|Search|Error|Traceback|Exception)\b")


def _uygulama():
    at = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()
    o = at.session_state["oturum"]
    for d in ["giderler_2026.xlsx", "talimat_yazisi.docx"]:
        o.dosya_ekle(d, dosya(d))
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
    assert "✅ Onayla" in etiketler and "❌ Vazgeç" in etiketler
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
    assert "talimat_yazisi.docx" not in _gorunen_metin(at)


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
    assert o2.c.plan is not None and any("✅ Onayla" == b.label for b in yeni.button)
    # "Yeni iş başlat" kaydı da siler: sonraki yenilemede boş başlar
    next(b for b in yeni.button if "Yeni iş başlat" in b.label).click().run()
    son = AppTest.from_file(str(KOK / "app.py"), default_timeout=300).run()
    assert not son.session_state["oturum"].c.sayfalar and not son.session_state["oturum"].turlar


def test_hizli_eylem_dugmeleri_duruma_gore_gorunur():
    at, o = _uygulama()
    etiketler = [b.label for b in at.button]
    assert "📄 Yazıyı özetle" in etiketler and "▶️ Yazıdakilerin hepsini uygula" in etiketler
    next(b for b in at.button if b.label == "📄 Yazıyı özetle").click().run()
    assert not at.exception and o.c.plan is not None and "✅ Onayla" in [b.label for b in at.button]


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
