"""Dosya okuma testleri: Excel (başlık satırı bulma), CSV, Word, PDF."""
import io

import pandas as pd
import pytest

from muhasebe import okuyucu
from muhasebe.calisma import Calisma
from muhasebe.yardimci import AracHatasi


def _excel(sayfalar: dict, ust_bosluk: int = 0) -> bytes:
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as y:
        for ad, df in sayfalar.items():
            df.to_excel(y, sheet_name=ad, index=False, startrow=ust_bosluk)
            if ust_bosluk:
                y.sheets[ad]["A1"] = "KURUM ADI"
    return tampon.getvalue()


def test_excel_tum_sayfalar_ve_ust_baslik_atlanir():
    veri = _excel({"Ekim": pd.DataFrame({"Fiş No": ["1", "2"], "Tutar": [10.5, 20.0]}),
                   "Kasım": pd.DataFrame({"Fiş No": ["3"], "Tutar": [5.0]})}, ust_bosluk=3)
    c = Calisma()
    mesaj = okuyucu.dosya_ekle(c, "kayit.xlsx", veri)
    assert list(c.sayfalar) == ["Ekim", "Kasım"]
    assert list(c.sayfalar["Ekim"].columns) == ["Fiş No", "Tutar"]
    assert c.sayfalar["Ekim"]["Tutar"].sum() == 30.5
    assert "2 sayfa" in mesaj


def test_ayni_adli_sayfa_cakismasi():
    c = Calisma()
    okuyucu.dosya_ekle(c, "a.xlsx", _excel({"Sayfa1": pd.DataFrame({"x": [1]})}))
    okuyucu.dosya_ekle(c, "b.xlsx", _excel({"Sayfa1": pd.DataFrame({"y": [2]})}))
    assert list(c.sayfalar) == ["Sayfa1", "b-Sayfa1"]


def test_csv_noktali_virgul_ve_turkce():
    veri = "Firma;Tutar\nÇağ Ltd;1.234,50\nŞen AŞ;10,00\n".encode("cp1254")
    c = Calisma()
    okuyucu.dosya_ekle(c, "liste.csv", veri)
    df = c.sayfalar["liste"]
    assert list(df["Firma"]) == ["Çağ Ltd", "Şen AŞ"]


def test_word_metin_ve_tablo():
    import docx
    d = docx.Document()
    d.add_paragraph("Firma bazında liste hazırlanacaktır.")
    t = d.add_table(rows=2, cols=2)
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Firma", "Tutar"
    t.rows[1].cells[0].text, t.rows[1].cells[1].text = "A", "1.500,00"
    tampon = io.BytesIO()
    d.save(tampon)
    c = Calisma()
    okuyucu.dosya_ekle(c, "yazi.docx", tampon.getvalue())
    b = c.belgeler["yazi.docx"]
    assert "Firma bazında" in b.metin and "[Tablo 1: Firma | Tutar]" in b.metin
    assert list(b.tablolar[0].columns) == ["Firma", "Tutar"]


def test_pdf_metin_ve_tablo():
    from fpdf import FPDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", size=11)
    pdf.cell(0, 8, "Tablo asagidaki gibi hazirlanacaktir.", new_x="LMARGIN", new_y="NEXT")
    for satir in (["Birim", "Tutar"], ["A", "100"]):
        for h in satir:
            pdf.cell(40, 8, h, border=1)
        pdf.ln()
    c = Calisma()
    okuyucu.dosya_ekle(c, "yazi.pdf", bytes(pdf.output()))
    b = c.belgeler["yazi.pdf"]
    assert "hazirlanacaktir" in b.metin
    assert b.tablolar and list(b.tablolar[0].columns) == ["Birim", "Tutar"]


def test_desteklenmeyen_dosya():
    with pytest.raises(AracHatasi, match=".docx"):
        okuyucu.dosya_ekle(Calisma(), "eski.doc", b"x")
    with pytest.raises(AracHatasi, match="desteklenmiyor"):
        okuyucu.dosya_ekle(Calisma(), "sunum.pptx", b"x")


def test_markdown_tablolari_ayristirilir():
    from muhasebe.gorsel import markdown_tablolari
    metin = "Başlık\n\n| Birim | Tutar |\n|---|---:|\n| Strateji | 1.250,00 |\n| **Toplam** | 1.250,00 |\n\nSon"
    tablolar = markdown_tablolari(metin)
    assert len(tablolar) == 1 and list(tablolar[0].columns) == ["Birim", "Tutar"] and len(tablolar[0]) == 2


def test_gorsel_model_yoksa_anlasilir_hata(monkeypatch):
    import io
    import pytest
    from PIL import Image
    from muhasebe import gorsel, okuyucu
    from muhasebe.calisma import Calisma
    from muhasebe.yardimci import AracHatasi
    from muhasebe import ocr
    monkeypatch.setattr(gorsel, "model_hazir_mi", lambda host=None: False)
    monkeypatch.setattr(ocr, "windows_ocr_var_mi", lambda: False)
    b = io.BytesIO(); Image.new("RGB", (40, 20), "white").save(b, format="PNG")
    with pytest.raises(AracHatasi, match="okunamadı"):
        okuyucu.dosya_ekle(Calisma(), "foto.png", b.getvalue())


def test_gorsel_belge_olarak_eklenir(monkeypatch):
    import io
    from PIL import Image
    from muhasebe import gorsel, okuyucu
    from muhasebe.calisma import Calisma
    from muhasebe import ocr
    monkeypatch.setattr(ocr, "metni_oku", lambda g: ("| Kalem | Tutar |\n|---|---|\n| Kira | 100 |", "test"))
    b = io.BytesIO(); Image.new("RGB", (3000, 1000), "white").save(b, format="JPEG")
    c = Calisma()
    mesaj = okuyucu.dosya_ekle(c, "fis.jpg", b.getvalue())
    belge = c.belgeler["fis.jpg"]
    assert "okundu" in mesaj and belge.tur == "gorsel" and len(belge.tablolar) == 1
    assert max(Image.open(io.BytesIO(belge.gorsel)).size) <= 1600
