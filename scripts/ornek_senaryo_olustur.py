"""Deneme senaryosu üretir (tamamen hayali veri, gerçek kurum/kişi bilgisi içermez).

Çıktılar (ornek_veriler/):
- harcama_kayitlari_2026.xlsx : 'Ekim' ve 'Kasım' harcama sayfaları (üstte kurum başlığı satırları var),
                                'Birimler' ve 'Ekonomik Kodlar' tanım sayfaları
- ust_yazi_harcama_icmali.pdf  : Üst birimden gelen, istenen tablo şablonunu içeren yazı
- ek_talimat_kdv_listesi.docx  : Firma bazında KDV listesi isteyen ek talimat (Word, tablolu)

Kullanım:  python scripts/ornek_senaryo_olustur.py
"""
from __future__ import annotations

import random
from pathlib import Path

import pandas as pd

KLASOR = Path(__file__).resolve().parent.parent / "ornek_veriler"
KLASOR.mkdir(exist_ok=True)
random.seed(2026)

BIRIMLER = pd.DataFrame({
    "Birim Kodu": ["B01", "B02", "B03", "B04", "B05"],
    "Birim Adı": ["Strateji Geliştirme Daire Bşk.", "Bilgi İşlem Daire Bşk.", "İdari ve Mali İşler Daire Bşk.",
                  "Personel Daire Bşk.", "Yapı İşleri Daire Bşk."],
    "Harcama Yetkilisi": ["Daire Başkanı"] * 5,
})
EKO = pd.DataFrame({
    "Ekonomik Kod": ["03.2.1", "03.2.2", "03.3.1", "03.5.1", "03.5.2", "03.7.1"],
    "Ekonomik Kod Adı": ["Kırtasiye Alımları", "Su ve Temizlik Malzemesi Alımları", "Yurtiçi Geçici Görev Yollukları",
                         "Haberleşme Giderleri", "Taşıma Giderleri", "Büro ve İşyeri Mal ve Malzeme Alımları"],
})
FIRMALAR = [("Ofis Kırtasiye Ltd. Şti.", "1234567890"), ("Temiz Hijyen A.Ş.", "2345678901"),
            ("Hızlı Kargo Taşımacılık", "3456789012"), ("Net İletişim Hizmetleri A.Ş.", "4567890123"),
            ("Büro Mobilya San. Tic.", "5678901234"), ("Yerel Bilgisayar Ltd.", None)]
ESLESTIRME = {"03.2.1": 0, "03.2.2": 1, "03.5.2": 2, "03.5.1": 3, "03.7.1": 4, "03.3.1": None}
ACIKLAMA = {"03.2.1": "Kırtasiye malzemesi alımı", "03.2.2": "Temizlik malzemesi alımı",
            "03.3.1": "Ankara geçici görev yolluğu", "03.5.1": "İnternet ve telefon faturası",
            "03.5.2": "Kargo gönderim bedeli", "03.7.1": "Büro malzemesi alımı"}


def ay_kayitlari(ay: int, adet: int, baslangic_no: int) -> pd.DataFrame:
    satirlar = []
    for i in range(adet):
        kod = random.choice(EKO["Ekonomik Kod"].tolist())
        firma_i = ESLESTIRME[kod]
        if kod == "03.7.1" and random.random() < 0.3:
            firma_i = 5  # VKN'si eksik firma
        firma, vkn = FIRMALAR[firma_i] if firma_i is not None else ("", None)
        tutar = round(random.choice([random.uniform(150, 2500), random.uniform(2500, 9000),
                                     random.uniform(10000, 48000)]), 2)
        oran = 0.0 if kod == "03.3.1" else (0.10 if kod == "03.2.2" else 0.20)
        satirlar.append({
            "Fiş No": f"2026/{baslangic_no + i:04d}",
            "Tarih": pd.Timestamp(2026, ay, random.randint(1, 28)),
            "Birim Kodu": random.choice(BIRIMLER["Birim Kodu"].tolist()),
            "Ekonomik Kod": kod,
            "Açıklama": ACIKLAMA[kod],
            "Firma": firma,
            "VKN": vkn,
            "Tutar (KDV Hariç)": tutar,
            "KDV Oranı": oran,
            "KDV Tutarı": round(tutar * oran, 2),
        })
    df = pd.DataFrame(satirlar).sort_values("Tarih").reset_index(drop=True)
    df["Genel Toplam"] = (df["Tutar (KDV Hariç)"] + df["KDV Tutarı"]).round(2)
    return df


def excel_olustur() -> Path:
    ekim, kasim = ay_kayitlari(10, 34, 1), ay_kayitlari(11, 38, 101)
    hedef = KLASOR / "harcama_kayitlari_2026.xlsx"
    with pd.ExcelWriter(hedef, engine="openpyxl") as y:
        for ad, df in (("Ekim", ekim), ("Kasım", kasim)):
            # Kurumlarda sık görüldüğü gibi üstte başlık satırları
            df.to_excel(y, sheet_name=ad, index=False, startrow=3)
            ws = y.sheets[ad]
            ws["A1"] = "ÖRNEK ÜNİVERSİTESİ REKTÖRLÜĞÜ"
            ws["A2"] = f"2026 Yılı {ad} Ayı Harcama Kayıtları"
            for hucre in ws["B"][4:]:
                hucre.number_format = "DD.MM.YYYY"
        BIRIMLER.to_excel(y, sheet_name="Birimler", index=False)
        EKO.to_excel(y, sheet_name="Ekonomik Kodlar", index=False)
    return hedef


def _font(pdf):
    from pathlib import Path as P
    for yol in (r"C:\Windows\Fonts\arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if P(yol).exists():
            pdf.add_font("TR", "", yol)
            kalin = yol.replace("arial.ttf", "arialbd.ttf")
            pdf.add_font("TR", "B", kalin if P(kalin).exists() else yol)
            return "TR"
    raise RuntimeError("Türkçe karakter destekli yazı tipi bulunamadı.")


def pdf_olustur() -> Path:
    from fpdf import FPDF

    pdf = FPDF()
    pdf.add_page()
    f = _font(pdf)
    pdf.set_font(f, "B", 11)
    pdf.cell(0, 6, "ÖRNEK BAKANLIĞI", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6, "Strateji Geliştirme Başkanlığı", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)
    pdf.set_font(f, "", 10)
    pdf.cell(0, 6, "Sayı : E-00000000-845-0001                                                    01.12.2026",
             new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6, "Konu : 2026 Yılı Ekim-Kasım Dönemi Harcama İcmali", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)
    pdf.cell(0, 6, "DAĞITIM YERLERİNE", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    govde = (
        "Kurumunuzun 2026 yılı Ekim ve Kasım aylarına ait mal ve hizmet alım giderlerinin izlenebilmesi amacıyla, "
        "aşağıdaki esaslara göre hazırlanacak icmal tablosunun Excel formatında Başkanlığımıza gönderilmesi "
        "gerekmektedir.\n\n"
        "1. Tablo, harcama birimi ve ekonomik kod bazında hazırlanacak; her satırda birimin adı ile ekonomik kodun "
        "adı açıkça yazılacaktır.\n"
        "2. Tutarlar KDV HARİÇ olarak, Ekim ve Kasım ayları ayrı sütunlarda gösterilecek, ayrıca iki ayın toplamı "
        "verilecektir.\n"
        "3. Tablo birim adına göre, aynı birim içinde ekonomik koda göre sıralanacak ve en altta genel toplam "
        "satırı yer alacaktır.\n"
        "4. Tek seferde 10.000 TL (KDV hariç) ve üzeri tutardaki harcamalar ayrı bir sayfada; fiş no, tarih, birim "
        "adı, firma ve tutar bilgileriyle tarihe göre sıralı olarak listelenecektir.\n"
        "5. Tablo sütunları aşağıdaki şablonda belirtilen sırada ve başlıklarla düzenlenecektir.\n\n"
        "Bilgilerinizi ve gereğini rica ederim."
    )
    pdf.multi_cell(0, 5.5, govde)
    pdf.ln(4)
    pdf.set_font(f, "B", 9)
    sablon = ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım", "Toplam"]
    genislik = [14, 46, 22, 50, 18, 18, 22]
    for baslik, g in zip(sablon, genislik):
        pdf.cell(g, 7, baslik, border=1, align="C")
    pdf.ln()
    pdf.set_font(f, "", 9)
    for ornek in (["1", "...", "...", "...", "...", "...", "..."], ["", "GENEL TOPLAM", "", "", "", "", ""]):
        for deger, g in zip(ornek, genislik):
            pdf.cell(g, 7, deger, border=1, align="C")
        pdf.ln()
    pdf.ln(8)
    pdf.cell(0, 6, "Strateji Geliştirme Başkanı (hayali)", align="R")
    hedef = KLASOR / "ust_yazi_harcama_icmali.pdf"
    pdf.output(str(hedef))
    return hedef


def word_olustur() -> Path:
    import docx

    d = docx.Document()
    d.add_heading("Ek Talimat – KDV Bildirim Listesi", level=1)
    d.add_paragraph(
        "İcmal tablosuna ek olarak, Ekim-Kasım döneminde işlem yapılan firmalar için KDV listesi hazırlanması "
        "gerekmektedir. Liste firma bazında olacak, KDV hariç tutar, KDV tutarı ve genel toplam sütunlarını "
        "içerecektir. Liste genel toplama göre büyükten küçüğe sıralanacaktır."
    )
    d.add_paragraph(
        "Vergi kimlik numarası (VKN) bulunmayan kayıtlar listeye alınmayacak, bunun yerine 'VKN Eksik' adlı ayrı bir "
        "sayfada fiş no, tarih, firma ve tutar bilgileriyle gösterilecektir."
    )
    d.add_paragraph("Liste aşağıdaki başlıklarla düzenlenecektir:")
    t = d.add_table(rows=2, cols=5)
    t.style = "Table Grid"
    for i, b in enumerate(["Firma Ünvanı", "VKN", "KDV Hariç Tutar", "KDV Tutarı", "Genel Toplam"]):
        t.rows[0].cells[i].text = b
        t.rows[1].cells[i].text = "..."
    hedef = KLASOR / "ek_talimat_kdv_listesi.docx"
    d.save(hedef)
    return hedef


if __name__ == "__main__":
    for yol in (excel_olustur(), pdf_olustur(), word_olustur()):
        print("Oluşturuldu:", yol)
