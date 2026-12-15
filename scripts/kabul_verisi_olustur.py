"""Kabul testleri için hayali test verisi üretir (tests/kabul/veri/).

- giderler_2026.xlsx       : "Giderler" (1. satır başlık, 2. boş, 3. sütun adları, veri 4. satırdan; KDV ve Toplam
                             formüllü; F-004 matrahı METİN) ve "Özet" (SUMIFS) sayfaları
- talimat_yazisi.docx/.pdf : 6 maddelik bakanlık yazısı, son tarih 18.12.2026
- talimat_yazisi_taranmis.pdf : aynı yazının resim olarak taranmış hali (metin katmanı yok)
- ikinci_set.xlsx + ikinci_set_yazisi.docx : sütun adları/sırası, kodlar ve oranları farklı ikinci veri seti
- buyuk_5000.xlsx          : 5.000 satırlık performans dosyası

Kullanım: python scripts/kabul_verisi_olustur.py
"""
from __future__ import annotations

import io
import random
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

KLASOR = Path(__file__).resolve().parent.parent / "tests" / "kabul" / "veri"

GIDERLER = [
    ("05.01.2026", "F-001", "Anka Elektronik", "SSB-01", "Malzeme", 120000, 0.20),
    ("12.01.2026", "F-002", "Toros Metal", "SSB-01", "Malzeme", 85000, 0.20),
    ("20.01.2026", "F-003", "Bilge Yazılım", "SSB-02", "Hizmet", 240000, 0.20),
    ("28.01.2026", "F-004", "Anka Elektronik", "SSB-01", "Malzeme", "45.500,50", 0.20),
    ("03.02.2026", "F-005", "Ege Danışmanlık", "SSB-02", "Danışmanlık", 60000, 0.20),
    ("12.01.2026", "F-002", "Toros Metal", "SSB-01", "Malzeme", 85000, 0.20),
    ("10.02.2026", "F-006", "Toros Metal", "SSB-02", "Malzeme", 150000, 0.20),
    ("14.02.2026", "F-007", "Ege Danışmanlık", "SSB-01", "Seyahat", 18000, 0.10),
    ("20.02.2026", "F-008", "Kuzey Lojistik", "GENEL", "Nakliye", 32000, 0.20),
    ("25.02.2026", "F-009", "Bilge Yazılım", "SSB-01", "Hizmet", 95000, 0.20),
    ("02.03.2026", "F-010", "Kuzey Lojistik", "SSB-02", "Nakliye", 27500, 0.20),
    ("31.03.2026", "F-011", "Personel Bordro", "SSB-01", "Personel", 310000, 0),
    ("31.03.2026", "F-012", "Personel Bordro", "SSB-02", "Personel", 280000, 0),
    ("05.03.2026", "F-013", "Lezzet Lokantası", "SSB-01", "Temsil Ağırlama", 22000, 0.10),
]

INCE = Side(style="thin", color="999999")
KENAR = Border(left=INCE, right=INCE, top=INCE, bottom=INCE)
BASLIK_DOLGU = PatternFill("solid", fgColor="1F4E78")


def _tarih(metin: str) -> date:
    g, a, y = map(int, metin.split("."))
    return date(y, a, g)


def giderler_kitabi(satirlar, sayfa_adi="Giderler", baslik="SSB PROJELERİ 2026 YILI GİDER LİSTESİ",
                    sutunlar=None, sira=None, bos_satir_sayisi=1, ozet=True, kodlar=("SSB-01", "SSB-02", "GENEL"),
                    yuzde_kdv=False) -> Workbook:
    """Genel amaçlı gider kitabı üretici. `sira` veri alanlarının sütun sırasıdır."""
    alanlar = ["tarih", "fatura", "tedarikci", "proje", "tur", "matrah", "oran"]
    sutunlar = sutunlar or {"tarih": "Tarih", "fatura": "Fatura No", "tedarikci": "Tedarikçi",
                            "proje": "Proje Kodu", "tur": "Gider Türü", "matrah": "Matrah", "oran": "KDV Oranı",
                            "kdv": "KDV", "toplam": "Toplam"}
    sira = sira or alanlar
    wb = Workbook()
    ws = wb.active
    ws.title = sayfa_adi
    toplam_sutun = len(sira) + 2
    ws.cell(1, 1, baslik).font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=toplam_sutun)
    ws.cell(1, 1).alignment = Alignment(horizontal="center")
    baslik_satiri = 2 + bos_satir_sayisi
    harf = {alan: get_column_letter(i + 1) for i, alan in enumerate(sira)}
    harf["kdv"] = get_column_letter(len(sira) + 1)
    harf["toplam"] = get_column_letter(len(sira) + 2)
    for i, alan in enumerate(sira + ["kdv", "toplam"], start=1):
        h = ws.cell(baslik_satiri, i, sutunlar[alan])
        h.font = Font(bold=True, color="FFFFFF")
        h.fill = BASLIK_DOLGU
        h.border = KENAR
        h.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = 16
    for r, kayit in enumerate(satirlar, start=baslik_satiri + 1):
        deger = dict(zip(alanlar, kayit))
        for alan in sira:
            v = deger[alan]
            hucre = ws.cell(r, sira.index(alan) + 1)
            if alan == "tarih":
                hucre.value = _tarih(v)
                hucre.number_format = "DD.MM.YYYY"
            elif alan == "matrah":
                hucre.value = v  # metin olarak verilen tutar METİN kalır (test: metin tutarı tanıma)
                hucre.number_format = "#,##0.00"
            elif alan == "oran":
                hucre.value = v * 100 if yuzde_kdv else v
                hucre.number_format = "0" if yuzde_kdv else "0%"
            else:
                hucre.value = v
            hucre.border = KENAR
        m, o = f"{harf['matrah']}{r}", f"{harf['oran']}{r}"
        kdv = ws[f"{harf['kdv']}{r}"]
        kdv.value = f"={m}*{o}/100" if yuzde_kdv else f"={m}*{o}"
        kdv.number_format = "#,##0.00"
        kdv.border = KENAR
        top = ws[f"{harf['toplam']}{r}"]
        top.value = f"={m}+{harf['kdv']}{r}"
        top.number_format = "#,##0.00"
        top.border = KENAR
    ws.freeze_panes = ws.cell(baslik_satiri + 1, 1)
    if ozet:
        oz = wb.create_sheet("Özet")
        oz["A1"], oz["B1"], oz["C1"] = "Proje", "Matrah Toplamı", "KDV Toplamı"
        for h in ("A1", "B1", "C1"):
            oz[h].font = Font(bold=True)
        son = baslik_satiri + 500
        for i, kod in enumerate(kodlar, start=2):
            oz[f"A{i}"] = kod
            for sutun, alan in (("B", "matrah"), ("C", "kdv")):
                oz[f"{sutun}{i}"] = (f"=SUMIFS('{sayfa_adi}'!${harf[alan]}${baslik_satiri + 1}:${harf[alan]}${son},"
                                     f"'{sayfa_adi}'!${harf['proje']}${baslik_satiri + 1}:${harf['proje']}${son},A{i})")
                oz[f"{sutun}{i}"].number_format = "#,##0.00"
        oz.column_dimensions["A"].width = 14
        oz.column_dimensions["B"].width = 18
        oz.column_dimensions["C"].width = 18
    return wb


YAZI_MADDELERI = [
    "Mükerrer faturalar listeden çıkarılacaktır.",
    "Temsil-ağırlama giderleri gerekçesiyle birlikte \"Kabul Edilmeyen\" sayfasına taşınacaktır.",
    "GENEL olarak kodlanan giderler, SSB-01 ve SSB-02 projelerine Personel gider tutarları oranında "
    "dağıtılacaktır.",
    "Proje ve gider türü bazında KDV hariç tutarlar üzerinden icmal tablosu hazırlanacaktır.",
    "Hizmet ve Danışmanlık alımlarında KDV tutarının 9/10'u oranında tevkifat hesaplanacaktır.",
    "Toplam gider tutarına %6 genel yönetim gideri, bulunan tutara da %10 kâr eklenerek proje bazında "
    "hakediş tutarı bulunacaktır.",
]


def yazi_metni(maddeler=YAZI_MADDELERI, son_tarih="18.12.2026", sayi="E-12345678-845.01-2026/1187",
               konu="2026 Yılı Proje Giderlerinin Düzenlenmesi") -> list[str]:
    return [
        "T.C.",
        "MİLLİ SAVUNMA BAKANLIĞI",
        "Savunma Sanayii Projeleri Daire Başkanlığı",
        "",
        f"Sayı : {sayi}",
        f"Konu : {konu}",
        "",
        "İLGİLİ BİRİMLERE",
        "",
        "Bakanlığımızca yürütülen projelere ilişkin 2026 yılı gider kayıtlarının incelenmesi sonucunda, ekli "
        "listenin aşağıdaki esaslara göre düzenlenmesine ihtiyaç duyulmuştur:",
        "",
        *[f"{i}) {m}" for i, m in enumerate(maddeler, start=1)],
        "",
        f"Düzenlenen listenin en geç {son_tarih} tarihine kadar Bakanlığımıza gönderilmesi hususunda "
        "bilgilerinizi ve gereğini rica ederim.",
        "",
        "Daire Başkanı",
    ]


def docx_yaz(satirlar: list[str], yol: Path) -> None:
    import docx

    d = docx.Document()
    for s in satirlar:
        d.add_paragraph(s)
    d.save(yol)


def pdf_yaz(satirlar: list[str], yol: Path) -> None:
    from fpdf import FPDF

    pdf = FPDF()
    pdf.add_page()
    pdf.add_font("Arial", "", r"C:\Windows\Fonts\arial.ttf")
    pdf.set_font("Arial", size=11)
    for s in satirlar:
        if s:
            pdf.multi_cell(0, 6, s, new_x="LMARGIN", new_y="NEXT")
        else:
            pdf.ln(4)
    pdf.output(str(yol))


def taranmis_pdf_yaz(metin_pdf: Path, yol: Path) -> None:
    """Metin PDF'ini resme çevirip metin katmanı olmayan (taranmış gibi) bir PDF üretir."""
    import pdfplumber
    from PIL import Image, ImageFilter

    resimler = []
    with pdfplumber.open(metin_pdf) as pdf:
        for sayfa in pdf.pages:
            r = sayfa.to_image(resolution=200).original.convert("L")
            r = r.rotate(0.4, fillcolor=255, expand=False).filter(ImageFilter.GaussianBlur(0.4))
            resimler.append(r.convert("RGB"))
    resimler[0].save(yol, "PDF", resolution=200, save_all=True, append_images=resimler[1:])


IKINCI_SET = [
    # (tarih, belge no, firma, proje, masraf tipi, tutar, kdv oranı)
    ("03.04.2026", "BN-1001", "Marmara Kablo", "ASL-10", "Malzeme", 64000, 0.20),
    ("07.04.2026", "BN-1002", "Delta Yazılım", "ASL-20", "Hizmet", 150000, 0.20),
    ("07.04.2026", "BN-1002", "Delta Yazılım", "ASL-20", "Hizmet", 150000, 0.20),
    ("10.04.2026", "BN-1003", "Ufuk Danışmanlık", "ASL-10", "Danışmanlık", 42000, 0.20),
    ("15.04.2026", "BN-1004", "Hızlı Taşıma", "GENEL", "Nakliye", 18500, 0.20),
    ("18.04.2026", "BN-1005", "Marmara Kablo", "ASL-20", "Malzeme", "33.750,25", 0.20),
    ("22.04.2026", "BN-1006", "Saray Restoran", "ASL-20", "Temsil Ağırlama", 9600, 0.10),
    ("25.04.2026", "BN-1007", "Delta Yazılım", "ASL-10", "Hizmet", 72000, 0.20),
    ("30.04.2026", "BN-1008", "Maaş Ödemesi", "ASL-10", "Personel", 205000, 0),
    ("30.04.2026", "BN-1009", "Maaş Ödemesi", "ASL-20", "Personel", 245000, 0),
    ("05.05.2026", "BN-1010", "Hızlı Taşıma", "GENEL", "Nakliye", 11000, 0.20),
    ("08.05.2026", "BN-1011", "Kent Otel", "ASL-10", "Seyahat", 14500, 0.10),
]
IKINCI_SUTUNLAR = {"tarih": "İşlem Tarihi", "fatura": "Belge No", "tedarikci": "Firma Adı", "proje": "Proje",
                   "tur": "Masraf Tipi", "matrah": "Tutar (KDV Hariç)", "oran": "KDV %", "kdv": "KDV Tutarı",
                   "toplam": "Genel Toplam"}
IKINCI_SIRA = ["fatura", "tedarikci", "tarih", "proje", "tur", "oran", "matrah"]
IKINCI_MADDELER = [
    "Listede birden fazla kez yer alan mükerrer belgeler silinecektir.",
    "Temsil ve ağırlama masrafları gerekçesi yazılarak \"Kabul Edilmeyen\" sayfasına aktarılacaktır.",
    "GENEL koduyla izlenen masraflar ASL-10 ve ASL-20 projelerine personel masrafları oranında "
    "paylaştırılacaktır.",
    "Proje ve masraf tipi kırılımında KDV hariç icmal hazırlanacaktır.",
    "Hizmet ve danışmanlık alımlarında KDV'nin 7/10'u tevkifat olarak hesaplanacaktır.",
    "Toplam masrafa %5 genel yönetim gideri, çıkan tutara %12 kâr eklenerek proje bazında hakediş "
    "hesaplanacaktır.",
]


def buyuk_kitap(n: int = 5000) -> Workbook:
    rnd = random.Random(42)
    firmalar = ["Anka Elektronik", "Toros Metal", "Bilge Yazılım", "Ege Danışmanlık", "Kuzey Lojistik"]
    turler = ["Malzeme", "Hizmet", "Danışmanlık", "Nakliye", "Seyahat"]
    satirlar = []
    for i in range(n):
        g = date(2026, 1, 1).toordinal() + rnd.randint(0, 330)
        t = date.fromordinal(g)
        satirlar.append((t.strftime("%d.%m.%Y"), f"F-{i + 1:05d}", rnd.choice(firmalar),
                         rnd.choice(["SSB-01", "SSB-02", "GENEL"]), rnd.choice(turler),
                         round(rnd.uniform(500, 250000), 2), rnd.choice([0.20, 0.10])))
    for i in range(0, n, 250):  # bilinen 20 mükerrer satır
        satirlar.append(satirlar[i])
    return giderler_kitabi(satirlar, ozet=False)


def main() -> None:
    KLASOR.mkdir(parents=True, exist_ok=True)
    giderler_kitabi(GIDERLER).save(KLASOR / "giderler_2026.xlsx")
    satirlar = yazi_metni()
    docx_yaz(satirlar, KLASOR / "talimat_yazisi.docx")
    pdf_yaz(satirlar, KLASOR / "talimat_yazisi.pdf")
    taranmis_pdf_yaz(KLASOR / "talimat_yazisi.pdf", KLASOR / "talimat_yazisi_taranmis.pdf")
    giderler_kitabi(IKINCI_SET, sayfa_adi="Masraf Listesi", baslik="ASELSAN PROJE MASRAFLARI - NİSAN/MAYIS",
                    sutunlar=IKINCI_SUTUNLAR, sira=IKINCI_SIRA, bos_satir_sayisi=2, ozet=True,
                    kodlar=("ASL-10", "ASL-20", "GENEL"), yuzde_kdv=True).save(KLASOR / "ikinci_set.xlsx")
    docx_yaz(yazi_metni(IKINCI_MADDELER, son_tarih="29.05.2026", konu="Proje Masraflarının Düzenlenmesi"),
             KLASOR / "ikinci_set_yazisi.docx")
    buyuk_kitap().save(KLASOR / "buyuk_5000.xlsx")
    print("Üretildi:", ", ".join(sorted(p.name for p in KLASOR.iterdir())))


if __name__ == "__main__":
    main()
