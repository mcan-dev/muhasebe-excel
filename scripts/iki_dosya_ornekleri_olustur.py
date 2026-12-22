"""İki dosyalı çalışma için hayali örnek klasörler ve beklenen sonuçlar (BEKLENEN_SONUCLAR.txt).

Kullanım: python scripts/iki_dosya_ornekleri_olustur.py <hedef klasör>
Beklenen rakamlar uygulamanın kodu kullanılmadan, burada ayrıca hesaplanır.
"""
from __future__ import annotations

import random
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent))
from kabul_verisi_olustur import docx_yaz, yazi_metni  # noqa: E402

GUN = date(2026, 11, 2)


def _tablo(yol: Path, sayfa: str, basliklar: list[str], satirlar: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sayfa
    ws.append(basliklar)
    for s in satirlar:
        ws.append(s)
    for c, b in enumerate(basliklar, 1):
        h = ws.cell(1, c)
        h.font, h.fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
        ws.column_dimensions[h.column_letter].width = max(14, len(b) + 6)
        for r in range(2, len(satirlar) + 2):
            v = ws.cell(r, c).value
            if hasattr(v, "year"):
                ws.cell(r, c).number_format = "DD.MM.YYYY"
            elif isinstance(v, float):
                ws.cell(r, c).number_format = "#,##0.00"
    wb.save(yol)


def _topla(satirlar, anahtar, tutarlar) -> dict:
    sonuc: dict = {}
    for s in satirlar:
        x = sonuc.setdefault(anahtar(s), [0] + [Decimal("0")] * len(tutarlar))
        x[0] += 1
        for i, t in enumerate(tutarlar, 1):
            x[i] += Decimal(str(s[t]))
    return sonuc


def firma(k: Path):
    adlar = {"Anka Elektronik": 6, "Bilge Yazılım": 4, "Kuzey Lojistik": 5}
    satirlar, n = [], 0
    for ad, adet in adlar.items():
        for i in range(adet):
            n += 1
            matrah = 1000.0 * n + 250
            satirlar.append([GUN + timedelta(days=n), f"FT-{n:03d}", ad, matrah, round(matrah * 0.2, 2)])
    _tablo(k / "faturalar.xlsx", "Faturalar", ["Tarih", "Fatura No", "Firma", "Matrah", "KDV"], satirlar)
    _tablo(k / "firma_ozeti.xlsx", "Özet", ["Firma", "Fatura Adedi", "Toplam Matrah", "Toplam KDV"], [])
    return _topla(satirlar, lambda s: s[2], (3, 4))


def ayni_ad(k: Path):
    kisiler = [("Mehmet Kaya", 1042, [900.0, 450.5, 1200.0]), ("Mehmet Kaya", 2087, [300.0, 775.25]),
               ("Elif Şahin", 1190, [640.0, 80.0]), ("ELİF  ŞAHİN", 1190, [1500.0])]
    satirlar = [[GUN, ad, sicil, t] for ad, sicil, ts in kisiler for t in ts]
    random.Random(3).shuffle(satirlar)
    for i, s in enumerate(satirlar):
        s[0] = GUN + timedelta(days=i)
    _tablo(k / "avanslar.xlsx", "Avanslar", ["Tarih", "Ad Soyad", "Sicil No", "Tutar"], satirlar)
    Workbook().save(k / "personel_ozeti.xlsx")
    return _topla(satirlar, lambda s: f"{'Mehmet Kaya' if 'Mehmet' in s[1] else 'Elif Şahin'} (sicil {s[2]})", (3,))


def kalabalik(k: Path):
    r = random.Random(7)
    adlar = ["Ali", "Zeynep", "Can", "Derya", "Emre"]
    soyadlar = ["Aydın", "Çelik", "Öztürk", "Şen"]
    satirlar = [[GUN + timedelta(days=i % 45), *(r.choice(adlar), r.choice(soyadlar)),
                 r.choice(["Yolluk", "Avans", "Fazla Mesai"]), round(r.uniform(50, 5000), 2)] for i in range(300)]
    _tablo(k / "odemeler.xlsx", "Ödemeler", ["Tarih", "Adı", "Soyadı", "Ödeme Türü", "Tutar"], satirlar)
    Workbook().save(k / "kisi_toplamlari.xlsx")
    return _topla(satirlar, lambda s: f"{s[1]} {s[2]}", (4,))


def yazili(k: Path):
    kisiler = {"Hasan Koç": [1100.0, 950.0, 400.0, 725.5], "Selin Arslan": [2300.0, 610.0], "Murat Doğan": [500.0, 500.0, 875.0]}
    satirlar = [[GUN, f"G-{100 + n}", ad, t] for n, (ad, t) in enumerate((a, t) for a, ts in kisiler.items() for t in ts)]
    tekrar = list(satirlar[1])
    _tablo(k / "gorevler.xlsx", "Görevler", ["Tarih", "Belge No", "Ad Soyad", "Tutar"], satirlar + [tekrar])
    Workbook().save(k / "bakanliga_gidecek.xlsx")
    docx_yaz(yazi_metni([
        "Görev listesinde birden fazla kez yer alan mükerrer belgeler silinecektir.",
        "Kişiler teke indirilerek her kişi için işlem sayısı ve toplam tutar bakanliga_gidecek.xlsx dosyasına "
        "yazılacaktır."], son_tarih="15.01.2027", sayi="E-12345678-845.01-2026/1301",
        konu="Görev Ödemelerinin Kişi Bazında Bildirilmesi"), k / "gelen_yazi.docx")
    return _topla(satirlar, lambda s: s[2], (3,))


KISILER = {"Ahmet Yılmaz": 10, "Ayşe Demir": 7, "Fatma Çelik": 12, "Mustafa Öztürk": 3, "Zeynep Aksoy": 9,
           "Hüseyin Kurt": 1, "Emine Güneş": 15, "İbrahim Şimşek": 5, "Işıl Polat": 8, "Osman Ünal": 4}
ISLEM_ISTEGI = "islemler.xlsx dosyasındaki kişileri teke indir, işlemlerini toplayıp ozet.xlsx dosyasına yaz"


def _karisik(tohum: int, kisiler: dict[str, int]) -> tuple[random.Random, list[str]]:
    r = random.Random(tohum)
    adlar = [ad for ad, n in kisiler.items() for _ in range(n)]
    r.shuffle(adlar)
    return r, adlar


def islemler_on_kisi(k: Path):
    r, adlar = _karisik(11, KISILER)
    satirlar = [[GUN + timedelta(days=i // 2), ad, r.choice(["Yolluk", "Avans", "Fazla Mesai", "Ek Ders"]),
                 round(r.uniform(100, 6000), 2)] for i, ad in enumerate(adlar)]
    _tablo(k / "islemler.xlsx", "İşlemler", ["Tarih", "Ad Soyad", "İşlem Türü", "Tutar"], satirlar)
    Workbook().save(k / "ozet.xlsx")
    return _topla(satirlar, lambda s: s[1], (3,))


def islemler_kesintili(k: Path):
    r, adlar = _karisik(12, dict(list(KISILER.items())[:6]))
    birim = dict(zip(KISILER, ["Bilgi İşlem", "Personel", "Satın Alma", "Bilgi İşlem", "Strateji", "Personel"]))
    satirlar = []
    for i, ad in enumerate(adlar):
        brut = round(r.uniform(500, 8000), 2)
        kesinti = round(brut * r.choice([0.1, 0.15, 0.2]), 2)
        satirlar.append([f"FIS-{i + 1:03d}", GUN + timedelta(days=i), ad, birim[ad],
                         r.choice(["Yolluk", "Fazla Mesai", "Ek Ders"]), brut, kesinti, round(brut - kesinti, 2)])
    _tablo(k / "islemler.xlsx", "İşlemler",
           ["Fiş No", "Tarih", "Ad Soyad", "Birim", "İşlem Türü", "Brüt Tutar", "Kesinti", "Net Tutar"], satirlar)
    Workbook().save(k / "ozet.xlsx")
    return _topla(satirlar, lambda s: s[2], (5, 6, 7))


def islemler_duzensiz(k: Path):
    yazimlar = {"Ahmet Yılmaz": ["Ahmet Yılmaz", "AHMET YILMAZ", "ahmet  yılmaz "], "Işıl Polat": ["Işıl Polat", "IŞIL POLAT"],
                "İbrahim Şimşek": ["İbrahim Şimşek", "İBRAHİM ŞİMŞEK", " İbrahim Şimşek"]}
    r, adlar = _karisik(13, {"Ahmet Yılmaz": 8, "Işıl Polat": 6, "İbrahim Şimşek": 7})
    satirlar = [[GUN + timedelta(days=i), ad, "Avans", round(r.uniform(100, 3000), 2)] for i, ad in enumerate(adlar)]
    beklenen = _topla(satirlar, lambda s: s[1], (3,))
    yazilan = [[t, yazimlar[ad][i % len(yazimlar[ad])], tur, _tr(tutar) if i % 5 == 2 else tutar]
               for i, (t, ad, tur, tutar) in enumerate(satirlar)]
    _tablo(k / "islemler.xlsx", "İşlemler", ["Tarih", "Ad Soyad", "İşlem Türü", "Tutar"], yazilan)
    Workbook().save(k / "ozet.xlsx")
    return beklenen


ORNEKLER = [
    ("1_firma_bazinda", firma, "faturalar.xlsx dosyasındaki firmaları teke indir, toplamlarını firma_ozeti.xlsx dosyasına yaz",
     "firma_ozeti.xlsx dosyasında başlıklar hazır; altları doldurulur.", ("fatura", "Matrah", "KDV")),
    ("2_ayni_adli_kisiler", ayni_ad, "avanslar.xlsx dosyasındaki kişileri teke indir, toplamlarını personel_ozeti.xlsx dosyasına yaz",
     "İki ayrı Mehmet Kaya var (sicilleri farklı): ayrı kalmalı. 'ELİF  ŞAHİN' ile 'Elif Şahin' aynı kişi: birleşmeli.",
     ("işlem", "Tutar")),
    ("3_kalabalik_liste", kalabalik, "odemeler.xlsx dosyasındaki kişileri teke indir, toplamlarını kisi_toplamlari.xlsx dosyasına yaz",
     "300 satır; ad ve soyad ayrı sütunlarda. Aynı ada sahip farklı soyadlar karışmamalı.", ("işlem", "Tutar")),
    ("4_yaziyla", yazili, "gorevler.xlsx dosyasını gelen_yazi.docx yazısına göre güncelle",
     "İşi yazı istiyor: önce mükerrer belge silinir, sonra kişiler ikinci dosyaya yazılır. Onayla'ya bir kez basın.",
     ("işlem", "Tutar")),
    ("5_islemler_on_kisi", islemler_on_kisi, ISLEM_ISTEGI,
     "islemler.xlsx: 10 kişi, 74 karışık sıralı satır. ozet.xlsx dosyasında 10 satır olmalı.", ("işlem", "Tutar")),
    ("6_islemler_kesintili", islemler_kesintili, ISLEM_ISTEGI,
     "islemler.xlsx: fiş no, birim, brüt, kesinti ve net sütunları var. Üç tutar da ayrı ayrı toplanmalı.",
     ("işlem", "Brüt", "Kesinti", "Net")),
    ("7_islemler_duzensiz", islemler_duzensiz, ISLEM_ISTEGI,
     "islemler.xlsx: adlar farklı yazılmış (AHMET YILMAZ / ahmet  yılmaz), bazı tutarlar metin ('1.250,50'). "
     "Yine de 3 kişi çıkmalı.", ("işlem", "Tutar")),
]


def _tr(d) -> str:
    return f"{d:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def olustur(hedef: Path) -> dict[str, dict]:
    metin = ["İKİ EXCEL ÖRNEKLERİ - BEKLENEN SONUÇLAR (bütün veriler hayalidir)",
             "Her örnek için uygulamada o örneğin kendi klasörünü seçin.", ""]
    sonuc = {}
    for ad, uret, istek, aciklama, birim in ORNEKLER:
        k = hedef / ad
        k.mkdir(parents=True, exist_ok=True)
        beklenen = sonuc[ad] = uret(k)
        toplam = [sum(v[i] for v in beklenen.values()) for i in range(len(birim))]
        metin += [f"=== {ad} ===", aciklama, f"Yazın: {istek}", ""]
        for kim, v in [*sorted(beklenen.items()), ("GENEL TOPLAM", toplam)]:
            metin.append(f"  {kim}: {v[0]} {birim[0]}, " + ", ".join(f"{b} {_tr(x)}" for b, x in zip(birim[1:], v[1:])))
        metin.append("")
    (hedef / "BEKLENEN_SONUCLAR.txt").write_text("\n".join(metin), encoding="utf-8-sig")
    return sonuc


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Kullanım: python scripts/iki_dosya_ornekleri_olustur.py <hedef klasör>")
    olustur(Path(sys.argv[1]))
