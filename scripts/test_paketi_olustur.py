"""Elle test için hayali (sahte) dosyalardan oluşan test paketi üretir: ornek_veriler/test_paketi/

Her senaryo ayrı klasördedir; TEST_REHBERI.md ne yükleneceğini, ne yazılacağını ve beklenen sonuçları anlatır.
Beklenen rakamlar bu betikte hesaplanır (elle yazılmaz).

Kullanım: python scripts/test_paketi_olustur.py
"""
from __future__ import annotations

import io
import shutil
import sys
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

KOK = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(KOK / "scripts"))
import kabul_verisi_olustur as k  # noqa: E402

PAKET = KOK / "ornek_veriler" / "test_paketi"


def para(x) -> Decimal:
    return Decimal(str(x)).quantize(Decimal("0.01"), ROUND_HALF_UP)


def tr(x) -> str:
    return f"{para(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def tutar(v) -> Decimal:
    return Decimal(v.replace(".", "").replace(",", ".")) if isinstance(v, str) else Decimal(str(v))


# --------------------------------------------------------------------------- #
# Beklenen sonuçlar (bağımsız, basit hesap)
# --------------------------------------------------------------------------- #
def beklenen(satirlar, projeler, tevkifat_orani: Decimal, gy: Decimal, kar: Decimal) -> dict:
    gorulen, temiz, mukerrer = set(), [], []
    for s in satirlar:
        if s in gorulen:
            mukerrer.append(s[1])
            continue
        gorulen.add(s)
        temiz.append(dict(no=s[1], proje=s[3], tur=s[4], tutar=tutar(s[5]), oran=Decimal(str(s[6])), tarih=s[0]))
    kabul_edilmeyen = [s["no"] for s in temiz if s["tur"] == "Temsil Ağırlama"]
    temiz = [s for s in temiz if s["tur"] != "Temsil Ağırlama"]
    personel = {p: sum(s["tutar"] for s in temiz if s["proje"] == p and s["tur"] == "Personel") for p in projeler}
    oncesi = {p: sum(s["tutar"] for s in temiz if s["proje"] == p) for p in projeler}
    genel = sum(s["tutar"] for s in temiz if s["proje"] == "GENEL")
    pay = {p: para(genel * personel[p] / sum(personel.values())) for p in projeler}
    pay[projeler[-1]] = para(genel) - sum(pay[p] for p in projeler[:-1])
    sonrasi = {p: para(oncesi[p] + pay[p]) for p in projeler}
    tevkifat = {s["no"]: para(s["tutar"] * s["oran"] * tevkifat_orani) for s in temiz
                if s["tur"] in ("Hizmet", "Danışmanlık")}
    hakedis = {}
    for p in projeler:
        g = para(sonrasi[p] * gy)
        ara = sonrasi[p] + g
        kr = para(ara * kar)
        hakedis[p] = (g, kr, para(ara + kr))
    return dict(mukerrer=mukerrer, kalan=len(temiz) + len(kabul_edilmeyen), kabul_edilmeyen=kabul_edilmeyen,
                oncesi=oncesi, pay=pay, sonrasi=sonrasi, tevkifat=tevkifat, hakedis=hakedis, genel=genel)


def aylik_toplamlar(satirlar) -> dict[str, Decimal]:
    aylar = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım",
             "Aralık"]
    toplam = defaultdict(Decimal)
    for s in satirlar:
        g, a, y = map(int, s[0].split("."))
        toplam[f"{aylar[a - 1]} {y}"] += tutar(s[5])
    return dict(toplam)


# --------------------------------------------------------------------------- #
# Ek dosyalar
# --------------------------------------------------------------------------- #
def yazi_fotografi(pdf_yolu: Path, hedef: Path) -> None:
    """Yazının telefonla çekilmiş gibi fotoğrafı (hafif eğik, gri ton)."""
    import pdfplumber
    from PIL import Image, ImageFilter

    with pdfplumber.open(pdf_yolu) as pdf:
        r = pdf.pages[0].to_image(resolution=170).original.convert("L")
    r = r.rotate(1.2, fillcolor=235, expand=True).filter(ImageFilter.GaussianBlur(0.5))
    arka = Image.new("L", (r.width + 60, r.height + 60), 200)
    arka.paste(r, (30, 30))
    arka.convert("RGB").save(hedef, "JPEG", quality=85)


MUTABAKAT_MUHASEBE = [  # Fatura No, Tarih, Tedarikçi, Tutar (KDV dahil ödenecek)
    ("F-001", "05.01.2026", "Anka Elektronik", 144000),
    ("F-002", "12.01.2026", "Toros Metal", 102000),
    ("F-003", "20.01.2026", "Bilge Yazılım", 288000),
    ("F-005", "03.02.2026", "Ege Danışmanlık", 72000),
    ("F-006", "10.02.2026", "Toros Metal", 180000),
    ("F-007", "14.02.2026", "Ege Danışmanlık", 19800),
    ("F-009", "25.02.2026", "Bilge Yazılım", 114000),
    ("F-010", "02.03.2026", "Kuzey Lojistik", 33000),
]
MUTABAKAT_BANKA = [  # Belge No, İşlem Tarihi, Karşı Taraf, Tutar — 3 bilinçli fark
    ("F-001", "06.01.2026", "ANKA ELEKTRONIK A.S.", 144000),
    ("F-002", "13.01.2026", "TOROS METAL LTD", 102000),
    ("F-003", "21.01.2026", "BILGE YAZILIM", 287000),       # 1.000 TL eksik ödenmiş
    ("F-005", "04.02.2026", "EGE DANISMANLIK", 72000),
    ("F-006", "11.02.2026", "TOROS METAL LTD", 180000),
    # F-007 bankada yok (henüz ödenmemiş)
    ("F-009", "26.02.2026", "BILGE YAZILIM", 114000),
    ("F-010", "03.03.2026", "KUZEY LOJISTIK", 33000),
    ("F-099", "31.03.2026", "BANKA MASRAFI", 150),          # yalnızca bankada
]


def mutabakat_kitabi() -> Workbook:
    wb = Workbook()
    for ad, satirlar, basliklar in [
        ("Muhasebe Kayıtları", MUTABAKAT_MUHASEBE, ["Fatura No", "Tarih", "Tedarikçi", "Tutar"]),
        ("Banka Ekstresi", MUTABAKAT_BANKA, ["Belge No", "İşlem Tarihi", "Karşı Taraf", "Tutar"]),
    ]:
        ws = wb.active if wb.active.title == "Sheet" else wb.create_sheet()
        ws.title = ad
        ws.append(basliklar)
        for h in ws[1]:
            h.font = Font(bold=True, color="FFFFFF")
            h.fill = PatternFill("solid", fgColor="1F4E78")
        for s in satirlar:
            ws.append([s[0], k._tarih(s[1]), s[2], s[3]])
        for satir in ws.iter_rows(min_row=2):
            satir[1].number_format = "DD.MM.YYYY"
            satir[3].number_format = "#,##0.00"
        for harf, gen in zip("ABCD", (12, 14, 26, 16)):
            ws.column_dimensions[harf].width = gen
    return wb


# --------------------------------------------------------------------------- #
def main() -> None:
    if PAKET.exists():
        shutil.rmtree(PAKET)
    s1, s2, s3, s4 = (PAKET / d for d in ("1_bakanlik_yazisi", "2_farkli_sutunlar", "3_banka_mutabakati",
                                          "4_buyuk_dosya"))
    for d in (s1, s2, s3, s4):
        d.mkdir(parents=True)

    # Senaryo 1: ana senaryo, yazının 4 farklı hali
    k.giderler_kitabi(k.GIDERLER).save(s1 / "giderler_2026.xlsx")
    yazi = k.yazi_metni()
    k.docx_yaz(yazi, s1 / "bakanlik_yazisi.docx")
    k.pdf_yaz(yazi, s1 / "bakanlik_yazisi.pdf")
    k.taranmis_pdf_yaz(s1 / "bakanlik_yazisi.pdf", s1 / "bakanlik_yazisi_taranmis.pdf")
    yazi_fotografi(s1 / "bakanlik_yazisi.pdf", s1 / "bakanlik_yazisi_foto.jpg")

    # Senaryo 2: sütun adları/sırası, kodlar ve oranlar farklı
    k.giderler_kitabi(k.IKINCI_SET, sayfa_adi="Masraf Listesi", baslik="ASELSAN PROJE MASRAFLARI - NİSAN/MAYIS",
                      sutunlar=k.IKINCI_SUTUNLAR, sira=k.IKINCI_SIRA, bos_satir_sayisi=2, ozet=True,
                      kodlar=("ASL-10", "ASL-20", "GENEL"), yuzde_kdv=True).save(s2 / "masraflar_nisan_mayis.xlsx")
    k.docx_yaz(k.yazi_metni(k.IKINCI_MADDELER, son_tarih="29.05.2026", konu="Proje Masraflarının Düzenlenmesi"),
               s2 / "talimat_yazisi.docx")

    # Senaryo 3: banka mutabakatı
    mutabakat_kitabi().save(s3 / "mutabakat_ocak_mart.xlsx")

    # Senaryo 4: büyük dosya
    k.buyuk_kitap().save(s4 / "giderler_5000_satir.xlsx")

    (PAKET / "TEST_REHBERI.md").write_text(rehber(), encoding="utf-8")
    print("Üretildi:")
    for p in sorted(PAKET.rglob("*")):
        if p.is_file():
            print(" ", p.relative_to(PAKET))


def rehber() -> str:
    b1 = beklenen(k.GIDERLER, ["SSB-01", "SSB-02"], Decimal("0.9"), Decimal("0.06"), Decimal("0.10"))
    b2 = beklenen(k.IKINCI_SET, ["ASL-10", "ASL-20"], Decimal("0.7"), Decimal("0.05"), Decimal("0.12"))
    aylar = aylik_toplamlar(k.GIDERLER)

    def dagitim(b, projeler):
        return "\n".join(f"  - {p}: önce **{tr(b['oncesi'][p])}** + pay **{tr(b['pay'][p])}** = **{tr(b['sonrasi'][p])}**"
                         for p in projeler)

    def tevkifat(b):
        return ", ".join(f"{no} **{tr(v)}**" for no, v in b["tevkifat"].items()) + \
            f" → toplam **{tr(sum(b['tevkifat'].values()))}**; diğer satırlar 0"

    def hakedis(b, projeler):
        satirlar = [f"  - {p}: genel yönetim {tr(b['hakedis'][p][0])}, kâr {tr(b['hakedis'][p][1])} → "
                    f"**{tr(b['hakedis'][p][2])}**" for p in projeler]
        return "\n".join(satirlar) + f"\n  - Toplam: **{tr(sum(v[2] for v in b['hakedis'].values()))}**"

    return f"""# Muhasebe Asistanı – Elle Test Rehberi

Bu klasördeki tüm dosyalar **hayalidir**; gerçek kurum, kişi veya tutar içermez. Uygulamayı açın
(http://localhost:8599), her senaryoya **🧹 Yeni iş başlat** ile temiz başlayın.

Dosyaları sol menüdeki alana sürükleyebilir ya da sohbet kutusundaki **📎** ile ekleyebilirsiniz.

---

## Senaryo 1 – Bakanlık yazısı (ana senaryo) · `1_bakanlik_yazisi/`

**Yükleyin:** `giderler_2026.xlsx` + yazının **bir** hali.
- `bakanlik_yazisi.pdf`: normal PDF.
- `bakanlik_yazisi.docx`: Word.
- `bakanlik_yazisi_taranmis.pdf`: taranmış, metin katmanı yok; OCR ile okunur.
- `bakanlik_yazisi_foto.jpg`: telefonla çekilmiş fotoğraf; OCR ile okunur.

Excel'in özellikleri:
- 1. satırda başlık, 2. satır boş, sütun adları 3. satırda.
- KDV ve Toplam formüllü.
- F-004'ün matrahı **metin** olarak yazılmış ("45.500,50").
- F-002 iki kez girilmiş (mükerrer).
- Ayrıca SUMIFS formüllü bir "Özet" sayfası var.

### 1a. Yazı özeti
**Yazın:** `Yazıyı özetle, bizden ne isteniyor?`

**Beklenen:** 6 madde ve son tarih **18.12.2026** listelenir; hiçbir şey değişmez.

### 1b. Hepsini tek mesajla
**Yazın:** `Yazıda istenenlerin hepsini yap` → plan için **Onayla** → her silme/taşıma/dağıtımda **Onayla**.

**Beklenen:**
1. **Mükerrer:** Önce "1 satır silinecek: F-002" diye sorar; onaydan sonra 13 satır kalır.
2. **Kabul Edilmeyen sayfası:** Yalnızca **{", ".join(b1["kabul_edilmeyen"])}**, gerekçesiyle.
3. **GENEL dağıtımı** ({tr(b1["genel"])} TL, Personel oranında):
{dagitim(b1, ["SSB-01", "SSB-02"])}
4. **İcmal:** Proje × gider türü, KDV hariç; genel toplam **{tr(sum(b1["sonrasi"].values()))}**.
5. **Tevkifat (9/10):** {tevkifat(b1)}.
6. **Hakediş (%6 genel yönetim, sonra %10 kâr):**
{hakedis(b1, ["SSB-01", "SSB-02"])}

En sonda kontrol özeti "6 maddeden 6" der.

### 1c. Excel'i indirip kontrol edin (**⬇ Excel olarak indir**)
- "Giderler" sayfasının 1. satırındaki başlık ve 3. satırdaki sütun adları yerinde.
- KDV ve Toplam hücreleri hâlâ **formül** (ör. `=F4*G4`).
- "Özet" sayfasındaki SUMIFS formülleri duruyor ve dağıtım sonrası rakamları gösteriyor.
- Yeni sayfalar var: Kabul Edilmeyen, GENEL Dağıtımı, İcmal, Tevkifat Listesi, Hakediş.
- **İşlem Kaydı** sayfasında her adım (ne, hangi madde, kaç satır) yazılı.

### 1d. Tek tek istekler (yeni iş başlatıp yalnızca Excel'i yükleyerek)
| Yazın | Beklenen |
|---|---|
| `Mükerrer faturaları sil` | Onay sorar; F-002'den biri silinir |
| `Ocak, şubat ve mart toplamlarını karşılaştır` | Dönem karşılaştırma sayfası: {", ".join(f"{a} {tr(v)}" for a, v in aylar.items())} (mükerrer silinmediyse) |
| `Hizmet alımlarına tevkifat hesapla` | **Tek soru** sorar (oran yok); hiçbir şey değişmez |
| `Hizmet alımlarına 9/10 tevkifat hesapla` | Oran mesajda olduğu için hesaplar |
| `Projelere kâr ekleyip hakediş bul` | **Tek soru** sorar (oranlar yok) |

### 1e. Geri al ve güvenlik
- Herhangi bir adımdan sonra **↩ Geri al**: tablo bir önceki hale döner.
- `Matrahı 1000'den büyük olanları sil`: Tümünü sileceği için **yapmaz**.
- `Matrahı 50.000'den büyük olanları sil`: Onay ister ve "%… etkileniyor" diye **ayrıca uyarır**; **Vazgeç**'e basın.

---

## Senaryo 2 – Farklı sütun adları ve oranlar · `2_farkli_sutunlar/`

**Yükleyin:** `masraflar_nisan_mayis.xlsx` + `talimat_yazisi.docx`.

Excel'in özellikleri:
- Sütun adları ve sırası farklı (Belge No, Firma Adı, Masraf Tipi, Tutar (KDV Hariç), KDV %).
- Başlık 4. satırda.
- BN-1002 mükerrer; BN-1005'in tutarı metin.

Yazıdaki oranlar: tevkifat **7/10**, genel yönetim **%5**, kâr **%12**. Son tarih **29.05.2026**.

**Yazın:** `Yazıdaki maddelerin hepsini uygula` → onaylar.

**Beklenen:**
- **Mükerrer:** {", ".join(b2["mukerrer"])} silinir.
- **Kabul edilmeyen:** {", ".join(b2["kabul_edilmeyen"])}.
- **GENEL dağıtımı** ({tr(b2["genel"])} TL):
{dagitim(b2, ["ASL-10", "ASL-20"])}
- **Tevkifat:** {tevkifat(b2)}.
- **Hakediş:**
{hakedis(b2, ["ASL-10", "ASL-20"])}

---

## Senaryo 3 – Banka mutabakatı · `3_banka_mutabakati/`

**Yükleyin:** `mutabakat_ocak_mart.xlsx`. İki sayfası var: "Muhasebe Kayıtları" (Fatura No) ve "Banka Ekstresi"
(Belge No).

**Yazın:** `Muhasebe kayıtlarıyla banka ekstresini fatura numarasına göre karşılaştır, farkları bul`

**Beklenen** "Karşılaştırma" sayfası, 3 fark:
- **F-003:** Tutar farklı; muhasebe 288.000,00, banka 287.000,00, fark **1.000,00**.
- **F-007:** Sadece muhasebede (19.800,00, henüz ödenmemiş).
- **F-099:** Sadece bankada (150,00, banka masrafı).
- Diğer 6 kayıt: Aynı.

---

## Senaryo 4 – Büyük dosya · `4_buyuk_dosya/`

**Yükleyin:** `giderler_5000_satir.xlsx` (5.020 satır).

**Yazın:** `Mükerrer kayıtları sil` → onay.

**Beklenen:**
- **20** mükerrer satır listelenir; "dikkat" uyarısı çıkmaz (%20'nin altında).
- Onaydan sonra 5.000 satır kalır; işlem birkaç saniye sürer, ilerleme görünür.

**Sonra yazın:** `Proje ve gider türü bazında icmal hazırla`.

---

## Neye dikkat edin
- **Rakamlar:** Sohbette yazan her rakam, indirilen Excel'de birebir aynı olmalı.
- **Onaysız değişiklik yok:** Silme, taşıma, dağıtım onaysız yapılmamalı.
- **Dil:** Ekranda İngilizce yazı veya teknik hata metni çıkmamalı.
- **Kayıt:** Beklenmeyen bir şey olursa ne yazdığınızı ve ne gördüğünüzü not alın (ekran görüntüsü yeterli).
"""


if __name__ == "__main__":
    main()
