"""Elle test için hayali (sahte) dosyalardan oluşan test paketi üretir: ornek_veriler/test_paketi/

TEST_REHBERI.md hangi klasörün seçileceğini, ne yazılacağını ve beklenen sonuçları anlatır.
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


# --------------------------------------------------------------------------- #
def main() -> None:
    if PAKET.exists():
        shutil.rmtree(PAKET)
    s1 = PAKET / "1_bakanlik_yazisi"
    s1.mkdir(parents=True)

    # Yazının 4 farklı hali
    k.giderler_kitabi(k.GIDERLER).save(s1 / "giderler_2026.xlsx")
    yazi = k.yazi_metni()
    k.docx_yaz(yazi, s1 / "bakanlik_yazisi.docx")
    k.pdf_yaz(yazi, s1 / "bakanlik_yazisi.pdf")
    k.taranmis_pdf_yaz(s1 / "bakanlik_yazisi.pdf", s1 / "bakanlik_yazisi_taranmis.pdf")
    yazi_fotografi(s1 / "bakanlik_yazisi.pdf", s1 / "bakanlik_yazisi_foto.jpg")

    (PAKET / "TEST_REHBERI.md").write_text(rehber(), encoding="utf-8")
    print("Üretildi:")
    for p in sorted(PAKET.rglob("*")):
        if p.is_file():
            print(" ", p.relative_to(PAKET))


def rehber() -> str:
    b1 = beklenen(k.GIDERLER, ["SSB-01", "SSB-02"], Decimal("0.9"), Decimal("0.06"), Decimal("0.10"))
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
(http://localhost:8599), her denemeye **Yeni iş başlat** ile temiz başlayın.

Asistan seçilen **klasördeki dosyaları yerinde değiştirir**. Bu yüzden denemeden önce `1_bakanlik_yazisi`
klasörünü başka bir yere (ör. Belgeler) **kopyalayın** ve uygulamada **Klasör seç** ile kopyayı seçin. En hızlı yol
karşılama ekranındaki **Örnek klasörle dene** düğmesidir.

Klasörde yazının dört hali var. Klasörde birden fazla yazı olduğunda asistan hangisini kullanacağını
sorar; denemek istediğiniz hali mesajda anın (ör. "bakanlık yazısı taranmış olana göre…") ya da kopyada yalnızca
birini bırakın.

Sonuçları Excel'de dosyayı açarak kontrol edin; yapılanlar "İşlem Kaydı" sayfasında yazılıdır.

---

## Bakanlık yazısı · `1_bakanlik_yazisi/`

**Klasörde:** `giderler_2026.xlsx` + yazının **bir** hali.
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

### a. Yazı özeti
**Yazın:** `Yazıyı özetle, bizden ne isteniyor?`

**Beklenen:** 6 madde ve son tarih **18.12.2026** listelenir; hiçbir şey değişmez.

### b. Hepsini tek mesajla
**Yazın:** `Yazıda istenenlerin hepsini yap` → maddeleri inceleyip **bir kez Onayla**; maddeler ayrıca sorulmadan sırayla uygulanır.

**Beklenen:**
1. **Mükerrer:** Ayrıca sormadan F-002 silinir; 13 satır kalır.
2. **Kabul Edilmeyen sayfası:** Yalnızca **{", ".join(b1["kabul_edilmeyen"])}**, gerekçesiyle.
3. **GENEL dağıtımı** ({tr(b1["genel"])} TL, Personel oranında):
{dagitim(b1, ["SSB-01", "SSB-02"])}
4. **İcmal:** Proje × gider türü, KDV hariç; genel toplam **{tr(sum(b1["sonrasi"].values()))}**.
5. **Tevkifat (9/10):** {tevkifat(b1)}.
6. **Hakediş (%6 genel yönetim, sonra %10 kâr):**
{hakedis(b1, ["SSB-01", "SSB-02"])}

En sonda kontrol özeti "6 maddeden 6" der.

### c. Excel'i açıp kontrol edin
- "Giderler" sayfasının 1. satırındaki başlık ve 3. satırdaki sütun adları yerinde.
- KDV ve Toplam hücreleri hâlâ **formül** (ör. `=F4*G4`).
- "Özet" sayfasındaki SUMIFS formülleri duruyor ve dağıtım sonrası rakamları gösteriyor.
- Yeni sayfalar var: Kabul Edilmeyen, GENEL Dağıtımı, İcmal, Tevkifat Listesi, Hakediş.
- **İşlem Kaydı** sayfasında her adım (ne, hangi madde, kaç satır) yazılı.

### d. Tek tek istekler (yeni iş başlatıp yalnızca Excel'in bulunduğu yeni bir kopya klasörle)
| Yazın | Beklenen |
|---|---|
| `Mükerrer faturaları sil` | Onay sorar; F-002'den biri silinir |
| `Ocak, şubat ve mart toplamlarını karşılaştır` | Dönem karşılaştırma sayfası: {", ".join(f"{a} {tr(v)}" for a, v in aylar.items())} (mükerrer silinmediyse) |
| `Hizmet alımlarına tevkifat hesapla` | **Tek soru** sorar (oran yok); hiçbir şey değişmez |
| `Hizmet alımlarına 9/10 tevkifat hesapla` | Oran mesajda olduğu için hesaplar |
| `Projelere kâr ekleyip hakediş bul` | **Tek soru** sorar (oranlar yok) |

### e. Geri al ve güvenlik
- İş bitince **Geri al** → **Hepsini geri al (6 işlem)**: Excel dosyası ilk haline döner (klasörde yedek dosyası
  oluşmaz). **Yalnızca sonuncu** seçilirse sadece Hakediş sayfası kalkar, öteki işlemler dosyada kalır.
- `Matrahı 1000'den büyük olanları sil`: Tümünü sileceği için **yapmaz**.
- `Matrahı 50.000'den büyük olanları sil`: Onay ister ve "%… etkileniyor" diye **ayrıca uyarır**; **Vazgeç**'e basın.

---

## Neye dikkat edin
- **Rakamlar:** Sohbette yazan her rakam, klasördeki Excel'de birebir aynı olmalı.
- **Onaysız değişiklik yok:** Silme, taşıma, dağıtım onaysız yapılmamalı. Yazının planını onayladıysanız
  maddeler ayrıca sorulmadan uygulanır; bu beklenen davranıştır.
- **Dil:** Ekranda İngilizce yazı veya teknik hata metni çıkmamalı.
- **Kayıt:** Beklenmeyen bir şey olursa ne yazdığınızı ve ne gördüğünüzü not alın (ekran görüntüsü yeterli).
"""


if __name__ == "__main__":
    main()
