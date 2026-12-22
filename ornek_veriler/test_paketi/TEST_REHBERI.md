# Muhasebe Asistanı – Elle Test Rehberi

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
2. **Kabul Edilmeyen sayfası:** Yalnızca **F-013**, gerekçesiyle.
3. **GENEL dağıtımı** (32.000,00 TL, Personel oranında):
  - SSB-01: önce **673.500,50** + pay **16.813,56** = **690.314,06**
  - SSB-02: önce **757.500,00** + pay **15.186,44** = **772.686,44**
4. **İcmal:** Proje × gider türü, KDV hariç; genel toplam **1.463.000,50**.
5. **Tevkifat (9/10):** F-003 **43.200,00**, F-005 **10.800,00**, F-009 **17.100,00** → toplam **71.100,00**; diğer satırlar 0.
6. **Hakediş (%6 genel yönetim, sonra %10 kâr):**
  - SSB-01: genel yönetim 41.418,84, kâr 73.173,29 → **804.906,19**
  - SSB-02: genel yönetim 46.361,19, kâr 81.904,76 → **900.952,39**
  - Toplam: **1.705.858,58**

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
| `Ocak, şubat ve mart toplamlarını karşılaştır` | Dönem karşılaştırma sayfası: Ocak 2026 575.500,50, Şubat 2026 355.000,00, Mart 2026 639.500,00 (mükerrer silinmediyse) |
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
