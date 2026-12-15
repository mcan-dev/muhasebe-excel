# Muhasebe Asistanı – Elle Test Rehberi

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
| `Ocak, şubat ve mart toplamlarını karşılaştır` | Dönem karşılaştırma sayfası: Ocak 2026 575.500,50, Şubat 2026 355.000,00, Mart 2026 639.500,00 (mükerrer silinmediyse) |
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
- **Mükerrer:** BN-1002 silinir.
- **Kabul edilmeyen:** BN-1006.
- **GENEL dağıtımı** (29.500,00 TL):
  - ASL-10: önce **397.500,00** + pay **13.438,89** = **410.938,89**
  - ASL-20: önce **428.750,25** + pay **16.061,11** = **444.811,36**
- **Tevkifat:** BN-1002 **21.000,00**, BN-1003 **5.880,00**, BN-1007 **10.080,00** → toplam **36.960,00**; diğer satırlar 0.
- **Hakediş:**
  - ASL-10: genel yönetim 20.546,94, kâr 51.778,30 → **483.264,13**
  - ASL-20: genel yönetim 22.240,57, kâr 56.046,23 → **523.098,16**
  - Toplam: **1.006.362,29**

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
