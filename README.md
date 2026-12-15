# Muhasebe Asistanı

Muhasebe biriminin Excel listelerini, bakanlıktan / üst birimden gelen yazılara göre **sohbet ederek** düzenlediği,
**tamamen bilgisayarın içinde çalışan** yapay zekâ asistanı.

Excel'inizi ve gelen yazıyı (PDF, Word ya da fotoğrafı) eklersiniz, "Yazıda istenenlerin hepsini yap" dersiniz.
Asistan yazıdaki istekleri madde madde çıkarır ve onayınızı alır. Sonra her maddeyi sırayla uygular; silme, taşıma
gibi adımlardan önce ne değişeceğini gösterip yeniden sorar. Sonucu, orijinal Excel'inizin formülleri ve başlıkları
korunarak indirirsiniz.

> **Veri bilgisayardan çıkmaz.**
> - Yapay zekâ modeli (Ollama), metin tanıma (Windows OCR) ve tüm hesaplar yereldir.
> - Uygulama yalnızca `localhost` üzerinden açılır; aynı ağdaki başka bilgisayarlar erişemez.
> - Hiçbir bulut servisi kullanılmaz.

---

## İçindekiler
- [Neler yapabilir?](#neler-yapabilir)
- [Kurulum](#kurulum)
- [Kullanım](#kullanım)
- [Güvenilirlik: rakamlar nasıl doğru kalıyor?](#güvenilirlik-rakamlar-nasıl-doğru-kalıyor)
- [Örnek dosyalar ve test](#örnek-dosyalar-ve-test)
- [Mimari](#mimari)
- [Ayarlar](#ayarlar)
- [Bilinen sınırlar](#bilinen-sınırlar)
- [Geliştirme](#geliştirme)

---

## Neler yapabilir?

**Dosyalar**
- **Excel** (`.xlsx`, `.xlsm`, `.xls`) ve **CSV**: tüm sayfalar okunur.
  - Tablonun üstündeki kurum başlıkları atlanır.
  - Formüllü sütunlar (ör. `KDV = Matrah × Oran`) tanınır.
  - Metin olarak yazılmış tutarlar ("45.500,50") sayıya çevrilir.
- **Word** (`.docx`) ve **PDF**: yazının metni ve içindeki tablolar okunur.
- **Taranmış PDF ve fotoğraf** (`.jpg`, `.png`): Windows'un yerleşik Türkçe metin tanımasıyla okunur.

**Yazıdan iş listesi**
- Yazıdaki numaralı istekler ve **son teslim tarihi**, hiçbiri atlanmadan çıkarılır.
- Maddelerin dışındaki talimatlar da yakalanır (ör. "en geç … tarihine kadar Bakanlığa gönderilmesi").
- Onaydan sonra maddeler sırayla uygulanır. İlerleme "Adım 2/6" diye görünür ve **⏹ Durdur** ile durdurulabilir.
- Yapılamayan, atlanan veya geri alınan maddeler için **"Kalan maddeleri uygula"** düğmesi çıkar.

**Muhasebe işlemleri**

| İşlem | Örnek istek |
|---|---|
| Mükerrer kayıtları silme | "Mükerrer faturaları sil" |
| Satırları gerekçesiyle başka sayfaya taşıma | "Temsil ağırlama giderlerini Kabul Edilmeyen sayfasına gerekçesiyle taşı" |
| Oransal dağıtım | "GENEL giderleri SSB-01 ve SSB-02'ye personel tutarları oranında dağıt" |
| Çok kırılımlı icmal (ara toplamlı) | "Proje ve gider türü bazında KDV hariç icmal hazırla" |
| KDV tevkifatı | "Hizmet ve danışmanlıkta KDV'nin 9/10'u kadar tevkifat hesapla" |
| Hakediş (oranlar sırayla) | "Toplam gidere %6 genel yönetim, sonra %10 kâr ekleyip proje bazında hakediş bul" |
| İki tabloyu eşleştirip fark bulma (mutabakat) | "Muhasebe kayıtlarıyla banka ekstresini fatura numarasına göre karşılaştır" |
| Dönem karşılaştırma | "Ocak, şubat ve mart toplamlarını karşılaştır" |
| Genel tablo işleri | Süzme, sıralama, sütun ekleme/hesaplama, birleştirme (DÜŞEYARA), ara toplam, biçim |

**Sohbet**
- Yazıyla ya da yapılan işlerle ilgili sorulara doğal bir dille cevap verir:
  - "Dosyada başka bir şey isteniyor mu?"
  - "Son tarih ne, kime göndereceğiz?"
  - "Tevkifat hangi faturalara uygulandı?"
- Sorular hiçbir şeyi değiştirmez.
- Beğenmediğiniz sonucu söylersiniz; asistan **son halin üzerinden** düzeltir.

**Çıktı**
- İndirilen Excel orijinal dosyanın kopyası üzerinde düzenlenir:
  - Başlık satırları, formüller, biçimler ve dokunulmayan sayfalar (ör. SUMIFS'li özet) aynen kalır.
  - Yeni toplamlar `=SUM` formülüdür.
  - **"İşlem Kaydı"** sayfasında her işlemin ne olduğu, hangi madde için yapıldığı ve kaç satırı etkilediği yazar.
- Yüklenen orijinal dosya hiç değişmez.

**Arayüz**
- **İlk açılış:** Karşılama ekranında **"Örnek dosyalarla dene"** düğmesi var.
- **Hızlı eylem düğmeleri:** Duruma göre değişir; ör. "Yazıyı özetle", "Kalan maddeleri uygula", "Neler yapıldı?".
- **Görünüm:** Yan yana, alt alta, yalnız sohbet ya da yalnız tablo seçilebilir; tabloda arama yapılabilir.
  Son işlemde değişen hücreler sarı görünür.
- **Otomatik kayıt:** Sayfa yenilense veya tarayıcı kapansa da kaldığınız yerden devam edersiniz; bekleyen onay ve
  geri alma geçmişi de korunur.

---

## Kurulum

Windows 10/11 içindir.

**Gereksinimler:**
- **Python 3.11 (64-bit):** Kurulumda "Add python.exe to PATH" kutusunu işaretleyin.
- **[Ollama](https://ollama.com/download):** Kurmak için `winget install Ollama.Ollama` komutu da kullanılabilir.
- **Donanım:** 16 GB bellek ve en az 8 GB belleği olan bir ekran kartı önerilir. Ekran kartı olmadan da çalışır,
  ancak cevaplar dakikalar sürebilir.

### Kolay kurulum (önerilen)
1. Projeyi kısa bir yola koyun, örneğin `C:\MuhasebeAsistani`. OneDrive klasörü önerilmez; yol çok uzun olduğu
   için kurulum yarıda kalabilir.
2. **`kurulum.bat`** dosyasına çift tıklayın. Betik şunları yapar:
   - Python paketlerini `C:\venvs\muhasebe` içine kurar.
   - Yapay zekâ modelini (`qwen3:8b`, yaklaşık 5,2 GB) kontrol eder; yoksa indirmeden önce sorar.
   - Türkçe metin tanımayı kontrol eder.
   - Masaüstüne **Muhasebe Asistanı** kısayolu koyar.

   Betiği tekrar çalıştırmak zararsızdır; yalnızca eksik olanı tamamlar.
3. Her gün masaüstündeki **Muhasebe Asistanı** kısayoluna çift tıklayın. Tarayıcıda http://localhost:8599 açılır.
   Siyah pencere açık kaldığı sürece uygulama çalışır.

### Elle kurulum
```powershell
python -m venv C:\venvs\muhasebe
C:\venvs\muhasebe\Scripts\python -m pip install -r requirements.txt
ollama pull qwen3:8b
C:\venvs\muhasebe\Scripts\python -m streamlit run app.py --server.port 8599
```

### Başka bilgisayara taşıma
1. Bu bilgisayarda **`paketle.bat`** dosyasına çift tıklayın. Masaüstüne `MuhasebeAsistani.zip` (yaklaşık 1,5 MB)
   yazılır; kayıtlı çalışmalar ve geçici dosyalar pakete girmez.
2. Zip'i yeni bilgisayarda kısa bir yola açın ve **`kurulum.bat`** dosyasını çalıştırın.

**İnternetsiz bilgisayara kurulum:**
- **Model:** İnternetli bir bilgisayardaki `%USERPROFILE%\.ollama\models` klasörünü hedefte aynı yere kopyalayın.
- **Paketler:** İnternetli bilgisayarda `pip download -r requirements.txt -d paketler` ile indirin, klasörü
  taşıyın ve hedefte şununla kurun:
  `C:\venvs\muhasebe\Scripts\python -m pip install --no-index --find-links paketler -r requirements.txt`

### Taranmış belge okuma için
Windows'ta Türkçe metin tanıma dil paketi gerekir. Türkçe Windows'ta genellikle hazırdır. Yoksa şuradan indirin:
*Ayarlar → Saat ve dil → Dil → Türkçe → Dil seçenekleri → Optik karakter tanıma*.

---

## Kullanım

1. **Dosyaları ekleyin.** Soldaki alana sürükleyin ya da sohbet kutusundaki 📎 ile ekleyin. Fotoğraf da olur.
2. **Ne istediğinizi yazın** ya da hazır düğmelere basın. Tipik akış:
   - "Yazıyı özetle, bizden ne isteniyor?" → maddeler ve son tarih listelenir.
   - "Yazıda istenenlerin hepsini yap" → **Onayla**. Her silme, taşıma veya dağıtımda ne değişeceği gösterilir ve
     yeniden **Onayla / Vazgeç** sorulur.
3. **Kontrol edin.** Sağdaki sekmelerde şunlar var:
   - **Tablolar:** Değişen hücreler sarı görünür.
   - **İş listesi:** Her madde ve sonucu.
   - **İşlem kaydı:** Hangi işlem, hangi madde, kaç satır.
   - **Belgeler:** Okunan yazının metni ve görseli.
4. **Düzeltin.** Beğenmediğiniz yeri yazın, ya da **↩ Geri al** ile bir önceki hale dönün.
5. **İndirin.** **⬇ Excel olarak indir**.

**İpuçları**
- Her yeni iş için sol menüden **🧹 Yeni iş başlat** ile temiz başlayın; bu, kayıtlı çalışmayı da siler.
- Oran gerektiren işlerde (tevkifat, kâr…) oran yazıda veya mesajınızda yoksa asistan tahmin etmez, size sorar.
- Onay ekranındaki metni okuyun: asistan yanlış anlamışsa **Vazgeç** deyin, hiçbir şey değişmez.

---

## Güvenilirlik: rakamlar nasıl doğru kalıyor?

Yapay zekâ modeli yalnızca **hangi işlemin, hangi ayarlarla** yapılacağına karar verir. Hesabın kendisini sabit
Python kodu yapar. Modelin yanılabileceği noktalara deterministik korumalar konmuştur:

- **Hesap:** Tutarlar `Decimal` ile hesaplanır ve kuruşa yuvarlanır (yarım yukarı).
- **Oranlar:** Yazıda veya mesajda geçmeyen bir oran kullanılamaz; asistan tek bir soru sorar.
- **Onay ve sınırlar:**
  - Satır silen veya değer değiştiren her işlem önce bir kopyada denenir ve onay beklenir.
  - Tablonun %20'sinden fazlasını etkileyen işlemlerde ayrıca uyarı çıkar.
  - Tablonun tamamını silen işlem yapılmaz.
- **Cevap denetimi:**
  - Cevaptaki her tutar araç sonuçlarında, tablolarda veya belgelerde aranır; yoksa cevap düzeltilir.
  - Hiçbir işlem başarılı olmadıysa asistan "yaptım" diyemez.
  - Soru cümleleri hiçbir şeyi değiştiremez.
- **KDV:** Hakediş ve dağıtım, kullanıcı aksini söylemedikçe KDV hariç tutar üzerinden yapılır.
- **Sütun adları:** Muhasebede eşanlamlı sütun adları tanınır (Gider Türü ↔ Masraf Tipi, Fatura No ↔ Belge No…).

Kabul ölçütleri ve geliştirme turlarının ayrıntısı [`DURUM.md`](DURUM.md) dosyasındadır.

---

## Örnek dosyalar ve test

- **`ornek_veriler/test_paketi/`**: Elle denemek için hayali dosyalar. Ne yazacağınız ve beklenen rakamlar
  [`TEST_REHBERI.md`](ornek_veriler/test_paketi/TEST_REHBERI.md) dosyasındadır. Senaryolar:
  - Bakanlık yazısı (Word, PDF, taranmış PDF, fotoğraf).
  - Farklı sütun adları.
  - Banka mutabakatı.
  - 5.000 satır.
- **Hızlı testler** (modelsiz, yaklaşık 20 sn):
  ```powershell
  C:\venvs\muhasebe\Scripts\python -m pytest
  ```
- **Uçtan uca kabul testleri** (gerçek modelle, yaklaşık 8 dk):
  ```powershell
  C:\venvs\muhasebe\Scripts\python -m pytest -m model tests\kabul
  ```
- **Test verisini yeniden üretme:** `python scripts\kabul_verisi_olustur.py` ve `python scripts\test_paketi_olustur.py`.

Testler sizin kayıtlı çalışmanıza dokunmaz; geçici bir kayıt klasörü kullanır.

---

## Mimari

```
Tarayıcı (Streamlit arayüzü, app.py)
   │  mesaj / Onayla / Vazgeç / Geri al
   ▼
Oturum (muhasebe/oturum.py) ── kayıt (kayit.py, %USERPROFILE%\.muhasebe_asistani)
   │                │
   │                └─ Planlayıcı (planlayici.py): yazıdan maddeler + son tarih, adım adım yürütme
   ▼
Ajan (agent.py) ──► Ollama (qwen3:8b, yerel) : yalnızca araç ve ayar seçer
   │  araç çağrısı
   ▼
Araçlar (tools.py, alan_araclari.py, rapor.py) ─ onay/önizleme (onay.py), formül dili (ifade.py)
   │
   ▼
Çalışma kitabı (calisma.py) ──► Excel çıktısı (excel_io.py, orijinal dosya üzerine)
   ▲
Okuyucular: Excel (excel_okuyucu.py), Word/PDF/CSV (okuyucu.py), OCR (ocr.py + Windows OCR)
```

| Dosya | Görevi |
|---|---|
| `app.py` | Arayüz: sohbet, onay kartı, hızlı eylemler, görünümler, tablolar, indirme |
| `muhasebe/oturum.py` | Mesaj, onay, vazgeç, plan yürütme, geri al, durum raporu |
| `muhasebe/agent.py` | Model ile konuşma, araç seçimi, cevap denetimleri, soru/iş ayrımı |
| `muhasebe/planlayici.py` | Yazıdan madde, son tarih ve talimat çıkarma; iş listesi |
| `muhasebe/alan_araclari.py` | Mükerrer, taşıma, dağıtım, icmal, tevkifat, hakediş, karşılaştırmalar |
| `muhasebe/tools.py`, `rapor.py` | Genel tablo araçları; araç çalıştırıcı (kopya → onay → kayıt) |
| `muhasebe/onay.py` | Bir işlemin neyi değiştireceğini bulma, onay metni |
| `muhasebe/calisma.py` | Sayfalar, belgeler, geri alma geçmişi, işlem kaydı |
| `muhasebe/excel_okuyucu.py`, `excel_io.py` | Excel'i yeriyle okuma; orijinal üzerine yazma |
| `muhasebe/okuyucu.py`, `ocr.py` | Word/PDF/CSV/görsel okuma, Windows OCR |
| `muhasebe/ifade.py`, `kod.py` | Güvenli formül dili; denetimli son çare kod |
| `muhasebe/kayit.py` | Çalışmanın bilgisayara kaydı ve geri yüklenmesi |
| `kurulum.bat`, `paketle.bat`, `Muhasebe Asistani.bat` | Kurulum, taşıma paketi, başlatma |

---

## Ayarlar

Ortam değişkenleriyle değiştirilir:

| Değişken | Varsayılan | Açıklama |
|---|---|---|
| `MUHASEBE_MODEL` | `qwen3:8b` | Ollama modeli |
| `OLLAMA_HOST` | `http://localhost:11434` | Ollama adresi |
| `MUHASEBE_BAGLAM` | `12288` | Bağlam penceresi (token); ekran kartı belleği yetiyorsa artırın |
| `MUHASEBE_ZAMAN_ASIMI` | `300` | Tek bir model cevabı için en fazla bekleme (sn) |
| `MUHASEBE_MAKS_ADIM` | `30` | Bir mesajda en fazla araç çağrısı turu |
| `MUHASEBE_GECMIS_TUR` | `8` | Modele verilen önceki sohbet turu sayısı |
| `MUHASEBE_DUSUNME` | `0` | Modelin "düşünme" modu (`1`); daha iyi plan, çok daha yavaş |
| `MUHASEBE_KAYIT_KLASORU` | `%USERPROFILE%\.muhasebe_asistani` | Otomatik kayıt klasörü (OneDrive dışında tutun) |
| `MUHASEBE_GORSEL_MODEL` | `qwen2.5vl:7b` | İsteğe bağlı: Windows OCR yoksa görselleri okumak için yerel görsel model |

**Hız ipucu:** 8 GB ekran kartında modelin bir kısmı işlemciye taşar. Ollama'yı şu iki ortam değişkeniyle
başlatmak bağlam belleğini yaklaşık yarıya indirir ve modelin ekran kartına sığmasına yardım eder:
`OLLAMA_FLASH_ATTENTION=1` ve `OLLAMA_KV_CACHE_TYPE=q8_0`.

---

## Bilinen sınırlar

- **Model:** Küçük bir yerel model (8B) kullanılıyor. Görülen hata türleri korumalarla kapatıldı, ancak hiç denenmemiş
  bir istekte asistan yine yanılabilir. Bu durumda "yapamadım" der veya onay ekranında ne değişeceğini gösterir.
  Onaylamadan önce okuyun.
- **Hız:** Basit bir istek 5–30 sn, 6 maddelik bir yazının tamamı yaklaşık 1,5 dk sürer (8 GB ekran kartında).
- **Excel'deki grafik ve resimler:** İndirilen dosyada korunmaz (openpyxl sınırı).
- **Durdur düğmesi:** O anki yapay zekâ adımı bitince durur, adımı ortasında kesmez.
- **Erişilebilirlik:** Streamlit'in ekran okuyucuya yönelik birkaç gizli etiketi İngilizcedir.
- **Platform:** Yalnızca Windows'ta denenmiştir. Windows OCR, kurulum betikleri ve kısayol Windows'a özgüdür.

---

## Geliştirme

**Yeni araç eklemek:** `muhasebe/alan_araclari.py` (ya da `tools.py`) içinde bir fonksiyon yazıp
`@arac(ad, açıklama, parametreler, zorunlu)` ile kaydedin.
- Fonksiyon bir `Calisma` nesnesi alır ve Türkçe bir sonuç metni döner.
- Değişiklik yapan araçlar otomatik olarak bir kopya üzerinde çalışır.
- Satır silen veya değer değiştiren araçlar kendiliğinden onaya düşer; hata olursa hiçbir şey değişmez.
- `c.onizleme` (onay metni) ve `c.kayit` (işlem kaydı) alanlarını doldurarak kullanıcıya gösterilecek açıklamayı
  özelleştirebilirsiniz.

**Kurallar**
- Rakamları her zaman Python hesaplar; modele hesap yaptırmayın.
- Her hata düzeltmesine bir regresyon testi ekleyin (`tests/kabul/test_kabul_araclar.py` sonundaki örneklere
  bakın).
- Değişiklikten sonra hızlı testleri, model davranışını etkileyen değişiklikten sonra kabul testlerini çalıştırın.

**Proje yapısı**
```
app.py                  Arayüz
muhasebe/               Uygulama kodu
tests/                  Birim testleri; tests/kabul/ kabul testleri ve test verisi
scripts/                Test ve örnek veri üreticileri
ornek_veriler/          Hayali örnek dosyalar ve test paketi
kurulum/                Kurulum ve paketleme betikleri
.streamlit/config.toml  Yalnızca localhost, kullanım istatistiği kapalı, Türkçe dostu tema
DURUM.md                Kabul ölçütleri ve geliştirme turları
```
