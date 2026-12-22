# Muhasebe Asistanı

Muhasebe biriminin Excel listelerini, bakanlıktan / üst birimden gelen yazılara göre **sohbet ederek** düzenlediği,
**tamamen bilgisayarın içinde çalışan** yapay zekâ asistanı.

Excel'inizin ve gelen yazının (PDF, Word ya da fotoğrafı) bulunduğu **klasörü** bir kez seçersiniz, sonra
"Yazıda istenenlerin hepsini yap" ya da "giderler dosyasındaki mükerrer kayıtları sil" gibi yazarsınız. Asistan
yazıdaki istekleri madde madde çıkarır ve gösterir; siz **bir kez onaylayınca** maddelerin hepsini sırayla, ayrıca
sormadan uygular (yalnızca yazıda olmayan bir oran gibi eksik bilgi olursa sorar). Tek tek verilen silme, taşıma gibi
isteklerde ise önce ne değişeceğini gösterip onay ister. Onaylanan her değişiklik **hemen klasördeki Excel dosyasına
kaydedilir**; formüller ve başlıklar korunur. **Geri al** dosyayı bir önceki haline döndürür.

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
- Onaydan sonra maddeler sırayla uygulanır. İlerleme "Adım 2/6" diye görünür ve **Durdur** ile durdurulabilir.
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
| Kişileri teke indirip **başka Excel'e** yazma (iki dosya bağlı kalır) | "islemler.xlsx'teki kişileri teke indir, toplamlarını ozet.xlsx dosyasına yaz" |
| Dönem karşılaştırma | "Ocak, şubat ve mart toplamlarını karşılaştır" |
| Genel tablo işleri | Süzme, sıralama, sütun ekleme/hesaplama, birleştirme (DÜŞEYARA), ara toplam, biçim |

**Sohbet**
- Yazıyla ya da yapılan işlerle ilgili sorulara doğal bir dille cevap verir:
  - "Dosyada başka bir şey isteniyor mu?"
  - "Son tarih ne, kime göndereceğiz?"
  - "Tevkifat hangi faturalara uygulandı?"
- Sorular hiçbir şeyi değiştirmez.
- Beğenmediğiniz sonucu söylersiniz; asistan **son halin üzerinden** düzeltir.

**Klasörde çalışma ve dosyaya kaydetme**
- Uygulama seçtiğiniz **çalışma klasöründeki** dosyalarla çalışır; dosya yükleme yoktur. Klasör bir kez seçilir ve
  sonraki açılışlarda hatırlanır.
- Mesajda adı geçen dosya açılır: `giderler_2026.xlsx`, "giderler 2026" ya da yalnızca o dosyaya özgü bir kelime
  ("giderlerdeki", "mutabakat dosyası") yeterlidir. Klasörde tek Excel varsa kendiliğinden açılır; birden fazlaysa
  asistan hangisi olduğunu sorar.
- Onaylanan her değişiklik **o anda dosyanın kendisine** yazılır:
  - Klasörde yedek dosyası oluşmaz. Geri alma için önceki haller uygulamanın kendi kaydında
    (`%USERPROFILE%\.muhasebe_asistani`) tutulur; uygulama kapanıp açılsa da **Geri al** çalışır.
  - Başlık satırları, formüller, biçimler ve dokunulmayan sayfalar (ör. SUMIFS'li özet) aynen kalır.
  - İcmal, hakediş, tevkifat listesi gibi yeni tablolar **aynı Excel'e yeni sayfa** olarak eklenir; toplamlar
    `=SUM` formülüdür.
  - **"İşlem Kaydı"** sayfasında her işlemin ne olduğu, hangi madde için yapıldığı ve kaç satırı etkilediği yazar;
    sonraki günlerde yapılanlar alta eklenir.
- **Geri al** dosyayı da önceki haline döndürür. Tek onayla birden çok işlem yapıldıysa yalnızca sonuncusunu mu,
  hepsini mi geri alacağınızı sorar (sohbete "hepsini geri al" da yazılabilir).
- Dosya Excel'de açıkken kaydedilemez; asistan bunu söyler, dosyayı kapatınca bir sonraki adımda ya da
  **Şimdi kaydet** ile kaydeder. Excel'de değiştirip kaydettiğiniz dosyanın son hali bir sonraki mesajda yeniden
  okunur.
- `.xls` ve `.csv` dosyalarına doğrudan yazılamadığı için değişiklikler yanlarına aynı adla `.xlsx` olarak kaydedilir.

**Bağlı iki dosya**
- Bir Excel'de kişi (ya da firma, proje) başına birçok satır varsa asistan bunları **ikinci bir Excel'de tek satıra**
  indirir: işlem sayısı, işlem türleri ve tutar toplamları. İkinci dosya boş olabilir; içinde yalnızca sütun
  başlıkları varsa o başlıklar doldurulur.
- İki dosya bağlı kalır: birinci dosya Excel'de kaydedilince ya da asistan onu değiştirince ikincisi birkaç saniye
  içinde yeniden hesaplanır. Bunun için **uygulama açık olmalıdır**; kapalıyken yapılan değişiklikler açılınca işlenir.
- Yön tektir (işlemler → özet). İkinci dosyanın rakamları elle değiştirilirse sonraki güncellemede yeniden
  hesaplanır; elle eklenen sütunlar (ör. "Not") korunur.
- İkinci dosya o sırada Excel'de açıksa Windows yazmaya izin vermez; kapatılınca kendiliğinden yazılır.
- Büyük/küçük harf ve boşluk farkı aynı kişi sayılır; sicil/kimlik sütunu varsa aynı adlı iki kişi ayrı kalır.
- Bağlantı sol menüden **Bağlantıyı kaldır** ile kesilir.

**Arayüz**
- Ekranda yalnızca sohbet vardır; sonucu Excel'de açıp kontrol edersiniz. Sol menüde çalışma klasörü ve içindeki
  dosyalar görünür.
- **İlk açılış:** **Klasör seç** (Windows klasör penceresi), klasör yolunu elle yazma ve **"Örnek klasörle dene"**.
- **Excel'de aç:** İş bitince dosya tek tıkla açılır; yeni bir değişiklik istemeden önce Excel'de kapatın.
- **Hızlı eylem düğmeleri:** Duruma göre değişir; ör. "Yazıyı özetle", "Kalan maddeleri uygula", "Neler yapıldı?".
- **Otomatik kayıt:** Sayfa yenilense veya tarayıcı kapansa da sohbete kaldığınız yerden devam edersiniz; bekleyen
  onay ve geri alma geçmişi de korunur.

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

1. **Klasörü seçin.** Excel'in ve gelen yazının bulunduğu klasörü **Klasör seç** ile bir kez seçin. Sol menüde
   klasördeki dosyalar listelenir.
2. **Ne istediğinizi yazın** ya da hazır düğmelere basın; dosyanın adını anmanız yeterli. Tipik akış:
   - "Yazıyı özetle, bizden ne isteniyor?" → maddeler ve son tarih listelenir.
   - "Yazıda istenenlerin hepsini yap" → maddeleri inceleyip **bir kez Onayla**; maddelerin hepsi ayrıca sorulmadan
     sırayla uygulanır. Yazıda olmayan bir oran gerekirse yalnızca o sorulur.
   - Tek başına verilen silme, taşıma, dağıtım isteklerinde ne değişeceği gösterilir ve **Onayla / Vazgeç** sorulur.
   - "giderler_2026 dosyasındaki mükerrer kayıtları sil", "mutabakat dosyasında farkları bul".
3. **Excel'de kontrol edin.** Her onaydan sonra cevabın altında "💾 … kaydedildi" yazar. Dosyayı Excel'de açın;
   yapılanlar **İşlem Kaydı** sayfasında yazılıdır. Dosya Excel'de açıksa yeni hali görmek için kapatıp yeniden açın.
4. **Düzeltin.** Beğenmediğiniz yeri yazın, ya da **Geri al** ile bir önceki hale dönün (dosya da döner). İş
   listesinden sonra **Hepsini geri al** seçeneği dosyayı liste uygulanmadan önceki haline döndürür.

**İpuçları**
- Her yeni iş için sol menüden **Yeni iş başlat** ile temiz başlayın; sohbet temizlenir, klasördeki dosyalar
  olduğu gibi kalır.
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

---

## Örnek dosyalar ve test

- **`ornek_veriler/test_paketi/`**: Elle denemek için hayali dosyalar. Ne yazacağınız ve beklenen rakamlar
  [`TEST_REHBERI.md`](ornek_veriler/test_paketi/TEST_REHBERI.md) dosyasındadır. Asistan dosyaları yerinde
  değiştirdiği için denemeden önce `1_bakanlik_yazisi` klasörünü başka bir yere kopyalayıp kopyayı seçin. İçinde bir gider
  listesi ve bakanlık yazısının dört hali (Word, PDF, taranmış PDF, fotoğraf) vardır.
- **İki Excel örnekleri:** `python scripts\iki_dosya_ornekleri_olustur.py <klasör>` yedi örnek klasör ve
  `BEKLENEN_SONUCLAR.txt` dosyasını üretir.
- **Hızlı testler** (modelsiz, yaklaşık 1,5 dk):
  ```powershell
  C:\venvs\muhasebe\Scripts\python -m pytest
  ```
- **Uçtan uca kabul testleri** (gerçek modelle, yaklaşık 8 dk):
  ```powershell
  C:\venvs\muhasebe\Scripts\python -m pytest -m model tests\kabul
  ```
- **Test verisini yeniden üretme:** `python scripts\kabul_verisi_olustur.py` ve `python scripts\test_paketi_olustur.py`.

Testler sizin kayıtlı çalışmanıza ve klasörlerinize dokunmaz; geçici klasörler kullanır.

---

## Mimari

```
Tarayıcı (Streamlit arayüzü, app.py)
   │  mesaj / Onayla / Vazgeç / Geri al
   ▼
Oturum (muhasebe/oturum.py) ── kayıt (kayit.py, %USERPROFILE%\.muhasebe_asistani)
   │                ├─ Çalışma klasörü (klasor.py): dosyayı bul ve aç, dosyaya yaz
   │                └─ Planlayıcı (planlayici.py): yazıdan maddeler + son tarih, adım adım yürütme
   ▼
Ajan (agent.py) ──► Ollama (qwen3:8b, yerel) : yalnızca araç ve ayar seçer
   │  araç çağrısı
   ▼
Araçlar (tools.py, alan_araclari.py, rapor.py) ─ onay/önizleme (onay.py), formül dili (ifade.py)
   │
   ▼
Çalışma kitabı (calisma.py) ──► Excel dosyası (excel_io.py, klasördeki dosyanın üzerine)
   ▲
Okuyucular: Excel (excel_okuyucu.py), Word/PDF/CSV (okuyucu.py), OCR (ocr.py + Windows OCR)
```

| Dosya | Görevi |
|---|---|
| `app.py` | Arayüz: klasör seçimi, sohbet, onay kartı, hızlı eylemler, geri al |
| `muhasebe/oturum.py` | Mesaj, onay, vazgeç, plan yürütme, geri al, durum raporu; dosyaları açma ve kaydetme |
| `muhasebe/klasor.py` | Klasördeki dosyalar, mesajda anılan dosyayı bulma, güvenli yazma, klasör penceresi |
| `muhasebe/agent.py` | Model ile konuşma, araç seçimi, cevap denetimleri, soru/iş ayrımı |
| `muhasebe/planlayici.py` | Yazıdan madde, son tarih ve talimat çıkarma; iş listesi |
| `muhasebe/alan_araclari.py` | Mükerrer, taşıma, dağıtım, icmal, tevkifat, hakediş, karşılaştırmalar |
| `muhasebe/baglanti.py` | İki Excel'i bağlama: kişi başına tek satır özet ve yeniden hesaplama |
| `muhasebe/tools.py`, `rapor.py` | Genel tablo araçları; araç çalıştırıcı (kopya → onay → kayıt) |
| `muhasebe/onay.py` | Bir işlemin neyi değiştireceğini bulma, onay metni |
| `muhasebe/calisma.py` | Sayfalar, belgeler, geri alma geçmişi, işlem kaydı |
| `muhasebe/excel_okuyucu.py`, `excel_io.py` | Excel'i yeriyle okuma; dosyanın kendi yapısını koruyarak yazma |
| `muhasebe/okuyucu.py`, `ocr.py` | Word/PDF/CSV/görsel okuma, Windows OCR |
| `muhasebe/ifade.py`, `kod.py` | Güvenli formül dili; denetimli son çare kod |
| `muhasebe/stil.css` | Arayüzün görünümü (renkler, boşluklar); tema `.streamlit/config.toml` içinde |
| `muhasebe/kayit.py` | Çalışmanın bilgisayara kaydı ve geri yüklenmesi |
| `kurulum.bat`, `paketle.bat`, `Muhasebe Asistani.bat` | Kurulum, taşıma paketi, başlatma |

---

## Ayarlar

Ortam değişkenleriyle değiştirilir:

| Değişken | Varsayılan | Açıklama |
|---|---|---|
| `MUHASEBE_MODEL` | `qwen3:8b` | Ollama modeli |
| `OLLAMA_HOST` | `http://localhost:11434` | Ollama adresi |
| `MUHASEBE_BAGLAM` | `28000` | Bağlam penceresi (token); küçük ekran kartında hız için düşürülebilir (ör. `12288`) |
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
- **Hız:** 8 GB ekran kartında 28.000 bağlamla model kısmen işlemcide çalışır; aynı adım 12.288'e göre yaklaşık
  2,5 kat uzun sürer. Yukarıdaki hız ipucundaki Ollama ayarı bu farkın çoğunu kapatır.
- **Excel'deki grafik, resim ve pivot tablolar:** Dosya kaydedilirken korunmaz (openpyxl sınırı). Böyle bir
  dosyada çalışırsanız bunlar kaybolur ve **Geri al** da onları geri getirmez (klasörde yedek dosyası tutulmaz).
  Grafikli dosyalarda bir kopya üzerinde çalışmanız önerilir.
- **Excel'de açık dosya:** Kaydedilemez; önce Excel'de kapatın. Excel'de açıkken kaydedilen değişikliği görmek için
  dosyayı kapatıp yeniden açın.
- **Alt klasörler:** Yalnızca seçilen klasörün kendisindeki dosyalar görülür.
- **Durdur düğmesi:** Süren adım yapay zekâ cevabını verince kesilir; hemen durmayabilir. Tamamlanan maddeler dosyada
  kalır, "devam" yazınca kalanlar uygulanır.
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
```
