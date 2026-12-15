# Geliştirme Durumu – Kabul Testleri Döngüsü

Testler:
- Hızlı (modelsiz, araç düzeyi): `python -m pytest tests` → `tests/kabul/test_kabul_araclar.py` + birim testleri
- Gerçek modelle uçtan uca: `python -m pytest -m model tests/kabul` → `tests/kabul/test_kabul_model.py`
- Test verisi: `python scripts/kabul_verisi_olustur.py` → `tests/kabul/veri/`

Yerel model: Ollama `qwen3:8b` (8 GB GPU, %13 CPU taşması). Görsel/taranmış PDF: Windows'un yerleşik Türkçe OCR'ı
(Windows.Media.Ocr, internet gerektirmez); yoksa Ollama görsel modeli.

## Kabul maddeleri

| Madde | Durum | Nasıl doğrulanıyor |
|---|---|---|
| K1 Yazı özeti (Word/PDF/taranmış) | ✅ | Araç testi (3 biçim) + model testi (3 biçim): 6 madde + 18.12.2026 |
| K2 Mükerreri sil (onaylı, 13 satır) | ✅ | Onaydan önce 14 satır; onay sonrası tek F-002, 13 satır |
| K3 Kabul Edilmeyen (F-013, gerekçe) | ✅ | Araç testi + K8 akışı + K14 (3 ifade) |
| K4 Dağıtım öncesi | ✅ | Araç mesajında ve "GENEL Dağıtımı" sayfasında 673.500,50 / 757.500,00 |
| K5 GENEL dağıtımı | ✅ | 16.813,56 / 15.186,44 → 690.314,06 / 772.686,44 (araç, K8, K14 ×3) |
| K6 Tevkifat | ✅ | 43.200 / 10.800 / 17.100, toplam 71.100; diğerleri 0 (boş değil) |
| K7 Hakediş | ✅ | 804.906,19 / 900.952,39 / 1.705.858,58 (araç, K8, K14 ×3) |
| K8 Tek mesajla hepsi | ✅ | "Yazıda istenenlerin hepsini yap" + onaylar → K2–K7 değerleri |
| K9 Excel formül/başlık/biçim | ✅ | Başlık satırı, `=F4*G4` formülleri, biçim, SUMIFS'li Özet korunuyor; pycel ile hatasız hesaplanıyor |
| K10 Sohbet = Excel sayıları | ✅ | Araç mesajlarındaki ve K8 sohbetindeki her tutar indirilen Excel'de var |
| K11 Geri al / Yeni iş | ✅ | 6 adım geri alınınca her adımda önceki tablo birebir; sıfırlama her şeyi temizliyor (H8 arayüz testi) |
| K12 Türkçe arayüz, 1366x768 | ✅* | Arayüz testleri + tarayıcıda 1366x768 akışı. *Ekran okuyucuya yönelik gizli Streamlit etiketleri ("Upload files") İngilizce kalıyor |
| K13 5.000 satır | ✅ | 5.020 satırda yükleme + mükerrer + icmal + Excel < 10 sn; ilerleme "Adım N/6" ile görünüyor |
| K14 Farklı ifadeler | ✅ | 6 istek × 3 günlük ifade = 18 model testi |
| K15 İkinci veri seti | ✅ | Farklı sütun adları/sırası, kodlar (ASL-10/20) ve oranlar (7/10, %5, %12); beklenen değerler testteki bağımsız referans hesapla |
| K16 Belirsizse tek soru | ✅ | Oransız tevkifat ve hakediş isteğinde tek soru, hiçbir değişiklik yok |

**Son durum:** Son kodla tüm testler art arda 3 kez geçti (her koşuda hızlı 114/114, gerçek model 27/27).

## Turlar

### Tur 1 – İnceleme, test verisi, testler
- Kod incelendi. Kök nedenler:
  - H3: Excel pandas ile okunuyor (formüller/başlık atılıyor), indirmede baştan yazılıyor.
  - H1: Silme araçları önizlemesiz, onaysız; oran kontrolü yok.
  - `Calisma.yaz` satır indeksini sıfırlıyor; orijinal satır izi kayboluyor.
  - Planlayıcı, onay akışı, işlem kaydı, alan araçları (mükerrer, dağıtım, tevkifat, hakediş) yok.
- Test verisi üreticisi: `scripts/kabul_verisi_olustur.py`.
  - Giderler: formüllü, metin tutarlı.
  - Yazı: Word, PDF ve taranmış PDF.
  - İkinci veri seti: farklı sütunlar ve oranlar.
  - 5.000 satırlık dosya.
- Taranmış PDF için Windows OCR (tr) denendi: 0,8 sn, metin neredeyse tam ("SSB-OI", "9/1 0" gibi küçük
  kaymalar var).
- Formülü olup önbellek değeri olmayan hücreler için `pycel` kuruldu.
- Testler yazıldı:
  - 19 hızlı test.
  - 26 model testi (K14 için 18 ifade).
- Başlangıç ölçümü: hızlı kabul testlerinin 0/19'u geçiyor; maddelerde 0/16.
- Sıradaki: veri kaybı maddeleri.
  - Onay/önizleme ve geri al (H1, K2, K11).
  - Excel'in orijinal üzerinden yazılması (H3, K9).

### Tur 2 – Veri kaybı (H1, H3, K2, K9, K11, K13) + araç altyapısı
- **Madde:** Veri kaybı (silmede onay yok, Excel'de formül ve başlık kaybı, satır izi kaybı).
- **Neden:**
  - Araçlar doğrudan değiştiriyordu.
  - pandas formül ve başlıkları atıyordu.
  - İndirmede dosya baştan yazılıyordu.
- **Düzeltme:**
  - `excel_okuyucu.py`: Başlık satırı, sütun yerleri ve formül şablonları kaydediliyor.
    - Önbelleği olmayan formüller hesaplanıyor; metin tutarlar ("45.500,50") sayıya çevriliyor.
    - Alt toplam satırları veriye karışmıyor.
  - `excel_io.py`: Çıktı ORİJİNAL dosyanın kopyası üzerinde düzenleniyor.
    - Başlık, biçim ve formüller korunuyor; dokunulmayan sayfalar (SUMIFS'li Özet) aynen kalıyor.
    - Yeni toplamlar `=SUM` formülü; "İşlem Kaydı" sayfası ekleniyor.
  - `onay.py` + `tools.calistir`: Satır silen veya değer değiştiren her işlem önce kopyada deneniyor, önizleme
    gösterilip onay bekleniyor.
    - %20 üstü etkileniyorsa ayrıca uyarı veriliyor.
    - Tablonun tamamını silen işlem reddediliyor (H1); boş sayfa üreten işlem reddediliyor (H4).
  - `alan_araclari.py`: mukerrer_sil, satirlari_tasi, oransal_dagit, icmal_olustur, tevkifat_hesapla,
    hakedis_hesapla, tablo_karsilastir, donem_karsilastir eklendi.
    - Tutarlar Decimal ile hesaplanıp kuruşa yuvarlanıyor.
    - Oran yazıda veya mesajda yoksa tahmin edilmiyor, tek soru soruluyor (K16).
  - `planlayici.py`: Yazıdan madde ve son tarih çıkarımı kurallarla yapılıyor (OCR düzeltmeli).
  - `ocr.py`: Windows OCR ile taranmış PDF ve görseller okunuyor.
  - `oturum.py`: Mesaj, onay, vazgeç, plan yürütme, geri al, sıfırla ve Excel tek yerde toplandı.
  - H2: Gruplama ve değer listeleri tekilleştirildi; pandas hataları sade Türkçeye çevrildi (H7).
  - Performans: Hücre biçimi kopyası `_style` dizisiyle, formül sütunları vektörel.
    - 5.000 satırda 143 sn → 7 sn.
- **Test:** Hızlı testler 100/100 (kabul araç testleri 19/19). Eski birim testlerinden 4'ü yeni bilinçli
  davranışa göre güncellendi: sayfa silme onay istiyor, İşlem Kaydı sayfası var, görsel önce OCR, toplam =SUM.
- **Sıradaki:** Gerçek modelle uçtan uca ölçüm (K1, K2, K8, K16), sonra K14/K15 ve arayüz.

### Tur 3 – Gerçek modelle ilk uçtan uca ölçüm + yanlış sayı maddeleri
- **Ölçüm:** Model testlerinin 17/26'sı geçti.
  - Geçenler: K1 (Word/PDF/taranmış), K2, K16 (2/2), K14'te mükerrer 3/3, taşıma 3/3, tevkifat 3/3.
  - Kalanlar: K8, K15, K14'te dağıtım 1/3, icmal 1/3, hakediş 0/3.
- **Madde (yanlış sayı):** Hakediş SSB-01 için 891.496,63 çıktı (doğrusu 804.906,19).
  - Neden: "Toplam gider" ifadesi yüzünden model KDV dahil "Toplam" sütununu seçti.
  - Düzeltme: Hakediş, kullanıcı açıkça "KDV dahil" demedikçe KDV hariç tutar üzerinden hesaplanıyor ve sonuçta
    hangi sütunun kullanıldığı yazılıyor.
- **Madde (eksik):** Dağıtım yapılamadı.
  - Neden: Model değerleri tırnakla gönderdi (`'Giderler'`, `'GENEL'`).
  - Düzeltme: Formül olmayan parametrelerdeki dış tırnaklar her araç için temizleniyor.
- **Madde (dürüstlük, H7):** Model, tüm değişiklik denemeleri hata verdiği halde "dağıtıldı" dedi.
  - Düzeltme: Hiçbir değişiklik başarılı olmadıysa cevap deterministik olarak "yapamadım + neden + tek soru"
    ile değiştiriliyor.
- **Madde (yanlış sayı):** "KDV'siz özet tablo" isteğinde model istenmemiş bir gider türü süzmesi uydurdu.
  - Düzeltme: İcmalde koşuldaki değerler kullanıcının isteğinde geçmiyorsa koşul reddediliyor.
- **Ek korumalar:**
  - K10: Cevaptaki tutar araç sonucu, tablo, belge veya mesajda yoksa model bir kez düzeltilir; yine olmazsa
    cevap araç sonuçlarından kurulur.
  - H7: Tekrarlanan cümleler ve teknik araç adları cevaptan atılıyor.
- **Arayüz:** `app.py` oturum katmanına taşındı.
  - Onayla/Vazgeç, "Adım N/6" ilerlemesi ve Durdur eklendi.
  - Değişen hücreler sarı gösteriliyor.
  - Yükleyicinin İngilizce yazıları Türkçeyle değiştirildi; tablo araç çubuğu gizlendi.
- **Regresyon testleri:** Tırnaklı parametre, KDV dahil sütun, başarısız işi başarılı gösterme, uydurma süzme.
- **Test:** Hızlı testler 105/105.

### Tur 4 – Plan yürütme (K8) + arayüz (K12, H8)
- **Ölçüm:** Model testleri 24/26 (K8, K15 kaldı).
- **Madde:** Kontrol özeti "6 maddeden 3 uygulandı" diyordu; adım sonuçları bir adım kaymıştı.
  - Neden 1: Plan nesnesi her araç denemesinde derin kopyalanıyordu; yürütücü eski nesneyi işaretliyordu.
  - Neden 2: `plan.siradaki.durum, plan.siradaki.sonuc = ...` atamasında `siradaki` iki kez hesaplanıyordu.
  - Düzeltme: Plan tek nesne olarak paylaşılıyor; adım bir kez alınıp işaretleniyor. Regresyon testi eklendi.
  - Modelin cevaba sızdırdığı "PLAN ADIMI 4/6" iç metni temizleniyor.
- **H8 (Yeni iş başlat sonrası eski belge adı):**
  - Neden: Streamlit yeni çizim bitene kadar eski öğeleri ekranda tutuyordu.
  - Düzeltme: Dosya listesi sabit yer tutucuda; sıfırlamada anında boşalıyor.
- **K12:**
  - Yükleyici Türkçe ("Dosya seç", "Dosyaları buraya sürükleyin") ve tablo araç çubuğu gizli.
  - 1366x768'de sohbet, iş listesi, Onayla/Vazgeç ve tablo birlikte görünüyor.
  - Görünen ekranda İngilizce metin taraması temiz. Yalnızca ekran okuyucuya yönelik birkaç gizli Streamlit etiketi
    ("Upload files", "Send message") İngilizce; Streamlit bunların değiştirilmesine izin vermiyor.
  - Ollama meşgulken sayfa açılışını bekleten durum kontrolüne 3 sn zaman aşımı eklendi.

### Tur 5 – K15 ve K14 kararsızlığı
- **Madde (K15):** İkinci veri setinde dağıtım yapılamadı.
  - Neden: Model sistem mesajındaki örnekten "Gider Türü" sütun adını kullandı; sütunun adı "Masraf Tipi".
  - Düzeltme: Sütun çözümüne muhasebe eşanlamlıları eklendi.
    - Gider Türü ↔ Masraf Tipi ↔ Harcama Türü.
    - Tedarikçi ↔ Firma Adı.
    - Fatura No ↔ Belge No.
    - Matrah ↔ Tutar (KDV Hariç)...
  - Yalnızca tek karşılık varsa kullanılıyor; rapor şablon eşleştirmesinde kapalı.
- **Madde (K8, test hatası):** `"İcmal".lower()` Python'da "i̇cmal" verdiği için test sayfayı bulamıyordu.
  - Düzeltme: Testte zaten bulunan Türkçe küçük harf yardımcısı kullanıldı (gevşetme değil).
- **Madde (K14 dagit-2, kararsız):** Bazı koşularda model GENEL'i değer değiştirerek tek projeye aktardı.
  - Düzeltme: İstek açıkça bir muhasebe işine karşılık geliyorsa (dağıtım, mükerrer, tevkifat, hakediş, icmal,
    taşıma) başka bir değiştirici araç reddediliyor.
- **Test:** Hızlı testler 109/109. Model testleri: Tur 5 sonunda K8 ve K15 geçti; tam koşuda 25/26.

### Tur 6 – K14 dağıtım kararsızlığının asıl nedeni
- **Madde (yanlış sayı):** K14 dagit-2'de SSB-01 705.500,50 çıktı. Yalnızca tam test dizisinde (Ollama önbellek
  durumuna bağlı) tekrarlanıyordu.
  - Tanı: K14 hata mesajına çağrılan araçların dökümü eklendi.
  - Neden: Model `tutar_sutunu: "Toplam"` (KDV dahil) verdi. Araç yalnızca o sütunu böldü; bölünen satırların
    Matrah'ı 32.000 olarak kaldı.
  - Düzeltme: Bölünen satırın tüm tutar sütunları aynı oranda (kuruş farkı dengelenerek) bölünüyor.
    - Dağıtım anahtarı, kullanıcı aksini demedikçe KDV hariç tutar üzerinden hesaplanıyor.
    - Hedef listesinde aynı proje iki kez yazılırsa çağrı reddediliyor.
- **Test:** Hızlı testler 111/111. Ardışık 3 tam koşu başlatıldı.
- **Ardışık 3 tam koşu (Tur 6 kodu):** Her koşuda hızlı 111/111 ve model 26/26. Durma ölçütü sağlandı.

### Tur 7 – Arayüzde gerçek modelle uçtan uca deneme (K12)
- **Madde (arayüz):** Tarayıcıda "Yazıda istenenlerin hepsini yap" → Onayla akışı "Yapay zekâya ulaşılamadı" dedi.
  - Neden: İlerleme göstergesi Streamlit'in iç `_label` özelliğine bakıyordu; bu sürümde o bir metot. Yalnızca
    arayüz yolunda vardı, testlerde yoktu.
  - Düzeltme: Kendi etiket durumu tutuluyor. Beklenmeyen hatalar kullanıcıya değil sunucu kaydına yazılıyor.
- **Madde (güvenlik):** Adım çalışırken eski Onayla/Vazgeç düğmeleri ekranda kalıyordu; tekrar basılırsa çalışan
  adım kesilebilirdi.
  - Düzeltme: Düğmeler yer tutucuda; işlem başlar başlamaz kaldırılıyor.
- **Madde (arayüz):** Hakediş tablosunda "Genel Yönetim Gideri (%6)" tutarı "4,142e+04" görünüyordu.
  - Neden: Adında "%" geçen her sütun oran sayılıyordu.
  - Düzeltme: Oran sütunu ad + değer aralığıyla tanınıyor (`muhasebe/gorunum.py`).
- **Madde (dil):** Onay metni "Onayınız gerekiyor (mükerrer kayıtlar silindi)" henüz silinmemişken geçmiş zaman
  kullanıyordu; düzeltildi.
- Durdur düğmesi dar sütunda kesiliyordu; genişletildi.
- **Arayüz testleri:** `tests/kabul/test_kabul_arayuz.py` (Streamlit AppTest).
  - Yazı özeti, Onayla/Vazgeç ve İngilizce metin taraması.
  - "Yeni iş başlat" sıfırlaması (H8).
  - Yüzde adlı tutar sütunu biçimi.
  - Plan onayının ilerlemeyle çalışması (model).
- **Tarayıcıda doğrulandı (1366x768):**
  - Yükleme, iş listesi, "Adım 1/6: Mükerrer kayıtlar siliniyor…" ilerlemesi.
  - Üç onay ve kontrol özeti (6/6).
  - Hakediş 804.906,19 / 900.952,39 / 1.705.858,58; Türkçe sayı biçimi.
- **Ardışık 3 tam koşu (son kod):** Her koşuda hızlı 114/114 ve model 27/27 (~7,5 dk). Döngü durdu.

## Kalan sınırlar (dürüst not)
- **Model kararlılığı:** Kararlılık, deterministik korumalara dayanıyor; qwen3:8b'nin kendisi zaman zaman yanlış
  parametre veriyor. Testlerde görülen her yanlış yol (KDV dahil sütun, tırnaklı değer, uydurma süzme, yanlış araç,
  tekrarlı hedef) için koruma ve regresyon testi var. Görülmemiş yeni ifade türlerinde model yine hata yapabilir;
  bu durumda asistan "yapamadım" der veya onay ekranında ne değişeceğini gösterir.
- **Erişilebilirlik:** Streamlit'in gizli erişilebilirlik etiketleri değiştirilemiyor.
- **Excel çıktısı:** Grafik ve resim içeren orijinal dosyalarda openpyxl bu nesneleri koruyamaz.
- **Yeni tutarlar:** Hakediş, dağıtım ve tevkifat değerleri değer olarak yazılıyor (Python hesabı, kuruş
  yuvarlamalı); toplam satırları `=SUM` formülü.
- **Durdur:** Düğme o anki model çağrısı bitince durur; çağrının ortasında kesmez.
