# Muhasebe Excel Asistanı

Muhasebe personelinin Excel dosyalarını **Türkçe talimatla** düzenleyen, **tamamen yerel** çalışan,
agentic bir yapay zeka uygulaması. Veri bilgisayardan dışarı çıkmaz.

## Nasıl çalışır?

- **Tarifler** (`recipes/*.yaml`): Standart işlemler kayıtlı adımlar olarak durur. Tarifi seçip uygulamak
  yapay zeka gerektirmez; hızlıdır ve her seferinde aynı sonucu verir.
- **Türkçe talimat**: Yerel model (Ollama) talimatı adımlara böler ve araçları çağırır.
  Sonuç beğenilirse "Tarif olarak kaydet" ile kalıcı hale gelir. Mevcut bir tarif de talimatla güncellenebilir.
- **Araçlar** (`muhasebe/tools.py`): Tüm hesaplar burada, sabit Python koduyla yapılır. Model rakam üretmez.
- Orijinal dosya değişmez; sonuç yeni bir `.xlsx` olarak indirilir.

## Kurulum (Windows)

1. Python 3.11+ ve [Ollama](https://ollama.com) kurun, ardından modeli indirin:
   ```powershell
   ollama pull qwen3:8b
   ```
2. Sanal ortamı **kısa bir yolda** oluşturun (OneDrive yolu çok uzun olduğu için pip kurulumu yarım kalabilir):
   ```powershell
   python -m venv C:\venvs\muhasebe
   C:\venvs\muhasebe\Scripts\python -m pip install -r requirements.txt
   ```
3. Çalıştırın:
   ```powershell
   C:\venvs\muhasebe\Scripts\python -m streamlit run app.py
   ```

Test verisi: `python scripts/ornek_veri_olustur.py` → `ornek_veriler/ornek_muhasebe.xlsx`.
Testler: `python -m pytest`.

## Birden fazla dosya (mutabakat, birleştirme, DÜŞEYARA)

Soldaki **Karşılaştırma dosyaları** alanına bir veya daha fazla dosya yükleyin (sırayla `dosya2`, `dosya3`...).
Ana dosya *bizim kayıtlar*, diğerleri *karşı taraf* kabul edilir. **🔀 Karşılaştır** sekmesinden veya Türkçe talimatla:

- **Mutabakat:** Cari ekstre, banka ekstresi, e-fatura listesi karşılaştırması. Önce fatura/belge no ile, anahtar yoksa
  tutar + tarih toleransıyla eşleştirir. Her satıra *Eşleşti / Tarih farkı / Tutar farkı / Sadece bizde /
  Sadece karşı tarafta* yazılır; indirilen Excel'de **Özet** ve her durum için ayrı sayfa olur.
- **Alt alta birleştir:** Şube/ay dosyalarını tek tabloda toplar.
- **Bilgi getir:** DÜŞEYARA gibi; örneğin hesap kodundan hesap adını getirir.

Deneme dosyası: `python scripts/ornek_ekstre_olustur.py` → `ornek_veriler/ornek_cari_ekstre_anadolu.xlsx`
(bilerek 1 tutar farkı, 1 tarih farkı, 1 eksik ve 1 fazla fatura içerir).

Toplam satırı tabloda saklanmaz; her gösterimde/indirmede güncel veriden hesaplanır, bu yüzden sıralama ve
filtreden sonra da en altta ve doğru kalır.

## Ayarlar (ortam değişkenleri)

| Değişken | Varsayılan |
|---|---|
| `MUHASEBE_MODEL` | `qwen3:8b` |
| `OLLAMA_HOST` | `http://localhost:11434` |
| `MUHASEBE_TARIF_KLASORU` | `recipes/` |
| `MUHASEBE_MAKS_ADIM` | `12` |
| `MUHASEBE_DUSUNME` | `0` (1 yapılırsa model "düşünür"; daha yavaş) |

## Yeni araç eklemek

`muhasebe/tools.py` içinde bir fonksiyon yazıp `@arac(ad, açıklama, parametreler, zorunlu)` ile kaydedin.
Model onu otomatik olarak görür.
