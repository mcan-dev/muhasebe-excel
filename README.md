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
