"""Uygulama ayarları. Ortam değişkenleriyle değiştirilebilir."""
import os
from pathlib import Path

PROJE_KOKU = Path(__file__).resolve().parent.parent

OLLAMA_HOST = os.getenv("OLLAMA_HOST", "http://localhost:11434")
MODEL = os.getenv("MUHASEBE_MODEL", "qwen3:8b")
# Bir talimat için modelin en fazla kaç araç çağrısı turu yapabileceği
MAKS_AJAN_ADIMI = int(os.getenv("MUHASEBE_MAKS_ADIM", "30"))
# Modelin bağlam penceresi (token). 8 GB ekran kartında bir kısmı işlemciye taşar ve yavaşlar; hız için README'deki
# Ollama bellek ayarı açılabilir ya da bu değer düşürülebilir (12288 karta daha çok sığar).
BAGLAM = int(os.getenv("MUHASEBE_BAGLAM", "28000"))
# Modelin "düşünme" modu: daha iyi plan, ama daha yavaş.
DUSUNME = os.getenv("MUHASEBE_DUSUNME", "0") == "1"
# Görsel (fotoğraf, ekran görüntüsü, taranmış PDF) okumak için yerel görsel model
GORSEL_MODEL = os.getenv("MUHASEBE_GORSEL_MODEL", "qwen2.5vl:7b")
# Tek bir model çağrısı için en fazla bekleme (saniye)
ZAMAN_ASIMI = int(os.getenv("MUHASEBE_ZAMAN_ASIMI", "300"))
# Sohbet geçmişinden modele verilen son tur sayısı
GECMIS_TUR = int(os.getenv("MUHASEBE_GECMIS_TUR", "8"))
# Sayfa yenilenince çalışmanın geri yüklenmesi için kayıt klasörü. Bilerek OneDrive DIŞINDA (kullanıcı klasörü):
# veriler buluta senkronize olmasın.
KAYIT_KLASORU = Path(os.getenv("MUHASEBE_KAYIT_KLASORU", str(Path.home() / ".muhasebe_asistani")))
