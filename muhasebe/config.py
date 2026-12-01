"""Uygulama ayarları. Ortam değişkenleriyle değiştirilebilir."""
import os
from pathlib import Path

PROJE_KOKU = Path(__file__).resolve().parent.parent
TARIF_KLASORU = Path(os.getenv("MUHASEBE_TARIF_KLASORU", PROJE_KOKU / "recipes"))
CIKTI_KLASORU = Path(os.getenv("MUHASEBE_CIKTI_KLASORU", PROJE_KOKU / "cikti"))

OLLAMA_HOST = os.getenv("OLLAMA_HOST", "http://localhost:11434")
# 16 GB RAM için 7-8B, 4-bit model önerilir. Ayarlardan değiştirilebilir.
MODEL = os.getenv("MUHASEBE_MODEL", "qwen3:8b")
MAKS_AJAN_ADIMI = int(os.getenv("MUHASEBE_MAKS_ADIM", "12"))
# Modelin "düşünme" modu. CPU'da çok yavaşlattığı için varsayılan kapalı.
DUSUNME = os.getenv("MUHASEBE_DUSUNME", "0") == "1"
