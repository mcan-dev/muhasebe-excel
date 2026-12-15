"""Tüm testler için: uygulamanın çalışma kaydı kullanıcının gerçek kayıt klasörüne değil geçici klasöre yazılır."""
import tempfile
from pathlib import Path

from muhasebe import config

config.KAYIT_KLASORU = Path(tempfile.mkdtemp(prefix="muhasebe_test_kayit_"))
