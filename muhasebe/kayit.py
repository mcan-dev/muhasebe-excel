"""Çalışmanın bilgisayara kaydedilmesi: sayfa yenilense veya tarayıcı kapansa da kaldığınız yerden devam edilir.

Kayıt yalnızca bu bilgisayarda, kullanıcı klasöründe tutulur (OneDrive dışında); hiçbir yere gönderilmez.
"Yeni iş başlat" kaydı siler.
"""
from __future__ import annotations

import os
import pickle
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

from . import config

SURUM = 1


def _dosya(klasor: Path | None = None) -> Path:
    return (klasor or config.KAYIT_KLASORU) / "son_calisma.pkl"


def kaydet(oturum, ek: dict[str, Any] | None = None, klasor: Path | None = None) -> datetime | None:
    """Oturumu atomik olarak yazar (önce geçici dosya, sonra yer değiştirme). Hata olursa sessizce geçer."""
    hedef = _dosya(klasor)
    try:
        hedef.parent.mkdir(parents=True, exist_ok=True)
        zaman = datetime.now()
        veri = pickle.dumps({"surum": SURUM, "zaman": zaman, "oturum": oturum, "ek": ek or {}},
                            protocol=pickle.HIGHEST_PROTOCOL)
        with tempfile.NamedTemporaryFile(dir=hedef.parent, delete=False, suffix=".tmp") as f:
            f.write(veri)
            gecici = f.name
        os.replace(gecici, hedef)
        return zaman
    except Exception:  # noqa: BLE001 - kayıt yapılamazsa uygulama çalışmaya devam eder
        return None


def yukle(klasor: Path | None = None) -> tuple[Any, dict[str, Any], datetime] | None:
    """(oturum, ek bilgiler, kayıt zamanı) ya da kayıt yoksa/okunamazsa None."""
    hedef = _dosya(klasor)
    if not hedef.exists():
        return None
    try:
        veri = pickle.loads(hedef.read_bytes())
        if veri.get("surum") != SURUM:
            return None
        return veri["oturum"], veri.get("ek", {}), veri.get("zaman")
    except Exception:  # noqa: BLE001 - eski/bozuk kayıt: yok say
        return None


def sil(klasor: Path | None = None) -> None:
    try:
        _dosya(klasor).unlink(missing_ok=True)
    except OSError:
        pass
