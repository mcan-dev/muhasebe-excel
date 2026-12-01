"""Tarifler: kaydedilmiş, tekrar kullanılabilir işlem adımları (YAML)."""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from . import config
from .tools import Oturum, calistir


def _dosya_adi(ad: str) -> str:
    tablo = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
    return re.sub(r"[^a-z0-9]+", "_", ad.translate(tablo).lower()).strip("_") or "tarif"


def listele(klasor: Path = config.TARIF_KLASORU) -> list[dict[str, Any]]:
    klasor.mkdir(parents=True, exist_ok=True)
    tarifler = []
    for yol in sorted(klasor.glob("*.yaml")):
        veri = yaml.safe_load(yol.read_text(encoding="utf-8")) or {}
        veri["_dosya"] = yol
        tarifler.append(veri)
    return tarifler


def kaydet(ad: str, adimlar: list[dict], aciklama: str = "", bicimler: dict | None = None,
           klasor: Path = config.TARIF_KLASORU) -> Path:
    klasor.mkdir(parents=True, exist_ok=True)
    yol = klasor / f"{_dosya_adi(ad)}.yaml"
    veri = {
        "ad": ad,
        "aciklama": aciklama,
        "guncelleme": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "adimlar": adimlar,
    }
    yol.write_text(yaml.safe_dump(veri, allow_unicode=True, sort_keys=False), encoding="utf-8")
    return yol


def uygula(tarif: dict, df: pd.DataFrame, ekler: dict | None = None, ek_adlari: dict | None = None) -> Oturum:
    """Tarifi yapay zeka olmadan, adım adım uygular. `ekler`: karşılaştırma dosyaları (dosya2, dosya3...)."""
    oturum = Oturum(df=df.copy(), ekler=dict(ekler or {}), ek_adlari=dict(ek_adlari or {}))
    for i, adim in enumerate(tarif.get("adimlar", []), start=1):
        try:
            calistir(oturum, adim["arac"], adim.get("parametreler", {}))
        except Exception as e:
            raise RuntimeError(f"Tarifin {i}. adımı ({adim.get('arac')}) başarısız: {e}") from e
    return oturum


def adimlari_metne_cevir(adimlar: list[dict]) -> str:
    return "\n".join(f"{i}. {a['arac']} {a.get('parametreler', {})}" for i, a in enumerate(adimlar, 1)) or "(boş)"
