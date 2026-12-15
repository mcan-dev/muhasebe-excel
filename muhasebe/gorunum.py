"""Ekranda tablo gösterimi için biçim kararları (Türkçe sayı biçimi, oran sütunları).

Biçimlendiriciler her türlü hücre değerine dayanıklıdır: boş hücre boş, metin olduğu gibi görünür; hiçbir değer
ekranı bozamaz.
"""
from __future__ import annotations

import numbers

import pandas as pd


def _bos_mu(v) -> bool:
    try:
        return v is None or v == "" or bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def turkce_sayi(v) -> str:
    """1234567.891 → '1.234.567,89'; boş → ''; sayı değilse olduğu gibi"""
    if _bos_mu(v):
        return ""
    if isinstance(v, numbers.Number) and not isinstance(v, bool):
        try:
            return f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        except (TypeError, ValueError):
            pass
    return str(v)


def oran_mi(df: pd.DataFrame, sutun: str) -> bool:
    """KDV Oranı / KDV % gibi oran sütunu mu? Adında '%' geçen tutar sütunları (ör. 'Kâr (%10)') oran değildir."""
    if not ("oran" in str(sutun).lower() or "%" in str(sutun)):
        return False
    dolu = pd.to_numeric(df[sutun], errors="coerce").dropna()
    return dolu.empty or dolu.abs().max() <= 100


def oran_gosterimi(v) -> str:
    if _bos_mu(v):
        return ""
    if isinstance(v, numbers.Number) and not isinstance(v, bool):
        try:
            return f"{float(v):.4g}".replace(".", ",")
        except (TypeError, ValueError):
            pass
    return str(v)
