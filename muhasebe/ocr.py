"""Taranmış PDF ve görsellerden metin okuma (OCR), tamamen yerel.

Öncelik: Windows'un yerleşik OCR motoru (Türkçe dil paketiyle, internet gerektirmez). Bulunamazsa Ollama'daki
yerel görsel model (gorsel.py) denenir.
"""
from __future__ import annotations

import io
import subprocess
import sys
import tempfile
from pathlib import Path

from .yardimci import AracHatasi

_BETIK = Path(__file__).with_name("ocr_windows.ps1")


def windows_ocr_var_mi() -> bool:
    return sys.platform == "win32" and _BETIK.exists()


def _png(veri: bytes, en_az: int = 1800) -> bytes:
    """Windows OCR küçük yazıda zayıf; görseli okunur boyuta büyütür (en fazla 4000 piksel)."""
    from PIL import Image

    resim = Image.open(io.BytesIO(veri))
    resim.load()
    if resim.mode not in ("RGB", "L"):
        resim = resim.convert("RGB")
    uzun = max(resim.size)
    if uzun < en_az:
        oran = en_az / uzun
        resim = resim.resize((int(resim.width * oran), int(resim.height * oran)))
    elif uzun > 4000:
        resim.thumbnail((4000, 4000))
    cikti = io.BytesIO()
    resim.save(cikti, format="PNG")
    return cikti.getvalue()


def windows_ocr(goruntuler: list[bytes], dil: str = "tr", zaman_asimi: int = 180) -> list[str]:
    """Her görsel için okunan metni döner."""
    with tempfile.TemporaryDirectory() as klasor:
        yollar = []
        for i, g in enumerate(goruntuler):
            yol = Path(klasor) / f"sayfa_{i + 1}.png"
            yol.write_bytes(_png(g))
            yollar.append(str(yol))
        try:
            sonuc = subprocess.run(
                ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(_BETIK), "-Dil", dil,
                 *yollar],
                capture_output=True, timeout=zaman_asimi, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except (OSError, subprocess.TimeoutExpired) as e:
            raise AracHatasi(f"Görseldeki yazı okunamadı (Windows OCR): {e}") from e
    cikti = sonuc.stdout.decode("utf-8", errors="replace")
    if sonuc.returncode != 0 or "===SAYFA===" not in cikti:
        hata = sonuc.stderr.decode("utf-8", errors="replace").strip().splitlines()
        raise AracHatasi("Görseldeki yazı okunamadı (Windows OCR). " + (hata[0] if hata else ""))
    sayfalar = cikti.split("===SAYFA===")[1:]
    return [s.strip() for s in sayfalar]


def pdf_sayfa_goruntuleri(veri: bytes, en_fazla_sayfa: int = 20, cozunurluk: int = 200) -> list[bytes]:
    import pdfplumber

    goruntuler = []
    with pdfplumber.open(io.BytesIO(veri)) as pdf:
        for sayfa in pdf.pages[:en_fazla_sayfa]:
            cikti = io.BytesIO()
            sayfa.to_image(resolution=cozunurluk).original.save(cikti, format="PNG")
            goruntuler.append(cikti.getvalue())
    return goruntuler


def metni_oku(goruntuler: list[bytes]) -> tuple[str, str]:
    """(metin, yöntem). Önce Windows OCR, olmazsa yerel görsel model."""
    hatalar = []
    if windows_ocr_var_mi():
        try:
            sayfalar = windows_ocr(goruntuler)
            if any(s.strip() for s in sayfalar):
                metin = "\n\n".join(f"[Sayfa {i}]\n{s}" if len(sayfalar) > 1 else s
                                    for i, s in enumerate(sayfalar, start=1))
                return metin, "Windows OCR"
        except AracHatasi as e:
            hatalar.append(str(e))
    from . import gorsel

    if gorsel.model_hazir_mi():
        return gorsel._goruntu_metni([gorsel._kucult(g) for g in goruntuler], gorsel.config.OLLAMA_HOST), \
            "yerel görsel model"
    raise AracHatasi("Görseldeki yazı okunamadı. " + " ".join(hatalar))
