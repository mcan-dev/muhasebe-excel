"""Görsellerden (fotoğraf, ekran görüntüsü, taranmış sayfa) metin ve tablo okuma.

Ana model (qwen3) görsel göremez; bu iş için Ollama'daki yerel bir görsel model kullanılır
(varsayılan qwen2.5vl:7b). Görsel bilgisayardan dışarı çıkmaz.
"""
from __future__ import annotations

import io
import re

import pandas as pd

from . import config
from .calisma import Belge
from .yardimci import AracHatasi

GORSEL_UZANTILARI = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

_ISTEM = (
    "Bu görsel bir muhasebe/resmi yazı belgesi, tablo veya ekran görüntüsü olabilir. İçindeki TÜM metni okuyup aynen "
    "yaz. Tabloları Markdown tablosu olarak ver (ilk satır başlık, | ile ayrılmış). Rakamları, tarihleri, kodları ve "
    "Türkçe karakterleri birebir kopyala; tahmin etme, özetleme, yorum ekleme. Okunamayan yere [okunamadı] yaz."
)


def model_hazir_mi(host: str = config.OLLAMA_HOST) -> bool:
    try:
        import ollama

        adlar = [m.model for m in ollama.Client(host=host).list().models]
    except Exception:  # noqa: BLE001
        return False
    return config.GORSEL_MODEL in adlar or any(a.split(":")[0] == config.GORSEL_MODEL for a in adlar)


def _goruntu_metni(goruntuler: list[bytes], host: str) -> str:
    import ollama

    if not model_hazir_mi(host):
        raise AracHatasi(
            f"Görselleri okumak için yerel görsel model ({config.GORSEL_MODEL}) yüklü değil. Bilgisayarda bir kez "
            f"şu komut çalıştırılmalı: ollama pull {config.GORSEL_MODEL}")
    istemci = ollama.Client(host=host, timeout=config.ZAMAN_ASIMI)
    parcalar = []
    for i, g in enumerate(goruntuler, start=1):
        yanit = istemci.chat(model=config.GORSEL_MODEL, options={"temperature": 0, "num_ctx": 8192},
                             messages=[{"role": "user", "content": _ISTEM, "images": [g]}])
        metin = (yanit.message.content or "").strip()
        parcalar.append(f"--- Sayfa {i} ---\n{metin}" if len(goruntuler) > 1 else metin)
    return "\n\n".join(parcalar)


def _kucult(veri: bytes, en_fazla: int = 1600) -> bytes:
    """Çok büyük fotoğrafları modele göndermeden önce küçültür (hız ve bellek için)."""
    from PIL import Image

    resim = Image.open(io.BytesIO(veri))
    resim.load()
    if resim.mode not in ("RGB", "L"):
        resim = resim.convert("RGB")
    if max(resim.size) > en_fazla:
        resim.thumbnail((en_fazla, en_fazla))
    cikti = io.BytesIO()
    resim.save(cikti, format="PNG")
    return cikti.getvalue()


def gorsel_oku(ad: str, veri: bytes, host: str = config.OLLAMA_HOST) -> Belge:
    try:
        hazir = _kucult(veri)
    except Exception as e:  # noqa: BLE001
        raise AracHatasi(f"{ad} görsel olarak açılamadı: {e}") from e
    metin = _goruntu_metni([hazir], host)
    return Belge(ad=ad, tur="gorsel", metin=metin, tablolar=markdown_tablolari(metin), gorsel=hazir)


def taranmis_pdf_oku(veri: bytes, en_fazla_sayfa: int = 10, host: str = config.OLLAMA_HOST) -> tuple[str, list]:
    """Metni olmayan (taranmış) PDF sayfalarını görsel modelle okur."""
    import pdfplumber

    goruntuler = []
    with pdfplumber.open(io.BytesIO(veri)) as pdf:
        for sayfa in pdf.pages[:en_fazla_sayfa]:
            cikti = io.BytesIO()
            sayfa.to_image(resolution=150).original.save(cikti, format="PNG")
            goruntuler.append(_kucult(cikti.getvalue()))
    metin = _goruntu_metni(goruntuler, host)
    return metin, markdown_tablolari(metin)


_AYRAC = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")


def markdown_tablolari(metin: str) -> list[pd.DataFrame]:
    """Model çıktısındaki | ile ayrılmış Markdown tablolarını DataFrame'e çevirir."""
    tablolar, blok = [], []

    def bitir():
        satirlar = [s for s in blok if not _AYRAC.match(s)]
        if len(satirlar) >= 2:
            hucreler = [[h.strip() for h in s.strip().strip("|").split("|")] for s in satirlar]
            genislik = len(hucreler[0])
            basliklar, gorulen = [], {}
            for i, b in enumerate(hucreler[0]):
                b = b.replace("**", "") or f"Sütun {i + 1}"
                gorulen[b] = gorulen.get(b, 0) + 1
                basliklar.append(b if gorulen[b] == 1 else f"{b} ({gorulen[b]})")
            veri = [(r + [""] * genislik)[:genislik] for r in hucreler[1:]]
            tablolar.append(pd.DataFrame(veri, columns=basliklar))
        blok.clear()

    for satir in metin.splitlines():
        if satir.strip().startswith("|") or (satir.count("|") >= 2 and blok):
            blok.append(satir)
        elif blok:
            bitir()
    if blok:
        bitir()
    return tablolar
