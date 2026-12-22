"""Çalışma klasörü: klasör seçimi, dosya listesi, mesajda anılan dosyayı bulma ve güvenli yazma.

Asistan, seçilen klasördeki dosyalar üzerinde doğrudan çalışır. Klasöre yedek dosyası yazılmaz: geri alma için
önceki haller uygulamanın kendi kaydında tutulur (oturum.py, calisma.py).
"""
from __future__ import annotations

import os
import re
import subprocess
import sys
from pathlib import Path

from . import config

TABLO_UZANTILARI = {".xlsx", ".xlsm", ".xls", ".csv"}
YAZILABILIR = {".xlsx", ".xlsm"}
BELGE_UZANTILARI = {".pdf", ".docx", ".txt", ".png", ".jpg", ".jpeg", ".webp", ".bmp"}
SON_KLASOR_DOSYASI = "son_klasor.txt"

_ASCII = str.maketrans("çğıöşüâîûÇĞİÖŞÜÂÎÛ", "cgiosuaiucgiosuaiu")


class DosyaKilitli(Exception):
    """Dosya başka bir programda (çoğunlukla Excel'de) açık olduğu için yazılamadı."""


# --------------------------------------------------------------------------- #
# Klasör ve dosyalar
# --------------------------------------------------------------------------- #
def dosyalari_listele(klasor: Path) -> list[Path]:
    """Klasörün kendisindeki (alt klasörler hariç) desteklenen dosyalar, ada göre sıralı."""
    try:
        ogeler = list(Path(klasor).iterdir())
    except OSError:
        return []
    return sorted((p for p in ogeler if p.is_file() and not p.name.startswith(("~$", "."))
                   and p.suffix.lower() in TABLO_UZANTILARI | BELGE_UZANTILARI), key=lambda p: p.name.lower())


def tablo_mu(yol: Path | str) -> bool:
    return Path(yol).suffix.lower() in TABLO_UZANTILARI


def disk_durumu(yol: Path) -> tuple[int, int] | None:
    try:
        st = Path(yol).stat()
    except OSError:
        return None
    return st.st_mtime_ns, st.st_size


def sadelestir(metin: str) -> str:
    """Eşleştirme için: Türkçe harfler sadeleşir, küçük harf, '_ - .' boşluk olur."""
    metin = str(metin).replace("I", "ı").replace("İ", "i").lower().translate(_ASCII)
    return re.sub(r"\s+", " ", re.sub(r"[_\-.,;:!?()'\"“”]", " ", metin)).strip()


def _kelimeler(metin: str) -> list[str]:
    return sadelestir(metin).split()


def anilan_dosyalar(metin: str, dosyalar: list[Path]) -> list[Path]:
    """Mesajda adı geçen dosyalar. 'giderler_2026.xlsx', 'giderler 2026' ya da yalnızca bu dosyaya özgü bir kelime
    ('giderlerdeki', 'mutabakat dosyası') yeterlidir."""
    mesaj = f" {sadelestir(metin)} "
    mesaj_kelimeleri = mesaj.split()
    sonuc: list[Path] = []
    # Her dosyaya özgü kelimeler (klasördeki başka bir dosyanın adında geçmeyen, 4+ harfli, sayı olmayan)
    kelime_sayisi: dict[str, int] = {}
    for d in dosyalar:
        for k in set(_kelimeler(d.stem)):
            kelime_sayisi[k] = kelime_sayisi.get(k, 0) + 1
    for d in dosyalar:
        tam = sadelestir(d.stem)
        if tam and (f" {tam} " in mesaj or f" {sadelestir(d.name)} " in mesaj):
            sonuc.append(d)
            continue
        ozgu = [k for k in _kelimeler(d.stem) if len(k) >= 4 and not k.isdigit() and kelime_sayisi.get(k) == 1]
        if any(m.startswith(k) for k in ozgu for m in mesaj_kelimeleri):
            sonuc.append(d)
    # 'bakanlık yazısı taranmış' hem bakanlik_yazisi hem bakanlik_yazisi_taranmis'e uyar: daha ayrıntılı ad kazanır
    kelimeler = {d: set(_kelimeler(d.stem)) for d in sonuc}
    sonuc = [d for d in sonuc if not any(kelimeler[d] < kelimeler[e] for e in sonuc)]
    # 'bakanlik_yazisi.docx' uzantısıyla yazıldıysa aynı adlı .pdf açılmasın
    tam_adlar = {d.stem for d in sonuc if f" {sadelestir(d.name)} " in mesaj}
    return [d for d in sonuc if d.stem not in tam_adlar or f" {sadelestir(d.name)} " in mesaj]


# --------------------------------------------------------------------------- #
# Yazma
# --------------------------------------------------------------------------- #
def guvenli_yaz(yol: Path, veri: bytes) -> None:
    """Önce geçici dosyaya yazar, sonra yerine koyar: yarım kalan yazma dosyayı bozmaz."""
    yol = Path(yol)
    gecici = yol.with_name(f".{yol.name}.yaziliyor")
    try:
        gecici.write_bytes(veri)
        os.replace(gecici, yol)
    except PermissionError as e:
        raise DosyaKilitli(str(yol)) from e
    finally:
        if gecici.exists():
            try:
                gecici.unlink()
            except OSError:
                pass


# --------------------------------------------------------------------------- #
# Klasör seçimi
# --------------------------------------------------------------------------- #
_SECICI = (
    "import sys, tkinter as tk\n"
    "from tkinter import filedialog\n"
    "r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True)\n"
    "p = filedialog.askdirectory(title='Çalışma klasörünü seçin', initialdir=sys.argv[1] or None, parent=r)\n"
    "sys.stdout.write(p or '')\n"
)


def pencereyle_sec(baslangic: str | Path | None = None) -> Path | None:
    """Windows'un klasör seçme penceresini açar (uygulama yerel çalıştığı için pencere bu bilgisayarda açılır)."""
    try:
        sonuc = subprocess.run([sys.executable, "-c", _SECICI, str(baslangic or "")], capture_output=True,
                               timeout=900, env={**os.environ, "PYTHONIOENCODING": "utf-8"},
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError):
        return None
    yol = sonuc.stdout.decode("utf-8", "replace").strip()
    return Path(yol) if yol and Path(yol).is_dir() else None


def son_klasor() -> Path | None:
    dosya = config.KAYIT_KLASORU / SON_KLASOR_DOSYASI
    try:
        yol = Path(dosya.read_text(encoding="utf-8").strip())
    except OSError:
        return None
    return yol if yol.is_dir() else None


def son_klasoru_kaydet(klasor: Path | None) -> None:
    dosya = config.KAYIT_KLASORU / SON_KLASOR_DOSYASI
    try:
        config.KAYIT_KLASORU.mkdir(parents=True, exist_ok=True)
        if klasor is None:
            dosya.unlink(missing_ok=True)
        else:
            dosya.write_text(str(klasor), encoding="utf-8")
    except OSError:
        pass


def kilitli_mi(yol: Path) -> bool:
    """Dosya şu an yazılamıyor mu (çoğunlukla Excel'de açık)?"""
    try:
        with open(yol, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def programda_ac(yol: Path) -> bool:
    """Dosyayı bu bilgisayardaki varsayılan programda (Excel) açar."""
    try:
        os.startfile(yol)  # type: ignore[attr-defined]  # yalnızca Windows
    except (OSError, AttributeError):
        return False
    return True
