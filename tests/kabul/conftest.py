"""Kabul testleri için ortak yardımcılar.

Beklenen değerler kabul şartnamesinden (K4–K7) alınmıştır; uygulama kodunda gömülü değildir.
İkinci veri setinin beklenen değerleri, bu dosyadaki bağımsız basit referans hesapla bulunur.
"""
from __future__ import annotations

import io
import re
import sys
import tempfile
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
VERI = KOK / "tests" / "kabul" / "veri"
sys.path.insert(0, str(KOK))
sys.path.insert(0, str(KOK / "scripts"))


def _veri_hazirla() -> None:
    gerekli = ["giderler_2026.xlsx", "talimat_yazisi.docx", "talimat_yazisi.pdf", "talimat_yazisi_taranmis.pdf",
               "ikinci_set.xlsx", "ikinci_set_yazisi.docx", "buyuk_5000.xlsx"]
    if not all((VERI / g).exists() for g in gerekli):
        import kabul_verisi_olustur
        kabul_verisi_olustur.main()


_veri_hazirla()


def dosya(ad: str) -> bytes:
    return (VERI / ad).read_bytes()


def oturum(*dosyalar: str):
    from muhasebe.oturum import Oturum

    o = Oturum()
    for d in dosyalar:
        o.dosya_ekle(d, dosya(d))
    return o


def onaylari_ver(o, tur, en_fazla: int = 20):
    """Asistan onay istedikçe (silme, taşıma, plan) muhasebeci gibi 'Onayla'ya basar."""
    turlar = [tur]
    for _ in range(en_fazla):
        if not o.bekleyen:
            break
        turlar.append(o.onayla())
    return turlar


def para(x) -> Decimal:
    return Decimal(str(x)).quantize(Decimal("0.01"), ROUND_HALF_UP)


def tr(d) -> str:
    """Decimal → '1.234,56'"""
    return f"{para(d):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def excel_degerleri(veri: bytes) -> dict[str, dict[str, object]]:
    """İndirilen Excel'deki tüm hücre değerleri; formüller pycel ile hesaplanır. {sayfa: {A1: değer}}"""
    from openpyxl import load_workbook
    from pycel import ExcelCompiler

    with tempfile.TemporaryDirectory() as k:
        yol = Path(k) / "cikti.xlsx"
        yol.write_bytes(veri)
        wb = load_workbook(yol)
        xc = ExcelCompiler(filename=str(yol))
        sonuc = {}
        for ws in wb.worksheets:
            hucreler = {}
            for satir in ws.iter_rows():
                for h in satir:
                    if h.value is None:
                        continue
                    if isinstance(h.value, str) and h.value.startswith("="):
                        try:
                            hucreler[h.coordinate] = xc.evaluate(f"'{ws.title}'!{h.coordinate}")
                        except Exception as e:  # noqa: BLE001
                            hucreler[h.coordinate] = f"#HATA {e}"
                    else:
                        hucreler[h.coordinate] = h.value
            sonuc[ws.title] = hucreler
        return sonuc


def sayilari_cikar(metin: str) -> list[Decimal]:
    """Metindeki Türkçe biçimli tutarlar (1.234,56 / 85.000,00 / 71.100)."""
    bulunan = []
    for m in re.finditer(r"(?<![\d.,/-])(\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+,\d{2})(?![\d/])", metin):
        s = m.group(1).replace(".", "").replace(",", ".")
        bulunan.append(para(s))
    return bulunan


# --------------------------------------------------------------------------- #
# İkinci veri seti için bağımsız referans hesap (K15)
# --------------------------------------------------------------------------- #
def ikinci_set_beklenen() -> dict:
    import kabul_verisi_olustur as k

    satirlar = []
    gorulen = set()
    for t, no, firma, proje, tip, tutar, oran in k.IKINCI_SET:
        anahtar = (t, no, firma, proje, tip, str(tutar), oran)
        if anahtar in gorulen:
            continue
        gorulen.add(anahtar)
        tutar = Decimal(tutar.replace(".", "").replace(",", ".")) if isinstance(tutar, str) else Decimal(str(tutar))
        satirlar.append(dict(no=no, proje=proje, tip=tip, tutar=tutar, oran=Decimal(str(oran))))
    kabul_edilmeyen = [s["no"] for s in satirlar if s["tip"] == "Temsil Ağırlama"]
    satirlar = [s for s in satirlar if s["tip"] != "Temsil Ağırlama"]
    projeler = ["ASL-10", "ASL-20"]
    personel = {p: sum(s["tutar"] for s in satirlar if s["proje"] == p and s["tip"] == "Personel") for p in projeler}
    genel = sum(s["tutar"] for s in satirlar if s["proje"] == "GENEL")
    oncesi = {p: sum(s["tutar"] for s in satirlar if s["proje"] == p) for p in projeler}
    pay = {}
    for p in projeler:
        pay[p] = para(genel * personel[p] / sum(personel.values()))
    pay[projeler[-1]] = para(genel) - sum(pay[p] for p in projeler[:-1])  # kuruş farkı son projeye
    sonrasi = {p: para(oncesi[p] + pay[p]) for p in projeler}
    tevkifat = {s["no"]: para(s["tutar"] * s["oran"] * Decimal("0.7")) for s in satirlar
                if s["tip"] in ("Hizmet", "Danışmanlık")}
    hakedis = {}
    for p in projeler:
        gy = para(sonrasi[p] * Decimal("0.05"))
        ara = sonrasi[p] + gy
        kar = para(ara * Decimal("0.12"))
        hakedis[p] = para(ara + kar)
    return dict(kalan_satir=len(satirlar) + len(kabul_edilmeyen), kabul_edilmeyen=kabul_edilmeyen, oncesi=oncesi,
                pay=pay, sonrasi=sonrasi, tevkifat=tevkifat, tevkifat_toplam=sum(tevkifat.values()), hakedis=hakedis,
                hakedis_toplam=sum(hakedis.values()))


@pytest.fixture
def veri_klasoru() -> Path:
    return VERI
