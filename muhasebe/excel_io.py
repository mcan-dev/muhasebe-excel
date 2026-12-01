"""Excel okuma/yazma. Orijinal dosya asla değiştirilmez."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BICIM_KODLARI = {
    "para": '#,##0.00 "₺"',
    "sayi": "#,##0.00",
    "yuzde": "0.00%",
    "tarih": "DD.MM.YYYY",
}


def sayfalari_listele(kaynak) -> list[str]:
    return pd.ExcelFile(kaynak).sheet_names


def oku(kaynak, sayfa: str | int = 0, baslik_satiri: int = 0) -> pd.DataFrame:
    df = pd.read_excel(kaynak, sheet_name=sayfa, header=baslik_satiri)
    df.columns = [str(c).strip() for c in df.columns]
    return df


_YASAK_KARAKTERLER = str.maketrans({c: "_" for c in '[]:*?/\\'})


def yaz(df: pd.DataFrame, bicimler: dict[str, str] | None = None, hedef: str | Path | None = None) -> bytes:
    """Tabloyu biçimlendirilmiş .xlsx olarak yazar; hedef verilirse dosyaya da kaydeder."""
    return yaz_sayfalar({"Sonuç": df}, bicimler, hedef)


def yaz_sayfalar(sayfalar: dict[str, pd.DataFrame], bicimler: dict[str, str] | None = None,
                 hedef: str | Path | None = None) -> bytes:
    """Birden fazla sayfayı (Sonuç, Özet, mutabakat durumları...) tek .xlsx dosyasına yazar."""
    bicimler = bicimler or {}
    tampon = BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as yazici:
        for ad, df in sayfalar.items():
            ad = str(ad).translate(_YASAK_KARAKTERLER)[:31]
            df.to_excel(yazici, index=False, sheet_name=ad)
            _sayfayi_bicimle(yazici.sheets[ad], df, bicimler)
    veri = tampon.getvalue()
    if hedef:
        Path(hedef).parent.mkdir(parents=True, exist_ok=True)
        Path(hedef).write_bytes(veri)
    return veri


def _sayfayi_bicimle(ws, df: pd.DataFrame, bicimler: dict[str, str]) -> None:
    para_benzeri = {"Fark", "Bizdeki tutar", "Karşıdaki tutar"}
    for hucre in ws[1]:
        hucre.font = Font(bold=True)
        hucre.fill = PatternFill("solid", fgColor="DDEBF7")
    for i, sutun in enumerate(df.columns, start=1):
        harf = get_column_letter(i)
        bicim = bicimler.get(sutun) or ("para" if sutun in para_benzeri and bicimler else "")
        kod = BICIM_KODLARI.get(bicim)
        if kod:
            for hucre in ws[harf][1:]:
                hucre.number_format = kod
        uzunluk = max([len(str(sutun))] + [len(str(v)) for v in df[sutun].head(200)])
        ws.column_dimensions[harf].width = min(max(uzunluk + 2, 10), 50)
    ws.freeze_panes = "A2"
