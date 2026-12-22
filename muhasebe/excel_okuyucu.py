"""Excel (.xlsx/.xlsm) okuyucu: tabloyu okurken orijinal dosyadaki yerini de kaydeder.

- Üstteki kurum/başlık satırları atlanır; sütun adlarının bulunduğu satır bulunur.
- Formüllü sütunlar (ör. KDV = F*G) ve şablon formülü kaydedilir; indirmede formüller korunur.
- Dosyada formülün hesaplanmış değeri yoksa (Excel'de kaydedilmemiş dosya) değer Python'da hesaplanır.
- Sayı sütunlarında metin olarak yazılmış tutarlar ("45.500,50") tanınıp sayıya çevrilir ve kaydedilir.
- Tablonun altındaki "TOPLAM" satırları veriye karışmaz; indirmede yeni veri aralığına göre yeniden yazılır.
"""
from __future__ import annotations

import ast
import io
import operator
import re
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .calisma import KaynakSayfa
from .yardimci import AracHatasi, _tek_sayi, kod_sutunu_mu

_HUCRE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")


def _formul_mu(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def baslik_satiri_bul(satirlar: list[tuple[int, list]]) -> int | None:
    """(excel_satır, değerler) listesinde sütun adlarının satırı: yeterince dolu ve çoğunlukla metin olan ilk satır."""
    ilk = satirlar[:30]
    doluluk = [sum(v is not None and str(v).strip() != "" for v in d) for _, d in ilk]
    if not doluluk or max(doluluk) == 0:
        return None
    esik = max(2, round(max(doluluk) * 0.6)) if max(doluluk) >= 2 else 1
    for (r, degerler), dolu in zip(ilk, doluluk):
        if dolu < esik:
            continue
        dolular = [v for v in degerler if v is not None and str(v).strip() != ""]
        metin = sum(isinstance(v, str) and not _formul_mu(v) and _tek_sayi(v) is None for v in dolular)
        if metin / len(dolular) >= 0.6:
            return r
    return ilk[0][0]


def _basliklar(ham: list) -> list[str]:
    sonuc: list[str] = []
    for i, b in enumerate(ham, start=1):
        if b is None or str(b).strip() == "":
            ad = f"Sütun {i}"
        elif isinstance(b, float) and b.is_integer():
            ad = str(int(b))
        elif hasattr(b, "strftime"):
            ad = b.strftime("%d.%m.%Y")
        else:
            ad = " ".join(str(b).split())
        aday, n = ad, 2
        while aday in sonuc:
            aday = f"{ad} ({n})"
            n += 1
        sonuc.append(aday)
    return sonuc


# --------------------------------------------------------------------------- #
# Basit formül hesaplayıcı (aynı satırdaki hücrelerle dört işlem); gerisi pycel
# --------------------------------------------------------------------------- #
_ISLEMLER = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}
_SABLON_ONBELLEK: dict[str, object] = {}


def _sablon(formul: str, satir: int):
    """'=F4*G4' (satır 4) → ('=F#*G#', çözülmüş ağaç). Başka satıra başvuran formüllerde None."""
    govde = formul[1:]
    if not re.fullmatch(r"[A-Z0-9$+\-*/(). ]+", govde):
        return None
    if any(int(m.group(2)) != satir for m in _HUCRE.finditer(govde)):
        return None
    anahtar = _HUCRE.sub(lambda m: f"_h('{m.group(1)}')", govde)
    if anahtar not in _SABLON_ONBELLEK:
        try:
            _SABLON_ONBELLEK[anahtar] = ast.parse(anahtar, mode="eval")
        except SyntaxError:
            _SABLON_ONBELLEK[anahtar] = None
    return _SABLON_ONBELLEK[anahtar]


def _basit_hesapla(formul: str, satir: int, deger_al) -> float | None:
    """deger_al(sütun_harfi) aynı satırdaki hücrenin değerini verir."""
    agac = _sablon(formul, satir)
    if agac is None:
        return None

    def degerle(dugum):
        if isinstance(dugum, ast.Expression):
            return degerle(dugum.body)
        if isinstance(dugum, ast.Constant) and isinstance(dugum.value, (int, float)):
            return float(dugum.value)
        if isinstance(dugum, ast.BinOp) and type(dugum.op) in _ISLEMLER:
            return _ISLEMLER[type(dugum.op)](degerle(dugum.left), degerle(dugum.right))
        if isinstance(dugum, ast.UnaryOp) and isinstance(dugum.op, ast.USub):
            return -degerle(dugum.operand)
        if isinstance(dugum, ast.Call) and getattr(dugum.func, "id", "") == "_h":
            v = deger_al(dugum.args[0].value)
            if v is None or v == "":
                return 0.0
            sayi = _tek_sayi(v)
            if sayi is None:
                raise ValueError("metin")
            return sayi
        raise ValueError("desteklenmeyen")

    try:
        return degerle(agac)
    except (ValueError, ZeroDivisionError, RecursionError):
        return None


def vektorel_hesapla(formul: str, satir: int, sutun_al) -> pd.Series | None:
    """Aynı satır formülünü tüm tabloya bir kerede uygular: sutun_al(harf) → o sütunun pandas serisi."""
    from .yardimci import sayiya_cevir

    agac = _sablon(formul, satir)
    if agac is None:
        return None

    def degerle(dugum):
        if isinstance(dugum, ast.Expression):
            return degerle(dugum.body)
        if isinstance(dugum, ast.Constant) and isinstance(dugum.value, (int, float)):
            return float(dugum.value)
        if isinstance(dugum, ast.BinOp) and type(dugum.op) in _ISLEMLER:
            return _ISLEMLER[type(dugum.op)](degerle(dugum.left), degerle(dugum.right))
        if isinstance(dugum, ast.UnaryOp) and isinstance(dugum.op, ast.USub):
            return -degerle(dugum.operand)
        if isinstance(dugum, ast.Call) and getattr(dugum.func, "id", "") == "_h":
            seri = sutun_al(dugum.args[0].value)
            if seri is None:
                raise ValueError("sütun yok")
            return sayiya_cevir(seri).fillna(0.0).astype(float)
        raise ValueError("desteklenmeyen")

    try:
        sonuc = degerle(agac)
    except (ValueError, ZeroDivisionError):
        return None
    return sonuc if isinstance(sonuc, pd.Series) else None


# --------------------------------------------------------------------------- #
# Okuma
# --------------------------------------------------------------------------- #
def excel_oku(veri: bytes, dosya_adi: str) -> tuple[list[tuple[str, pd.DataFrame, KaynakSayfa]], list[dict]]:
    try:
        wb_f = load_workbook(io.BytesIO(veri), data_only=False)
        wb_v = load_workbook(io.BytesIO(veri), data_only=True)
    except Exception as e:  # noqa: BLE001
        raise AracHatasi(f"Excel dosyası açılamadı: {e}") from e

    sonuc, donusumler, pycel_gerekli = [], [], []
    for ws_f in wb_f.worksheets:
        if ws_f.title == "İşlem Kaydı":  # asistanın kendi kayıt sayfası: tablo olarak okunmaz, yazarken korunur
            continue
        ws_v = wb_v[ws_f.title]
        if ws_f.max_row < 1 or ws_f.max_column < 1:
            continue
        n_sutun = ws_f.max_column
        F = {r: list(d) + [None] * (n_sutun - len(d))
             for r, d in enumerate(ws_f.iter_rows(values_only=True), start=1)}
        V = {r: list(d) + [None] * (n_sutun - len(d))
             for r, d in enumerate(ws_v.iter_rows(values_only=True), start=1)}
        dolu_satirlar = [r for r in F if any(v is not None and str(v).strip() != "" for v in F[r])]
        if not dolu_satirlar:
            continue
        b = baslik_satiri_bul([(r, [V[r][c] if _formul_mu(v) else v for c, v in enumerate(F[r])])
                               for r in dolu_satirlar])
        veri_satirlari = [r for r in dolu_satirlar if r > b]
        dolu_sutunlar = [c for c in range(1, n_sutun + 1)
                         if F[b][c - 1] not in (None, "") or any(F[r][c - 1] not in (None, "") for r in veri_satirlari)]
        if not dolu_sutunlar:
            continue
        adlar = _basliklar([F[b][c - 1] for c in dolu_sutunlar])

        # Tablonun altındaki TOPLAM satırları (SUM formüllü ve 'toplam' yazan) veriye dahil değil
        alt = []
        while veri_satirlari:
            r = veri_satirlari[-1]
            hucreler = [F[r][c - 1] for c in dolu_sutunlar]
            metin = " ".join(str(v) for v in hucreler if isinstance(v, str) and not _formul_mu(v)).lower()
            topla = any(_formul_mu(v) and re.search(r"(SUM|SUBTOTAL|TOPLA)\(", v.upper()) for v in hucreler)
            if topla and ("toplam" in metin or "total" in metin or "genel" in metin):
                alt.insert(0, r)
                veri_satirlari.pop()
            else:
                break
        if not veri_satirlari:
            continue

        # Formüllü sütunlar ve şablonları
        formuller: dict[str, tuple[int, str]] = {}
        for ad, c in zip(adlar, dolu_sutunlar):
            f_satirlar = [r for r in veri_satirlari if _formul_mu(F[r][c - 1])]
            if f_satirlar and len(f_satirlar) >= 0.5 * len(veri_satirlari):
                formuller[ad] = (f_satirlar[0], F[f_satirlar[0]][c - 1])

        # Sayı sütunlarında metin olarak yazılmış tutarları tanı
        for ad, c in zip(adlar, dolu_sutunlar):
            if ad in formuller or kod_sutunu_mu(ad):
                continue
            dolu = [F[r][c - 1] for r in veri_satirlari if F[r][c - 1] not in (None, "")]
            if not dolu:
                continue
            sayilar = [v for v in dolu if isinstance(v, (int, float)) and not isinstance(v, bool)]
            cevrilebilir = [v for v in dolu if isinstance(v, str) and _tek_sayi(v) is not None]
            if sayilar and cevrilebilir and (len(sayilar) + len(cevrilebilir)) / len(dolu) >= 0.8:
                for r in veri_satirlari:
                    v = F[r][c - 1]
                    if isinstance(v, str) and _tek_sayi(v) is not None:
                        yeni = _tek_sayi(v)
                        F[r][c - 1] = V[r][c - 1] = yeni
                        ws_f.cell(r, c).value = yeni  # gerekirse pycel hesabı için
                        donusumler.append({"sayfa": ws_f.title, "satir": r, "sutun": ad,
                                           "harf": get_column_letter(c), "eski": v, "yeni": yeni})

        # Kayıtlı sonucu olmayan formülleri hesapla (soldan sağa; Toplam = F + H gibi zincirler çözülür)
        hesaplanan: dict[tuple[int, int], float | None] = {}

        def deger(r: int, c: int):
            if (r, c) in hesaplanan:
                return hesaplanan[(r, c)]
            f = F[r][c - 1] if r in F and c - 1 < n_sutun else None
            if not _formul_mu(f):
                return f
            if V[r][c - 1] is not None:
                return V[r][c - 1]
            hesaplanan[(r, c)] = None  # döngüye karşı
            sonuc_ = _basit_hesapla(f, r, lambda harf: deger(r, column_index_from_string(harf)))
            hesaplanan[(r, c)] = sonuc_
            return sonuc_

        izgara = {}
        for ad, c in zip(adlar, dolu_sutunlar):
            sutun = []
            for i, r in enumerate(veri_satirlari):
                v = deger(r, c)
                if _formul_mu(F[r][c - 1]) and v is None:
                    pycel_gerekli.append((ws_f.title, f"{get_column_letter(c)}{r}", ad, i))
                sutun.append(v)
            izgara[ad] = sutun

        df = pd.DataFrame(izgara)
        kaynak = KaynakSayfa(dosya=dosya_adi, orijinal_ad=ws_f.title, baslik_satiri=b, ilk_veri=veri_satirlari[0],
                             son_satir=veri_satirlari[-1], sutunlar=dict(zip(adlar, dolu_sutunlar)),
                             formuller=formuller, alt_satirlar=alt)
        sonuc.append((ws_f.title, df, kaynak))

    if pycel_gerekli:
        _pycel_ile_hesapla(wb_f, pycel_gerekli, {ad: df for ad, df, _ in sonuc})
    return [(ad, _tipleri_duzenle(df), k) for ad, df, k in sonuc], donusumler


def _pycel_ile_hesapla(wb_f, gerekenler, tablolar) -> None:
    try:
        from pycel import ExcelCompiler
    except ImportError:
        return
    with tempfile.TemporaryDirectory() as klasor:
        yol = Path(klasor) / "hesap.xlsx"
        wb_f.save(yol)
        xc = ExcelCompiler(filename=str(yol))
        for sayfa, adres, ad, i in gerekenler:
            try:
                v = xc.evaluate(f"'{sayfa}'!{adres}")
                tablolar[sayfa].at[i, ad] = v if isinstance(v, (int, float)) else None
            except Exception:  # noqa: BLE001
                pass


def _tipleri_duzenle(df: pd.DataFrame) -> pd.DataFrame:
    df = df.infer_objects()
    for s in df.columns:
        dolu = df[s].dropna()
        dolu = dolu[dolu.astype(str).str.strip() != ""]
        if dolu.empty:
            continue
        if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in dolu):
            df[s] = pd.to_numeric(df[s], errors="coerce")
        elif all(hasattr(v, "year") for v in dolu):
            df[s] = pd.to_datetime(df[s], errors="coerce")
    return df
