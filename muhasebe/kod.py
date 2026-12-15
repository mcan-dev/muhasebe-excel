"""Hazır araçların yetmediği durumlar için korumalı pandas kodu çalıştırma.

Kod yalnızca bellekteki tablolar üzerinde çalışır: içe aktarma (import), dosya okuma/yazma,
`open`, `eval`, alt çizgili özel nitelikler ve dosya/ağ erişimi sağlayan pandas/numpy yöntemleri
yasaktır. Kontrol, kod çalıştırılmadan önce AST üzerinde yapılır.
"""
from __future__ import annotations

import ast
import threading

import numpy as np
import pandas as pd

from . import ifade
from .yardimci import AracHatasi, sayiya_cevir, tarihe_cevir, tr_buyuk, tr_kucuk

_YASAK_ADLAR = {
    "eval", "exec", "open", "compile", "__import__", "getattr", "setattr", "delattr", "globals", "locals",
    "vars", "input", "breakpoint", "help", "exit", "quit", "memoryview", "type", "object", "super",
    "classmethod", "staticmethod", "property", "dir", "id", "hasattr",
}
_IZINLI_TO = {"to_datetime", "to_numeric", "to_timedelta", "to_period", "to_list", "to_dict", "to_frame",
              "to_records", "to_numpy", "to_timestamp", "to_pydatetime", "tolist"}
_YASAK_NITELIKLER = {
    "eval", "query", "save", "savez", "load", "loads", "fromfile", "tofile", "loadtxt", "savetxt", "genfromtxt",
    "memmap", "io", "lib", "ctypeslib", "testing", "f2py", "distutils", "os", "sys", "system", "popen",
    "style", "plot", "ExcelWriter", "ExcelFile", "HDFStore", "format", "format_map", "options",
    "set_option", "util", "api", "compat", "core", "errors", "show_versions", "fromregex", "DataSource",
    "dump", "dumps", "show_config", "get_include", "frame", "f_globals", "gi_frame", "builtins",
}

_GUVENLI_YERLESIKLER = {
    ad: yerlesik for ad, yerlesik in {
        "len": len, "range": range, "min": min, "max": max, "sum": sum, "round": round, "abs": abs,
        "sorted": sorted, "list": list, "dict": dict, "set": set, "tuple": tuple, "str": str, "int": int,
        "float": float, "bool": bool, "enumerate": enumerate, "zip": zip, "isinstance": isinstance,
        "any": any, "all": all, "map": map, "filter": filter, "reversed": reversed, "print": None,
        "ValueError": ValueError, "KeyError": KeyError, "Exception": Exception,
    }.items()
}


def kodu_denetle(kod: str) -> None:
    try:
        agac = ast.parse(kod)
    except SyntaxError as e:
        raise AracHatasi(f"Kod sözdizimi hatası (satır {e.lineno}): {e.msg}") from None
    for d in ast.walk(agac):
        if isinstance(d, (ast.Import, ast.ImportFrom)):
            raise AracHatasi("Kodda import kullanılamaz. pd (pandas), np (numpy) ve sayfalar hazır gelir.")
        if isinstance(d, (ast.Global, ast.Nonlocal, ast.ClassDef, ast.AsyncFunctionDef, ast.Await,
                          ast.Yield, ast.YieldFrom, ast.With, ast.AsyncWith)):
            raise AracHatasi(f"Kodda {type(d).__name__} kullanılamaz.")
        if isinstance(d, ast.Name) and (d.id in _YASAK_ADLAR or d.id.startswith("__")):
            raise AracHatasi(f"Kodda '{d.id}' kullanılamaz.")
        if isinstance(d, ast.Attribute):
            n = d.attr
            if n.startswith("_") or n in _YASAK_NITELIKLER or n.startswith("read_") or (
                    n.startswith("to_") and n not in _IZINLI_TO):
                raise AracHatasi(f"Kodda '.{n}' kullanılamaz (dosya erişimi veya güvenli olmayan işlem).")
        if isinstance(d, ast.Constant) and isinstance(d.value, str) and "__" in d.value:
            raise AracHatasi("Kodda '__' içeren metin kullanılamaz.")


def calistir(sayfalar: dict[str, pd.DataFrame], kod: str, zaman_asimi: float = 60.0) -> tuple[dict, str]:
    """Kodu çalıştırır; güncellenmiş sayfa sözlüğünü ve yakalanan çıktıyı döner."""
    kodu_denetle(kod)
    ciktilar: list[str] = []
    ortam = {
        "__builtins__": {**_GUVENLI_YERLESIKLER, "print": lambda *a: ciktilar.append(" ".join(map(str, a)))},
        "pd": pd, "np": np,
        "sayfalar": {k: v.copy() for k, v in sayfalar.items()},
        "sayiya_cevir": sayiya_cevir, "tarihe_cevir": tarihe_cevir, "tr_buyuk": tr_buyuk, "tr_kucuk": tr_kucuk,
        "formul": lambda df, f: ifade.hesapla(df, f),
    }
    hata: list[BaseException] = []

    def is_parcacigi():
        try:
            exec(compile(kod, "<asistan-kodu>", "exec"), ortam)  # noqa: S102 - AST denetiminden geçti
        except BaseException as e:  # noqa: BLE001
            hata.append(e)

    t = threading.Thread(target=is_parcacigi, daemon=True)
    t.start()
    t.join(zaman_asimi)
    if t.is_alive():
        raise AracHatasi(f"Kod {zaman_asimi:.0f} saniyede bitmedi; daha basit bir yol dene.")
    if hata:
        e = hata[0]
        raise AracHatasi(f"Kod çalışırken hata: {type(e).__name__}: {e}")
    sonuc = ortam["sayfalar"]
    if not isinstance(sonuc, dict):
        raise AracHatasi("'sayfalar' bir sözlük olarak kalmalı: {sayfa adı: DataFrame}.")
    for ad, df in sonuc.items():
        if isinstance(df, pd.Series):
            sonuc[ad] = df.to_frame()
        elif not isinstance(df, pd.DataFrame):
            raise AracHatasi(f"sayfalar['{ad}'] bir tablo (DataFrame) olmalı, {type(df).__name__} verildi.")
    return sonuc, "\n".join(ciktilar)[:3000]
