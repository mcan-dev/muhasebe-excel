"""Güvenli formül dili (Excel formülüne benzer).

Model hesap yapmaz; formülü yazar, hesabı bu modül pandas ile yapar. Python `eval` kullanılmaz:
ifade AST'ye çevrilir ve yalnızca izin verilen düğümler/fonksiyonlar yorumlanır.

Örnekler:
    `Tutar` * 0.20
    EGER(`Tutar` > 10000, "Büyük", "Küçük")
    `İl` == "Konya" and `Tarih` >= "01.10.2026"
    `Birim` in ["Muhasebe", "Strateji"]
    BIRLESTIR(`Ad`, " ", `Soyad`)
    YUVARLA(`Tutar` / TOPLA(`Tutar`) * 100, 2)
"""
from __future__ import annotations

import ast
import re
from typing import Any, Callable

import numpy as np
import pandas as pd

from .yardimci import (
    AY_ADLARI,
    AracHatasi,
    ascii_anahtar,
    sayiya_cevir,
    sutun_bul,
    tarihe_cevir,
    tr_buyuk,
    tr_kucuk,
)

_STRING = re.compile(r"('[^']*'|\"[^\"]*\")")
_SUTUN = re.compile(r"`([^`]+)`")


# --------------------------------------------------------------------------- #
# Yardımcılar
# --------------------------------------------------------------------------- #
def _seri_mi(x) -> bool:
    return isinstance(x, pd.Series)


def _sayi(x):
    if _seri_mi(x):
        return sayiya_cevir(x)
    if isinstance(x, str):
        s = sayiya_cevir(pd.Series([x])).iloc[0]
        if pd.isna(s):
            raise AracHatasi(f"'{x}' sayıya çevrilemedi.")
        return s
    return x


def _metin(x):
    if _seri_mi(x):
        if pd.api.types.is_float_dtype(x):
            # 153.0 → "153"
            return x.map(lambda v: "" if pd.isna(v) else (str(int(v)) if float(v).is_integer() else str(v)))
        if pd.api.types.is_datetime64_any_dtype(x):
            return x.dt.strftime("%d.%m.%Y").fillna("")
        return x.astype(str).where(x.notna(), "")
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x)


_NOKTALAMA = str.maketrans({k: " " for k in "-_/.,;:'\"()&+"})


def _sadelestir(v) -> str:
    """'Temsil-Ağırlama', 'temsil ve ağırlama', 'TEMSİL AĞIRLAMA' → 'temsil ağırlama'."""
    kelimeler = tr_kucuk(str(v)).translate(_NOKTALAMA).split()
    return " ".join(k for k in kelimeler if k != "ve") or tr_kucuk(str(v)).strip()


def _normal_metin(x):
    """Eşitlik karşılaştırması için: Türkçe küçük harf, noktalama ve 've' farkı gözetilmez, tek boşluklu."""
    m = _metin(x)
    if _seri_mi(m):
        return m.map(_sadelestir)
    return _sadelestir(m)


def _tarih(x):
    if _seri_mi(x):
        return tarihe_cevir(x)
    t = pd.to_datetime(x, dayfirst=True, errors="coerce")
    if pd.isna(t):
        raise AracHatasi(f"'{x}' tarihe çevrilemedi. gg.aa.yyyy biçiminde yazın.")
    return t


def _tarih_mi(x) -> bool:
    return (_seri_mi(x) and pd.api.types.is_datetime64_any_dtype(x)) or isinstance(x, pd.Timestamp)


def _sayisal_mi(x) -> bool:
    if _seri_mi(x):
        return pd.api.types.is_numeric_dtype(x) and not pd.api.types.is_bool_dtype(x)
    return isinstance(x, (int, float, np.number)) and not isinstance(x, bool)


def _mantik(x):
    if _seri_mi(x):
        return x.fillna(False).astype(bool)
    return bool(x)


def _bos(x):
    if _seri_mi(x):
        return x.isna() | (x.astype(str).str.strip() == "")
    return x is None or (isinstance(x, float) and np.isnan(x)) or str(x).strip() == ""


def _her_ogeye(fonk: Callable[[Any], Any]):
    def uygula(x, *args):
        if _seri_mi(x):
            return x.map(lambda v: fonk(v, *args))
        return fonk(x, *args)
    return uygula


def _dt(x):
    t = _tarih(x)
    if _seri_mi(t):
        return t.dt
    return t


# --------------------------------------------------------------------------- #
# Fonksiyonlar (adlar Türkçe karakter ve büyük/küçük harf duyarsız eşlenir)
# --------------------------------------------------------------------------- #
def _eger(kosul, evet, hayir=None):
    if _seri_mi(kosul) or _seri_mi(evet) or _seri_mi(hayir):
        k = _mantik(kosul) if _seri_mi(kosul) else kosul
        sonuc = np.where(k, evet, hayir)
        index = next(x.index for x in (kosul, evet, hayir) if _seri_mi(x))
        return pd.Series(sonuc, index=index)
    return evet if kosul else hayir


def _yuvarla(x, basamak=2):
    x = _sayi(x)
    return x.round(int(basamak)) if _seri_mi(x) else round(float(x), int(basamak))


def _birlestir(*parcalar):
    sonuc = None
    for p in parcalar:
        m = _metin(p)
        sonuc = m if sonuc is None else sonuc + m
    return sonuc if sonuc is not None else ""


def _enbuyuk(*xs):
    xs = [_sayi(x) for x in xs]
    if any(_seri_mi(x) for x in xs):
        index = next(x.index for x in xs if _seri_mi(x))
        return pd.concat([x if _seri_mi(x) else pd.Series(x, index=index) for x in xs], axis=1).max(axis=1)
    return max(xs)


def _enkucuk(*xs):
    xs = [_sayi(x) for x in xs]
    if any(_seri_mi(x) for x in xs):
        index = next(x.index for x in xs if _seri_mi(x))
        return pd.concat([x if _seri_mi(x) else pd.Series(x, index=index) for x in xs], axis=1).min(axis=1)
    return min(xs)


def _gun_farki(bitis, baslangic):
    fark = _tarih(bitis) - _tarih(baslangic)
    return fark.dt.days if _seri_mi(fark) else fark.days


def _ay_adi(t):
    ay = _dt(t).month
    if _seri_mi(ay):
        return ay.map(lambda m: "" if pd.isna(m) else AY_ADLARI[int(m) - 1])
    return AY_ADLARI[int(ay) - 1]


def _icerir(x, aranan):
    m, a = _normal_metin(x), " ".join(tr_kucuk(str(aranan)).split())
    return m.str.contains(a, regex=False) if _seri_mi(m) else a in m


def _baslar(x, aranan):
    m, a = _normal_metin(x), tr_kucuk(str(aranan)).strip()
    return m.str.startswith(a) if _seri_mi(m) else m.startswith(a)


def _biter(x, aranan):
    m, a = _normal_metin(x), tr_kucuk(str(aranan)).strip()
    return m.str.endswith(a) if _seri_mi(m) else m.endswith(a)


def _degistir(x, eski, yeni):
    m = _metin(x)
    return m.str.replace(str(eski), str(yeni), regex=False) if _seri_mi(m) else m.replace(str(eski), str(yeni))


def _sol(x, n):
    m = _metin(x)
    return m.str[: int(n)] if _seri_mi(m) else m[: int(n)]


def _sag(x, n):
    m = _metin(x)
    return m.str[-int(n):] if _seri_mi(m) else m[-int(n):]


def _parca(x, bas, uzunluk):
    m, b = _metin(x), int(bas) - 1
    return m.str[b: b + int(uzunluk)] if _seri_mi(m) else m[b: b + int(uzunluk)]


def _toplu(islem):
    def f(x):
        x = _sayi(x)
        return getattr(x, islem)() if _seri_mi(x) else x
    return f


FONKSIYONLAR: dict[str, Callable] = {
    "EGER": _eger,
    "YUVARLA": _yuvarla,
    "MUTLAK": lambda x: _sayi(x).abs() if _seri_mi(x) else abs(_sayi(x)),
    "SAYI": _sayi,
    "METIN": _metin,
    "TARIH": _tarih,
    "YIL": lambda t: _dt(t).year,
    "AY": lambda t: _dt(t).month,
    "GUN": lambda t: _dt(t).day,
    "CEYREK": lambda t: _dt(t).quarter,
    "AYADI": _ay_adi,
    "GUNFARKI": _gun_farki,
    "BUGUN": lambda: pd.Timestamp.today().normalize(),
    "BIRLESTIR": _birlestir,
    "SOL": _sol,
    "SAG": _sag,
    "PARCA": _parca,
    "BUYUKHARF": _her_ogeye(lambda v: tr_buyuk(v) if isinstance(v, str) else v),
    "KUCUKHARF": _her_ogeye(lambda v: tr_kucuk(v) if isinstance(v, str) else v),
    "KIRP": _her_ogeye(lambda v: " ".join(v.split()) if isinstance(v, str) else v),
    "UZUNLUK": lambda x: _metin(x).str.len() if _seri_mi(x) else len(_metin(x)),
    "ICERIR": _icerir,
    "BASLAR": _baslar,
    "BITER": _biter,
    "DEGISTIR": _degistir,
    "BOS": _bos,
    "DOLU": lambda x: ~_bos(x) if _seri_mi(x) else not _bos(x),
    "ENBUYUK": _enbuyuk,
    "ENKUCUK": _enkucuk,
    "TOPLA": _toplu("sum"),
    "NOT": lambda x: ~_mantik(x) if _seri_mi(x) else not x,
    "DEGIL": lambda x: ~_mantik(x) if _seri_mi(x) else not x,
    "ORTALAMA": _toplu("mean"),
    "SAY": lambda x: int(x.notna().sum()) if _seri_mi(x) else 1,
}
# Kısa/alternatif adlar
FONKSIYONLAR.update({
    "IF": _eger, "ROUND": _yuvarla, "ABS": FONKSIYONLAR["MUTLAK"], "BUYUK": FONKSIYONLAR["BUYUKHARF"],
    "KUCUK": FONKSIYONLAR["KUCUKHARF"], "MAKS": _enbuyuk, "MIN": _enkucuk, "MAX": _enbuyuk,
    "TOPLAM": FONKSIYONLAR["TOPLA"], "AYAD": _ay_adi, "BIRLES": _birlestir,
})


def _fonksiyon_anahtari(ad: str) -> str:
    return ascii_anahtar(ad).upper()


FONKSIYON_LISTESI = (
    "EGER(koşul; evet; hayır), YUVARLA(x; basamak), MUTLAK, SAYI, METIN, TARIH('31.12.2026'), YIL, AY, GUN, "
    "CEYREK, AYADI, GUNFARKI(bitiş; başlangıç), BUGUN(), BIRLESTIR(a; b; ...), SOL(x; n), SAG(x; n), "
    "PARCA(x; baş; uzunluk), BUYUKHARF, KUCUKHARF, KIRP, UZUNLUK, ICERIR(x; 'metin'), BASLAR, BITER, "
    "DEGISTIR(x; eski; yeni), BOS(x), DOLU(x), ENBUYUK(a; b), ENKUCUK(a; b), TOPLA(sütun), ORTALAMA(sütun), SAY(sütun)"
)


# --------------------------------------------------------------------------- #
# Ön işleme: Türkçe operatörler ve ayraçlar
# --------------------------------------------------------------------------- #
def _on_isle(ifade: str) -> str:
    parcalar = _STRING.split(ifade)
    for i in range(0, len(parcalar), 2):  # çift indeksler string dışı
        p = parcalar[i]
        p = p.replace("<>", "!=").replace("≠", "!=").replace("≥", ">=").replace("≤", "<=")
        p = re.sub(r"(?<![=!<>])=(?!=)", "==", p)
        p = re.sub(r"\b(VE|ve|Ve)\b", " and ", p)
        p = re.sub(r"\b(VEYA|veya|Veya)\b", " or ", p)
        p = re.sub(r"\b(DEĞİL|değil|DEGIL|degil)\b", " not ", p)
        p = p.replace(";", ",")
        p = re.sub(r"\b(TRUE|true|DOĞRU|doğru)\b", "True", p)
        p = re.sub(r"\b(FALSE|false|YANLIŞ|yanlış)\b", "False", p)
        parcalar[i] = p
    return "".join(parcalar)


# --------------------------------------------------------------------------- #
# Yorumlayıcı
# --------------------------------------------------------------------------- #
class _Yorumlayici:
    def __init__(self, df: pd.DataFrame, sutunlar: dict[str, str], sayfa: str | None):
        self.df = df
        self.sutunlar = sutunlar  # yer tutucu -> gerçek sütun adı
        self.sayfa = sayfa

    def calistir(self, dugum: ast.AST):
        yontem = getattr(self, "_" + type(dugum).__name__, None)
        if yontem is None:
            raise AracHatasi(f"Formülde izin verilmeyen ifade: {type(dugum).__name__}. "
                             "Sadece sütunlar, sayılar, metinler, + - * / ( ), karşılaştırmalar ve fonksiyonlar.")
        return yontem(dugum)

    def _Expression(self, d):
        return self.calistir(d.body)

    def _Constant(self, d):
        if not isinstance(d.value, (int, float, str, bool)) and d.value is not None:
            raise AracHatasi("Formülde geçersiz sabit.")
        return d.value

    def _Name(self, d):
        if d.id in self.sutunlar:
            return self.df[self.sutunlar[d.id]]
        if d.id in ("True", "False", "None"):
            return {"True": True, "False": False, "None": None}[d.id]
        # Ters tırnaksız yazılmış sütun adı
        try:
            return self.df[sutun_bul(self.df, d.id, self.sayfa)]
        except AracHatasi:
            raise AracHatasi(f"Formülde '{d.id}' tanınmadı. Sütun adlarını ters tırnakla yazın: `Sütun Adı`. "
                             f"Mevcut sütunlar: {', '.join(map(str, self.df.columns))}") from None

    def _List(self, d):
        return [self.calistir(e) for e in d.elts]

    _Tuple = _List

    def _UnaryOp(self, d):
        x = self.calistir(d.operand)
        if isinstance(d.op, ast.USub):
            return -_sayi(x)
        if isinstance(d.op, ast.UAdd):
            return _sayi(x)
        if isinstance(d.op, ast.Not):
            return ~_mantik(x) if _seri_mi(x) else not x
        raise AracHatasi("Formülde izin verilmeyen işlem.")

    def _BinOp(self, d):
        a, b = self.calistir(d.left), self.calistir(d.right)
        op = d.op
        if isinstance(op, ast.Add) and (_metin_turu(a) or _metin_turu(b)) and not (
                _sayisal_mi(a) or _sayisal_mi(b)):
            return _birlestir(a, b)
        if isinstance(op, (ast.Add, ast.Sub)) and (_tarih_mi(a) or _tarih_mi(b)):
            # Tarih ± gün sayısı
            if _tarih_mi(a) and _sayisal_mi(b):
                gun = pd.to_timedelta(b, unit="D")
                return a + gun if isinstance(op, ast.Add) else a - gun
            if isinstance(op, ast.Sub) and _tarih_mi(a) and _tarih_mi(b):
                return _gun_farki(a, b)
        a, b = _sayi(a), _sayi(b)
        if isinstance(op, ast.Add):
            return a + b
        if isinstance(op, ast.Sub):
            return a - b
        if isinstance(op, ast.Mult):
            return a * b
        if isinstance(op, ast.Div):
            sonuc = a / b
            return sonuc.replace([np.inf, -np.inf], np.nan) if _seri_mi(sonuc) else sonuc
        if isinstance(op, ast.FloorDiv):
            return a // b
        if isinstance(op, ast.Mod):
            return a % b
        if isinstance(op, ast.Pow):
            return a ** b
        raise AracHatasi("Formülde izin verilmeyen işlem.")

    def _BoolOp(self, d):
        degerler = [self.calistir(v) for v in d.values]
        sonuc = _mantik(degerler[0])
        for v in degerler[1:]:
            v = _mantik(v)
            if isinstance(d.op, ast.And):
                sonuc = (sonuc & v) if (_seri_mi(sonuc) or _seri_mi(v)) else (sonuc and v)
            else:
                sonuc = (sonuc | v) if (_seri_mi(sonuc) or _seri_mi(v)) else (sonuc or v)
        return sonuc

    def _Compare(self, d):
        sol = self.calistir(d.left)
        sonuc = None
        for op, sag_d in zip(d.ops, d.comparators):
            sag = self.calistir(sag_d)
            parca = _karsilastir(sol, op, sag)
            sonuc = parca if sonuc is None else (sonuc & parca)
            sol = sag
        return sonuc

    def _IfExp(self, d):
        return _eger(self.calistir(d.test), self.calistir(d.body), self.calistir(d.orelse))

    def _Call(self, d):
        if not isinstance(d.func, ast.Name):
            raise AracHatasi("Formülde sadece fonksiyon adıyla çağrı yapılabilir, örn. YUVARLA(`Tutar`, 2).")
        anahtar = _fonksiyon_anahtari(d.func.id)
        fonk = FONKSIYONLAR.get(anahtar)
        if fonk is None:
            raise AracHatasi(f"'{d.func.id}' fonksiyonu yok. Kullanılabilir fonksiyonlar: {FONKSIYON_LISTESI}")
        if d.keywords:
            raise AracHatasi("Fonksiyonlara parametreleri sırayla verin (ad=değer kullanmayın).")
        args = [self.calistir(a) for a in d.args]
        try:
            return fonk(*args)
        except AracHatasi:
            raise
        except TypeError as e:
            raise AracHatasi(f"{d.func.id} fonksiyonuna yanlış sayıda/türde değer verildi: {e}") from e


def _metin_turu(x) -> bool:
    if _seri_mi(x):
        return pd.api.types.is_object_dtype(x) or pd.api.types.is_string_dtype(x)
    return isinstance(x, str)


def _karsilastir(a, op, b):
    if isinstance(op, (ast.In, ast.NotIn)):
        if not isinstance(b, list):
            raise AracHatasi("'in' ile bir liste kullanın: `İl` in ['Konya', 'Ankara']")
        if _seri_mi(a):
            if _sayisal_mi(a):
                maske = a.isin([_sayi(x) for x in b])
            else:
                maske = _normal_metin(a).isin([_normal_metin(x) for x in b])
        else:
            maske = _normal_metin(a) in [_normal_metin(x) for x in b]
        return ~maske if isinstance(op, ast.NotIn) and _seri_mi(maske) else (
            (not maske) if isinstance(op, ast.NotIn) else maske)

    # Tür hizalama: tarih / sayı / metin
    if _tarih_mi(a) or _tarih_mi(b):
        a, b = _tarih(a), _tarih(b)
    elif _sayisal_mi(a) or _sayisal_mi(b):
        a, b = _sayi(a), _sayi(b)
    elif isinstance(op, (ast.Eq, ast.NotEq)):
        a, b = _normal_metin(a), _normal_metin(b)

    if isinstance(op, ast.Eq):
        return a == b
    if isinstance(op, ast.NotEq):
        return a != b
    if isinstance(op, ast.Gt):
        return a > b
    if isinstance(op, ast.GtE):
        return a >= b
    if isinstance(op, ast.Lt):
        return a < b
    if isinstance(op, ast.LtE):
        return a <= b
    raise AracHatasi("Formülde izin verilmeyen karşılaştırma.")


def _tirnaksiz_sutunlar(df: pd.DataFrame, formul: str) -> str:
    """Ters tırnak/tırnak dışında birebir geçen boşluklu/özel karakterli sütun adlarını ters tırnağa alır."""
    adlar = sorted((str(s) for s in df.columns if not str(s).isidentifier()), key=len, reverse=True)
    if not adlar:
        return formul
    parcalar = re.split(r"(`[^`]*`|'[^']*'|\"[^\"]*\")", formul)
    for i in range(0, len(parcalar), 2):
        for ad in adlar:
            if ad in parcalar[i]:
                parcalar[i] = parcalar[i].replace(ad, f"`{ad}`")
    return "".join(parcalar)


def hesapla(df: pd.DataFrame, formul: str, sayfa: str | None = None):
    """Formülü tablo üzerinde hesaplar. Seri veya tek değer döner."""
    if not isinstance(formul, str) or not formul.strip():
        raise AracHatasi("Formül boş.")
    sutunlar: dict[str, str] = {}

    def yer_tut(m: re.Match) -> str:
        gercek = sutun_bul(df, m.group(1), sayfa)
        ad = f"_s{len(sutunlar)}"
        sutunlar[ad] = gercek
        return f" {ad} "

    metin = _SUTUN.sub(yer_tut, _tirnaksiz_sutunlar(df, formul.strip()))
    metin = _on_isle(metin).strip()
    if "__" in metin:
        raise AracHatasi("Formülde '__' kullanılamaz.")
    try:
        agac = ast.parse(metin, mode="eval")
    except SyntaxError as e:
        raise AracHatasi(
            f"Formül anlaşılamadı ({e.msg}). Örnek: `Tutar` * 0.20 veya EGER(`Tutar` > 1000, 'Büyük', 'Küçük'). "
            "Metinleri tırnak içinde, sütunları ters tırnak içinde yazın."
        ) from None
    return _Yorumlayici(df, sutunlar, sayfa).calistir(agac)


def maske(df: pd.DataFrame, kosul: str | None, sayfa: str | None = None) -> pd.Series:
    """Koşulu satır maskesine çevirir (koşul yoksa tümü True)."""
    if kosul is None or str(kosul).strip().lower() in ("", "true", "1", "hepsi", "tümü", "tumu", "none", "null"):
        return pd.Series(True, index=df.index)
    sonuc = hesapla(df, kosul, sayfa)
    if not _seri_mi(sonuc):
        return pd.Series(bool(sonuc), index=df.index)
    if not pd.api.types.is_bool_dtype(sonuc):
        try:
            sonuc = sonuc.fillna(False).astype(bool)
        except (TypeError, ValueError):
            raise AracHatasi(f"Koşul doğru/yanlış sonuç vermiyor: {kosul}") from None
    return sonuc.fillna(False)


def sutun_yap(df: pd.DataFrame, deger) -> pd.Series:
    if _seri_mi(deger):
        return deger
    return pd.Series([deger] * len(df), index=df.index)
