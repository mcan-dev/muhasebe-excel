"""Bir işlemin çalışma kitabında neyi değiştireceğini bulur; onay metni ve işlem kaydı için özet üretir.

Satır silme, mevcut hücreleri değiştirme veya sayfa silme varsa kullanıcı onayı gerekir. Tablonun %20'sinden
fazlası etkileniyorsa ayrıca uyarılır. Yalnızca yeni sayfa/sütun eklemek onay gerektirmez.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field

import pandas as pd

from .calisma import Calisma
from .yardimci import ascii_anahtar, kod_sutunu_mu, tr_sayi

UYARI_ORANI = 0.20


def kimlik_sutunu(df: pd.DataFrame) -> str | None:
    """Satırı tanıtan sütun (Fatura No, Belge No...): adı 'no/numara/kod' içeren ve çoğunlukla tekil olan."""
    adaylar = []
    for s in df.columns:
        a = ascii_anahtar(s)
        if any(k in a for k in ("no", "numara", "belge", "fis", "fatura")) and "proje" not in a:
            dolu = df[s].dropna()
            if len(dolu):
                adaylar.append((dolu.nunique() / len(dolu), s))
    if adaylar:
        return max(adaylar)[1]
    return next((s for s in df.columns if not pd.api.types.is_numeric_dtype(df[s])
                 and not pd.api.types.is_datetime64_any_dtype(df[s])), None)


def tutar_sutunu(df: pd.DataFrame) -> str | None:
    """Ana tutar sütunu: matrah / KDV hariç / tutar; yoksa ilk ondalıklı sayı sütunu."""
    sayisal = [s for s in df.columns if pd.api.types.is_numeric_dtype(df[s]) and not kod_sutunu_mu(s)
               and "oran" not in ascii_anahtar(s) and "%" not in str(s)]
    for anahtarlar in (("matrah",), ("kdvharic",), ("tutar",), ("bedel",), ("miktar",)):
        for s in sayisal:
            a = ascii_anahtar(s)
            if any(k in a for k in anahtarlar) and not (a.startswith("kdv") and "haric" not in a) \
                    and "toplam" not in a and "tevkifat" not in a:
                return s
    return next((s for s in sayisal if pd.api.types.is_float_dtype(df[s])), sayisal[0] if sayisal else None)


def satir_tanimi(df: pd.DataFrame, satir: pd.Series | dict) -> str:
    kimlik = kimlik_sutunu(df)
    tutar = tutar_sutunu(df)
    ek = []
    for s in df.columns:
        if s in (kimlik, tutar) or len(ek) >= 1:
            continue
        v = satir.get(s) if isinstance(satir, dict) else satir[s]
        if isinstance(v, str) and v.strip() and not kod_sutunu_mu(s):
            ek.append(v.strip())
    if tutar is not None:
        v = satir.get(tutar) if isinstance(satir, dict) else satir[tutar]
        if v is not None and not (isinstance(v, float) and pd.isna(v)):
            ek.append(tr_sayi(v))
    bas = str((satir.get(kimlik) if isinstance(satir, dict) else satir[kimlik])) if kimlik else "satır"
    return f"{bas} ({', '.join(ek)})" if ek else bas


@dataclass
class Ozet:
    silinen: dict[str, list[str]] = field(default_factory=dict)       # sayfa -> silinen satır tanımları
    degisen: dict[str, tuple[int, list[str]]] = field(default_factory=dict)  # sayfa -> (satır sayısı, sütunlar)
    silinen_sayfa: list[str] = field(default_factory=list)
    silinen_sutun: dict[str, list[str]] = field(default_factory=dict)
    eklenen: dict[str, int] = field(default_factory=dict)              # sayfa -> eklenen satır
    yeni_sayfa: dict[str, int] = field(default_factory=dict)
    yeni_sutun: dict[str, list[str]] = field(default_factory=dict)
    oran: float = 0.0
    tablo_boyu: dict[str, int] = field(default_factory=dict)

    @property
    def onay_gerekli(self) -> bool:
        return bool(self.silinen or self.degisen or self.silinen_sayfa or self.silinen_sutun)

    @property
    def etkilenen(self) -> int:
        return (sum(len(v) for v in self.silinen.values()) + sum(n for n, _ in self.degisen.values())
                + sum(self.eklenen.values()) + sum(self.yeni_sayfa.values())
                + (max(self.tablo_boyu.get(s, 0) for s in self.yeni_sutun) if self.yeni_sutun else 0))

    def satirlar(self) -> list[str]:
        sonuc = []
        for sayfa, liste in self.silinen.items():
            gosterilen = ", ".join(liste[:8]) + (f" ve {len(liste) - 8} satır daha" if len(liste) > 8 else "")
            sonuc.append(f"'{sayfa}' sayfasından {len(liste)} satır silinecek: {gosterilen}")
        for sayfa, (n, sutunlar) in self.degisen.items():
            sonuc.append(f"'{sayfa}' sayfasında {n} satırda değer değişecek ({', '.join(sutunlar[:5])})")
        for sayfa in self.silinen_sayfa:
            sonuc.append(f"'{sayfa}' sayfası silinecek")
        for sayfa, sutunlar in self.silinen_sutun.items():
            sonuc.append(f"'{sayfa}' sayfasından şu sütunlar kalkacak: {', '.join(sutunlar)}")
        return sonuc

    def metin(self, arac_onizlemesi: str | None = None) -> str:
        govde = arac_onizlemesi or "\n".join(f"- {s}" for s in self.satirlar())
        if self.oran > UYARI_ORANI:
            govde += (f"\n\n⚠️ Dikkat: bu işlem tablonun %{self.oran * 100:.0f}'ini etkiliyor. Lütfen listeyi "
                      "kontrol edin.")
        return govde

    def kisa(self) -> str:
        return "; ".join(self.satirlar())


def degisiklik_ozeti(once: Calisma, sonra: Calisma) -> Ozet:
    oz = Ozet()
    for ad, eski in once.sayfalar.items():
        if ad not in sonra.sayfalar:
            oz.silinen_sayfa.append(ad)
            oz.oran = 1.0
            continue
        yeni = sonra.sayfalar[ad]
        if yeni is eski:
            continue
        oz.tablo_boyu[ad] = len(yeni)
        ortak = [s for s in eski.columns if s in yeni.columns]
        kalkan = [s for s in eski.columns if s not in yeni.columns]
        eklenen_sutun = [s for s in yeni.columns if s not in eski.columns]
        if kalkan and len(eklenen_sutun) == len(kalkan) and len(eski) == len(yeni):
            pass  # yeniden adlandırma: değer değişmedi
        elif kalkan:
            oz.silinen_sutun[ad] = kalkan
        if eklenen_sutun:
            oz.yeni_sutun[ad] = eklenen_sutun

        anahtar = lambda df: [tuple(_normal(v) for v in satir) for satir in df[ortak].itertuples(index=False)]  # noqa
        eski_s, yeni_s = anahtar(eski), anahtar(yeni)
        kalan = Counter(yeni_s)
        silinen_idx = []
        for i, k in enumerate(eski_s):
            if kalan[k] > 0:
                kalan[k] -= 1
            else:
                silinen_idx.append(i)
        eklenen = sum(kalan.values())
        if len(eski) == len(yeni) and silinen_idx:
            # Aynı uzunlukta: hücre değişikliği
            degisen_satir = [i for i in range(len(eski)) if eski_s[i] != yeni_s[i]]
            degisen_sutun = [s for s in ortak if any(_normal(eski[s].iloc[i]) != _normal(yeni[s].iloc[i])
                                                    for i in degisen_satir)]
            if degisen_satir:
                oz.degisen[ad] = (len(degisen_satir), degisen_sutun)
                oz.oran = max(oz.oran, len(degisen_satir) / max(len(eski), 1))
            continue
        if silinen_idx:
            oz.silinen[ad] = [satir_tanimi(eski, eski.iloc[i]) for i in silinen_idx]
            oz.oran = max(oz.oran, len(silinen_idx) / max(len(eski), 1))
        if eklenen:
            oz.eklenen[ad] = eklenen
    for ad, df in sonra.sayfalar.items():
        if ad not in once.sayfalar:
            oz.yeni_sayfa[ad] = len(df)
    return oz


def _normal(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
        return None
    if isinstance(v, float):
        return round(v, 6)
    if hasattr(v, "item") and not isinstance(v, str):
        try:
            return _normal(v.item())
        except (ValueError, AttributeError):
            return v
    return v
