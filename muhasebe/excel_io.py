"""Çalışma kitabını .xlsx olarak yazar.

Excel'den gelen sayfalar ORİJİNAL dosyanın bir kopyası üzerinde düzenlenir:
- tablo üstündeki başlık satırları, sütun genişlikleri, biçimler, dondurulmuş bölmeler korunur,
- formüllü sütunlar (ör. KDV = F*G) her satır için formül olarak yeniden yazılır,
- dokunulmayan sayfalar (ör. SUMIFS'li Özet) olduğu gibi kalır,
- yeni sütunlar tablonun sağına eklenir, silinen satırlardan artık kalmaz,
- yeni sayfalar (icmal, hakediş...) biçimlendirilmiş olarak eklenir; toplam satırları =SUM formülüdür,
- en sona "İşlem Kaydı" sayfası eklenir.
"""
from __future__ import annotations

import copy
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .calisma import Calisma, KaynakSayfa, tablo_imzasi
from .yardimci import kod_sutunu_mu

BICIM_KODLARI = {
    "para": '#,##0.00 "₺"',
    "sayi": "#,##0.00",
    "tamsayi": "#,##0",
    "yuzde": "0.00%",
    "tarih": "DD.MM.YYYY",
    "metin": "@",
}
_INCE = Side(style="thin", color="BFBFBF")
KAYIT_SAYFASI = "İşlem Kaydı"
KAYIT_SUTUNLARI = ["Sıra", "Zaman", "Madde", "İşlem", "Sayfa", "Etkilenen Satır", "Açıklama"]


def otomatik_bicim(sutun: str, seri: pd.Series) -> str | None:
    """Biçim verilmemiş sütunlar için makul varsayılan."""
    if pd.api.types.is_datetime64_any_dtype(seri):
        return "tarih"
    if pd.api.types.is_bool_dtype(seri) or not pd.api.types.is_numeric_dtype(seri):
        return None
    if kod_sutunu_mu(sutun):
        return None
    dolu = seri.dropna()
    if pd.api.types.is_float_dtype(seri):
        return "sayi"
    return "tamsayi" if len(dolu) and dolu.abs().max() >= 1000 else None


def _hucre_degeri(v):
    if v is None or v is pd.NaT:
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):
        try:
            return v.item()
        except (ValueError, AttributeError):
            return v
    return v


# --------------------------------------------------------------------------- #
# Ana giriş
# --------------------------------------------------------------------------- #
def yaz(calisma: Calisma, hedef: str | Path | None = None) -> bytes:
    """Tüm çalışma kitabını tek dosya olarak yazar (ilk Excel'in üzerine; diğer dosyaların sayfaları eklenir)."""
    veri = kitap_yaz(calisma, _temel_dosya(calisma), list(calisma.sayfalar), calisma.islem_kaydi,
                     calisma.donusumler)
    if hedef:
        Path(hedef).parent.mkdir(parents=True, exist_ok=True)
        Path(hedef).write_bytes(veri)
    return veri


def kitap_yaz(calisma: Calisma, temel: str | None, sayfalar: list[str], kayitlar: list[dict],
              donusumler: list[dict], acilis: str | None = None) -> bytes:
    """Bir Excel dosyasını yazar: `temel` orijinal dosyanın kopyası üzerinde, yalnızca `sayfalar` ile.

    Klasörde çalışırken her dosya ayrı yazılır: o dosyadan gelen sayfalar yerinde güncellenir, o dosyaya ait yeni
    sayfalar (icmal, hakediş...) eklenir. Dosyada önceden 'İşlem Kaydı' varsa eski satırları korunur, yenileri eklenir.
    `acilis`: dosya Excel'de açılınca önde duracak sayfa (son değişen); verilmezse dosyanın kendi ayarı kalır.
    """
    if temel is None or temel not in calisma.dosyalar:
        temel = None
        wb = Workbook()
        wb.remove(wb.active)
    else:
        wb = load_workbook(BytesIO(calisma.dosyalar[temel]))
    istenen = [ad for ad in sayfalar if ad in calisma.sayfalar]
    # Tümüyle boş bir Excel'e yazılıyorsa boş 'Sayfa1' yeni tablonun yanında kalmasın
    bos_kitap = temel is not None and all(v is None for ws in wb.worksheets for s in ws.iter_rows(values_only=True)
                                          for v in s)
    bos_sayfalar = list(wb.worksheets) if bos_kitap else []
    yazilan: set[str] = set()

    # 1) Orijinal dosyadaki sayfalar: yerinde düzenle, yeniden adlandır veya kaldır
    if temel is not None:
        orijinalden = {k.orijinal_ad: (ad, k) for ad, k in calisma.kaynaklar.items()
                       if k.dosya == temel and ad in istenen}
        tablolu_orijinaller = {k.orijinal_ad for k in calisma.kaynaklar.values() if k.dosya == temel}
        for ws in list(wb.worksheets):
            if ws.title in orijinalden:
                ad, kaynak = orijinalden[ws.title]
                if _degisti_mi(calisma, ad, kaynak):
                    _kaynak_sayfayi_guncelle(ws, calisma, ad, kaynak)
                yazilan.add(ad)
            elif ws.title in tablolu_orijinaller:
                wb.remove(ws)  # bu sayfa çalışma kitabından silindi
        # Aynı adlı sayfalar (ör. iki dosyada da 'Sayfa1') yalnız bellekte ön ek alır; dosyadaki ad değişmez
        yeni_adlar = {k.orijinal_ad: calisma.dosyadaki_adi(ad) for ad, k in calisma.kaynaklar.items()
                      if k.dosya == temel and ad in istenen}
        for ws in wb.worksheets:
            if ws.title in yeni_adlar and ws.title != yeni_adlar[ws.title]:
                ws.title = yeni_adlar[ws.title]
        _formullerde_sayfa_adlarini_guncelle(wb, yeni_adlar)

    # 2) Yeni sayfalar ve diğer dosyalardan gelenler
    for ad in istenen:
        if ad in yazilan:
            continue
        if ad in wb.sheetnames:
            bos_sayfalar = [w for w in bos_sayfalar if w.title != ad]
            wb.remove(wb[ad])
        ws = wb.create_sheet(ad[:31])
        _yeni_sayfa_yaz(ws, calisma.sayfalar[ad], calisma.bicimler.get(ad, {}), calisma.toplamlar.get(ad))

    if len(wb.worksheets) > len(bos_sayfalar):
        for ws in bos_sayfalar:
            if ws.title not in istenen:
                wb.remove(ws)

    # 3) İşlem kaydı (dosyada önceki oturumlardan kalan satırlar korunur)
    if kayitlar or donusumler:
        onceki = []
        if KAYIT_SAYFASI in wb.sheetnames:
            onceki = _onceki_kayitlar(wb[KAYIT_SAYFASI])
            wb.remove(wb[KAYIT_SAYFASI])
        _islem_kaydi_yaz(wb.create_sheet(KAYIT_SAYFASI), kayitlar, donusumler, onceki)
    if not wb.worksheets:
        wb.create_sheet("Sayfa1")
    acilis = next((w for w in wb.worksheets if w.title == calisma.dosyadaki_adi(acilis or "")[:31] and w.sheet_state == "visible"), None)
    if acilis is not None:
        wb.active = wb.index(acilis)
        for ws in wb.worksheets:  # iki sayfa birlikte seçili kalırsa Excel'de yazılan ikisine birden girer
            ws.sheet_view.tabSelected = ws is acilis

    tampon = BytesIO()
    wb.save(tampon)
    return tampon.getvalue()


def _temel_dosya(calisma: Calisma) -> str | None:
    """Çıktının üzerine kurulacağı orijinal Excel: hâlâ sayfası olan ilk yüklenen dosya."""
    for dosya in calisma.dosyalar:
        if any(k.dosya == dosya and ad in calisma.sayfalar for ad, k in calisma.kaynaklar.items()):
            return dosya
    return next(iter(calisma.dosyalar), None)


def _degisti_mi(calisma: Calisma, ad: str, k: KaynakSayfa) -> bool:
    """Hiç dokunulmamış sayfa (ör. formüllü Özet) olduğu gibi kalsın."""
    if ad in calisma.toplamlar or any(d["sayfa"] == ad for d in calisma.donusumler):
        return True
    return tablo_imzasi(calisma.sayfalar[ad]) != k.imza


# --------------------------------------------------------------------------- #
# Orijinal sayfayı yerinde güncelleme
# --------------------------------------------------------------------------- #
def _kaynak_sayfayi_guncelle(ws, calisma: Calisma, ad: str, k: KaynakSayfa) -> None:
    df = calisma.sayfalar[ad]
    ilk = k.ilk_veri
    n = len(df)
    sutun_no = dict(k.sutunlar)
    sonraki = max(sutun_no.values(), default=0) + 1
    for s in df.columns:  # yeni sütunlar orijinal tablonun sağına
        if s not in sutun_no:
            sutun_no[s] = sonraki
            sonraki += 1
    silinen = [s for s in k.sutunlar if s not in df.columns]
    orijinal_sutunlar = set(k.sutunlar.values())

    # Biçim şablonları: aynı sıradaki orijinal satırdan, yoksa ilk veri satırından
    sablon_satir = {c: _stil(ws.cell(ilk, c)) for c in range(1, sonraki)}
    satir_stilleri = {r: {c: _stil(ws.cell(r, c)) for c in orijinal_sutunlar} for r in range(ilk, k.son_satir + 1)}
    baslik_stili = _stil(ws.cell(k.baslik_satiri, max(orijinal_sutunlar, default=1)))
    alt_hucreler = {r: {c: (ws.cell(r, c).value, _stil(ws.cell(r, c))) for c in range(1, sonraki)}
                    for r in k.alt_satirlar}
    alt_yukseklik = len(k.alt_satirlar)

    # Başlıklar
    for s, c in sutun_no.items():
        if s in df.columns:
            h = ws.cell(k.baslik_satiri, c)
            if h.value != s:
                h.value = s
            if c not in orijinal_sutunlar:
                _stil_uygula(h, baslik_stili)
                ws.column_dimensions[get_column_letter(c)].width = max(12, min(40, len(str(s)) + 4))
    for s in silinen:
        ws.cell(k.baslik_satiri, k.sutunlar[s]).value = None

    # Formül şablonları: başvurdukları sütunlar hâlâ yerindeyse formül yazılır
    formuller = {}
    for s, (sablon_r, f) in k.formuller.items():
        if s in df.columns and not _silinmis_sutuna_basvuru(f, k, silinen):
            formuller[s] = (sablon_r, f, get_column_letter(k.sutunlar[s]))

    # Eski veri + alt satır alanını boşalt (biçim kalır, değer silinir)
    eski_son = max([k.son_satir] + k.alt_satirlar)
    for r in range(ilk, max(eski_son, ilk + n + alt_yukseklik) + 1):
        for c in range(1, sonraki):
            ws.cell(r, c).value = None
    # Orijinalden kısa kaldıysa artık satırların biçimini de temizle
    for r in range(ilk + n + alt_yukseklik, eski_son + 1):
        for c in range(1, sonraki):
            _stil_uygula(ws.cell(r, c), _stil(ws.cell(eski_son + 50, c)))

    bicimler = calisma.bicimler.get(ad, {})
    for i in range(n):
        r = ilk + i
        stiller = satir_stilleri.get(r, sablon_satir)
        for s in df.columns:
            c = sutun_no[s]
            h = ws.cell(r, c)
            _stil_uygula(h, stiller.get(c) or sablon_satir.get(c))
            if s in formuller:
                sablon_r, f, harf = formuller[s]
                h.value = Translator(f, origin=f"{harf}{sablon_r}").translate_formula(f"{harf}{r}")
            else:
                h.value = _hucre_degeri(df[s].iloc[i])
                if k.son_satir < ilk and s in bicimler and h.number_format == "General":  # yalnız başlıklı şablon
                    h.number_format = BICIM_KODLARI.get(bicimler[s], "General")
            if c not in orijinal_sutunlar:
                _stil_uygula(h, _sade_stil(sablon_satir.get(min(orijinal_sutunlar, default=1))))
                bicim = bicimler.get(s) or otomatik_bicim(str(s), df[s])
                h.number_format = BICIM_KODLARI.get(bicim, "General")

    # Orijinal alt toplam satırlarını yeni veri aralığına göre yeniden yaz
    son = ilk + n - 1
    for j, r_eski in enumerate(k.alt_satirlar):
        r = son + 1 + j
        for c, (v, stil) in alt_hucreler[r_eski].items():
            h = ws.cell(r, c)
            _stil_uygula(h, stil)
            if isinstance(v, str) and v.startswith("="):
                v = re.sub(r"(\$?[A-Z]{1,3}\$?)" + str(ilk) + r":(\$?[A-Z]{1,3}\$?)" + str(k.son_satir) + r"(?!\d)",
                           lambda m: f"{m.group(1)}{ilk}:{m.group(2)}{son}", v)
            h.value = v

    # Asistanın eklediği toplam satırı (orijinalde alt toplam yoksa) =SUM formülüyle
    spec = calisma.toplamlar.get(ad)
    if spec and not k.alt_satirlar and n:
        r = son + 1
        secili = [s for s in spec["sutunlar"] if s in df.columns]
        etiket = next((s for s in df.columns if s not in secili), None)
        if etiket is not None:
            ws.cell(r, sutun_no[etiket]).value = spec.get("etiket") or "TOPLAM"
            ws.cell(r, sutun_no[etiket]).font = Font(bold=True)
        for s in secili:
            harf = get_column_letter(sutun_no[s])
            h = ws.cell(r, sutun_no[s])
            h.value = f"=SUM({harf}{ilk}:{harf}{son})"
            h.font = Font(bold=True)
            sablon = ws.cell(ilk, sutun_no[s])
            h.number_format = sablon.number_format if sablon.number_format != "General" else "#,##0.00"

    if ws.auto_filter and ws.auto_filter.ref:
        ws.auto_filter.ref = f"A{k.baslik_satiri}:{get_column_letter(sonraki - 1)}{max(son, k.baslik_satiri)}"


def _silinmis_sutuna_basvuru(formul: str, k: KaynakSayfa, silinen: list[str]) -> bool:
    harfler = {get_column_letter(k.sutunlar[s]) for s in silinen}
    return any(m.group(1) in harfler for m in re.finditer(r"\$?([A-Z]{1,3})\$?\d+", formul))


def _stil(h):
    """Hücre biçimi (openpyxl'in biçim dizini; kopyalaması hızlıdır)."""
    return copy.copy(h._style) if h.has_style else None


def _sade_stil(stil):
    """Yeni sütun hücresi için komşu sütunun kenarlık/yazı tipi; sayı biçimi ayrıca verilir."""
    return stil


def _stil_uygula(h, stil) -> None:
    if stil is not None:
        h._style = copy.copy(stil)


def _formullerde_sayfa_adlarini_guncelle(wb, yeni_adlar: dict[str, str]) -> None:
    degisen = {e: y for e, y in yeni_adlar.items() if e != y}
    if not degisen:
        return
    for ws in wb.worksheets:
        for satir in ws.iter_rows():
            for h in satir:
                if isinstance(h.value, str) and h.value.startswith("="):
                    v = h.value
                    for eski, yeni in degisen.items():
                        v = v.replace(f"'{eski}'!", f"'{yeni}'!")
                        v = re.sub(rf"(?<!['\w]){re.escape(eski)}!", f"'{yeni}'!", v)
                    h.value = v


# --------------------------------------------------------------------------- #
# Yeni sayfalar
# --------------------------------------------------------------------------- #
def _yeni_sayfa_yaz(ws, df: pd.DataFrame, bicimler: dict[str, str], toplam: dict | None) -> None:
    sutunlar = list(df.columns)
    for c, s in enumerate(sutunlar, start=1):
        ws.cell(1, c, str(s))
    for i, satir in enumerate(df.itertuples(index=False), start=2):
        for c, v in enumerate(satir, start=1):
            ws.cell(i, c, _hucre_degeri(v))
    son = len(df) + 1
    toplam_var = False
    if toplam:
        secili = [s for s in toplam.get("sutunlar", []) if s in sutunlar]
        if secili and len(df):
            r = son + 1
            etiket = next((s for s in sutunlar if s not in secili), None)
            if etiket is not None:
                ws.cell(r, sutunlar.index(etiket) + 1, toplam.get("etiket") or "TOPLAM")
            haric = toplam.get("haric_etiket")
            detay = [i + 2 for i, v in enumerate(df[sutunlar[0]].astype(str))
                     if not (haric and haric in v)] if haric else None
            for s in secili:
                harf = get_column_letter(sutunlar.index(s) + 1)
                if detay is None:
                    formul = f"=SUM({harf}2:{harf}{son})"
                else:
                    formul = "=SUM(" + ",".join(f"{harf}{a}:{harf}{b}" for a, b in _araliklar(detay)) + ")"
                ws.cell(r, sutunlar.index(s) + 1, formul)
            toplam_var = True
    _bicimle(ws, df, bicimler, toplam_var)


def _araliklar(satirlar: list[int]) -> list[tuple[int, int]]:
    """[2,3,4,6,7] → [(2,4),(6,7)]"""
    sonuc = []
    for r in satirlar:
        if sonuc and r == sonuc[-1][1] + 1:
            sonuc[-1] = (sonuc[-1][0], r)
        else:
            sonuc.append((r, r))
    return sonuc


def _bicimle(ws, df: pd.DataFrame, bicimler: dict[str, str], toplam_var: bool) -> None:
    for hucre in ws[1]:
        hucre.font = Font(bold=True)
        hucre.fill = PatternFill("solid", fgColor="DDEBF7")
        hucre.alignment = Alignment(wrap_text=True, vertical="center")
        hucre.border = Border(top=_INCE, bottom=_INCE, left=_INCE, right=_INCE)
    for i, sutun in enumerate(df.columns, start=1):
        harf = get_column_letter(i)
        bicim = bicimler.get(sutun) or otomatik_bicim(str(sutun), df[sutun])
        kod = BICIM_KODLARI.get(bicim or "")
        if kod:
            for hucre in ws[harf][1:]:
                hucre.number_format = kod
        uzunluk = max([len(str(sutun)) * 0.9] + [len(_gorunum(v)) for v in df[sutun].head(300)])
        ws.column_dimensions[harf].width = min(max(uzunluk + 2, 9), 60)
    if toplam_var and ws.max_row > 1:
        for hucre in ws[ws.max_row]:
            hucre.font = Font(bold=True)
            hucre.fill = PatternFill("solid", fgColor="F2F2F2")
            hucre.border = Border(top=Side(style="medium"))
    ws.freeze_panes = "A2"
    if ws.max_row > 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row - (1 if toplam_var else 0)}"


def islem_kaydi_oku(veri: bytes) -> list[dict]:
    """Excel dosyasındaki 'İşlem Kaydı' sayfasının satırları (daha önceki çalışmalarda yapılanlar)."""
    try:
        wb = load_workbook(BytesIO(veri), read_only=True)
    except Exception:  # noqa: BLE001 - .xls / .csv / bozuk dosya: kayıt yok say
        return []
    try:
        return _onceki_kayitlar(wb[KAYIT_SAYFASI]) if KAYIT_SAYFASI in wb.sheetnames else []
    finally:
        wb.close()


def _onceki_kayitlar(ws) -> list[dict]:
    satirlar = list(ws.iter_rows(values_only=True))
    if not satirlar:
        return []
    basliklar = [str(b) if b is not None else "" for b in satirlar[0]]
    return [{b: v for b, v in zip(basliklar, satir) if b} for satir in satirlar[1:]
            if any(v not in (None, "") for v in satir)]


def _islem_kaydi_yaz(ws, kayitlar_: list[dict], donusumler: list[dict], onceki: list[dict] | None = None) -> None:
    kayitlar = [{**k, "Zaman": k.get("Zaman") or ""} for k in (onceki or [])]
    for d in donusumler:
        kayitlar.append({"Zaman": "", "Madde": "", "İşlem": "Metin tutar sayıya çevrildi", "Sayfa": d["sayfa"],
                         "Etkilenen Satır": 1,
                         "Açıklama": f"{d['harf']}{d['satir']} hücresindeki '{d['eski']}' yazısı sayı olarak "
                                     f"kaydedildi ({d['sutun']})"})
    kayitlar += kayitlar_
    df = pd.DataFrame([{**{s: k.get(s, "") for s in KAYIT_SUTUNLARI}, "Sıra": i}
                       for i, k in enumerate(kayitlar, start=1)], columns=KAYIT_SUTUNLARI)
    for c, s in enumerate(KAYIT_SUTUNLARI, start=1):
        ws.cell(1, c, s)
    for i, satir in enumerate(df.itertuples(index=False), start=2):
        for c, v in enumerate(satir, start=1):
            ws.cell(i, c, _hucre_degeri(v))
    _bicimle(ws, df, {}, False)
    ws.column_dimensions["G"].width = 90
    for h in ws["G"]:
        h.alignment = Alignment(wrap_text=True, vertical="top")


def _gorunum(v) -> str:
    if isinstance(v, float):
        return f"{v:,.2f}"
    if hasattr(v, "strftime"):
        return "00.00.0000"
    return str(v)


def simdi() -> str:
    return datetime.now().strftime("%d.%m.%Y %H:%M")
