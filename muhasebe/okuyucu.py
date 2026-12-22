"""Yüklenen dosyaları okur: Excel/CSV sayfaları çalışma kitabına, PDF/Word/metin belgelere eklenir."""
from __future__ import annotations

import io
from pathlib import Path

import pandas as pd

from .calisma import Belge, Calisma
from .yardimci import AracHatasi, kod_sutunu_mu, metin_mi, sayisal_mi, sayiya_cevir

EXCEL_UZANTILARI = {".xlsx", ".xlsm", ".xls"}
GORSEL_UZANTILARI = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
DESTEKLENEN = sorted(EXCEL_UZANTILARI | GORSEL_UZANTILARI | {".csv", ".pdf", ".docx", ".txt"})


def dosya_ekle(calisma: Calisma, dosya_adi: str, veri: bytes, bos_olabilir: bool = False) -> str:
    """Dosyayı türüne göre ekler, kullanıcıya gösterilecek kısa mesaj döner. `bos_olabilir`: verisi olmayan Excel de
    açılır (başka bir dosyanın özeti içine yazılabilsin diye)."""
    uzanti = Path(dosya_adi).suffix.lower()
    kok = Path(dosya_adi).stem
    if uzanti in (".xlsx", ".xlsm"):
        from .excel_okuyucu import excel_oku as kaynakli_oku
        okunan, donusumler = kaynakli_oku(veri, dosya_adi)
        if not okunan and bos_olabilir:
            calisma.dosyalar[dosya_adi] = veri
            return f"{kok}: boş Excel dosyası"
        if not okunan:
            raise AracHatasi("Excel dosyasında veri içeren sayfa bulunamadı.")
        calisma.dosyalar[dosya_adi] = veri
        mesaj = _sayfalari_ekle(calisma, kok, {ad: df for ad, df, _ in okunan},
                                kaynaklar={ad: k for ad, _, k in okunan})
        for d in donusumler:
            d["sayfa"] = next((s for s, k in calisma.kaynaklar.items()
                               if k.dosya == dosya_adi and k.orijinal_ad == d["sayfa"]), d["sayfa"])
        calisma.donusumler.extend(donusumler)
        if donusumler:
            ornek = ", ".join(f"{d['eski']}" for d in donusumler[:3])
            mesaj += f". Metin olarak yazılmış {len(donusumler)} tutar sayıya çevrildi ({ornek})"
        return mesaj
    if uzanti in EXCEL_UZANTILARI:
        sayfalar = excel_oku(veri, uzanti)
        return _sayfalari_ekle(calisma, kok, sayfalar)
    if uzanti == ".csv":
        return _sayfalari_ekle(calisma, kok, {kok: csv_oku(veri)})
    if uzanti in GORSEL_UZANTILARI:
        from .gorsel import _kucult, markdown_tablolari
        from .ocr import metni_oku
        from .planlayici import ocr_duzelt
        metin, yontem = metni_oku([veri])
        metin = ocr_duzelt(metin)
        try:
            onizleme = _kucult(veri)
        except Exception:  # noqa: BLE001
            onizleme = None
        belge = Belge(dosya_adi, "gorsel", metin, markdown_tablolari(metin), gorsel=onizleme)
        calisma.belgeler[belge.ad] = belge
        return (f"{belge.ad}: görseldeki yazı okundu ({yontem}). Görselden okunan rakamları kontrol etmenizi "
                "öneririm.")
    if uzanti == ".pdf":
        belge = pdf_oku(dosya_adi, veri)
        if not belge.metin.strip():
            from .ocr import metni_oku, pdf_sayfa_goruntuleri
            from .planlayici import ocr_duzelt
            try:
                metin, yontem = metni_oku(pdf_sayfa_goruntuleri(veri))
                belge.metin = ocr_duzelt(metin)
                belge.tur = "pdf"
                calisma.belgeler[belge.ad] = belge
                return (f"{belge.ad}: taranmış PDF; {belge.sayfa_sayisi} sayfa {yontem} ile okundu. Taranmış "
                        "belgelerde rakamları kontrol etmenizi öneririm.")
            except AracHatasi:
                pass
    elif uzanti == ".docx":
        belge = word_oku(dosya_adi, veri)
    elif uzanti == ".txt":
        belge = Belge(dosya_adi, "metin", _metni_coz(veri))
    elif uzanti == ".doc":
        raise AracHatasi("Eski .doc biçimi okunamıyor. Lütfen Word'de 'Farklı Kaydet → .docx' yapıp yükleyin.")
    else:
        raise AracHatasi(f"'{uzanti}' dosyası desteklenmiyor. Desteklenenler: {', '.join(DESTEKLENEN)}")
    calisma.belgeler[belge.ad] = belge
    uyari = " Metin çıkarılamadı (taranmış/resim PDF olabilir)." if not belge.metin.strip() else ""
    return f"{belge.ad}: {belge.sayfa_sayisi} sayfa, {len(belge.tablolar)} tablo okundu.{uyari}"


def _sayfalari_ekle(calisma: Calisma, kok: str, sayfalar: dict[str, pd.DataFrame],
                    kaynaklar: dict | None = None) -> str:
    eklenen = []
    for ad, df in sayfalar.items():
        hedef = ad
        if hedef in calisma.sayfalar:  # aynı adlı sayfa varsa dosya adını ön ek yap
            hedef = f"{kok[:15]}-{ad}"[:31]
        n = 2
        while hedef in calisma.sayfalar:
            hedef = f"{ad[:27]} ({n})"
            n += 1
        calisma.sayfalar[hedef] = df
        if kaynaklar and ad in kaynaklar:
            from .calisma import tablo_imzasi
            kaynaklar[ad].imza = tablo_imzasi(df)
            kaynaklar[ad].acilis_adi = hedef
            calisma.kaynaklar[hedef] = kaynaklar[ad]
        eklenen.append(f"'{hedef}' ({len(df)} satır)")
    if calisma.aktif is None and calisma.sayfalar:
        calisma.aktif = next(iter(calisma.sayfalar))
    return f"{kok}: {len(eklenen)} sayfa eklendi: {', '.join(eklenen)}"


# --------------------------------------------------------------------------- #
# Excel / CSV
# --------------------------------------------------------------------------- #
def excel_oku(veri: bytes, uzanti: str = ".xlsx") -> dict[str, pd.DataFrame]:
    motor = "xlrd" if uzanti == ".xls" else None
    try:
        hamlar = pd.read_excel(io.BytesIO(veri), sheet_name=None, header=None, engine=motor)
    except Exception as e:  # noqa: BLE001
        raise AracHatasi(f"Excel dosyası okunamadı: {e}") from e
    sonuc = {}
    for ad, ham in hamlar.items():
        df = tabloyu_duzenle(ham)
        if df is not None:
            sonuc[str(ad).strip()[:31] or "Sayfa"] = df
    if not sonuc:
        raise AracHatasi("Excel dosyasında veri içeren sayfa bulunamadı.")
    return sonuc


def csv_oku(veri: bytes) -> pd.DataFrame:
    metin = _metni_coz(veri)
    ilk = metin.splitlines()[0] if metin else ""
    ayrac = max([";", ",", "\t", "|"], key=ilk.count)
    ham = pd.read_csv(io.StringIO(metin), sep=ayrac, header=None, dtype=str, keep_default_na=False)
    ham = ham.replace("", None)
    df = tabloyu_duzenle(ham)
    if df is None:
        raise AracHatasi("CSV dosyası boş.")
    return df


def _metni_coz(veri: bytes) -> str:
    for kodlama in ("utf-8-sig", "cp1254", "latin-1"):
        try:
            return veri.decode(kodlama)
        except UnicodeDecodeError:
            continue
    return veri.decode("utf-8", errors="replace")


def baslik_satirini_bul(ham: pd.DataFrame) -> int:
    """Başlık satırını bulur: üstteki kurum adı/başlık satırlarını atlar.

    İlk 30 satırda, en dolu satırın doluluğunun en az %60'ı kadar dolu ve çoğunlukla metin içeren
    ilk satır başlık kabul edilir.
    """
    ilk = ham.head(30)
    dolu = ilk.notna().sum(axis=1)
    if dolu.empty or dolu.max() == 0:
        return 0
    esik = max(2, round(dolu.max() * 0.6)) if dolu.max() >= 2 else 1
    for i, satir in ilk.iterrows():
        degerler = satir.dropna()
        if len(degerler) < esik:
            continue
        metin_orani = sum(isinstance(v, str) and not _sayi_gibi(v) for v in degerler) / len(degerler)
        if metin_orani >= 0.6:
            return ilk.index.get_loc(i)
    return 0


def _sayi_gibi(v: str) -> bool:
    try:
        float(str(v).replace(".", "").replace(",", "."))
        return True
    except ValueError:
        return False


def tabloyu_duzenle(ham: pd.DataFrame) -> pd.DataFrame | None:
    ham = ham.dropna(how="all").dropna(axis=1, how="all")
    if ham.empty:
        return None
    b = baslik_satirini_bul(ham)
    basliklar = _basliklari_temizle(ham.iloc[b].tolist())
    df = ham.iloc[b + 1:].copy()
    df.columns = basliklar
    df = df.dropna(how="all").reset_index(drop=True)
    df = df.infer_objects()
    for s in df.columns:
        if not metin_mi(df[s]):
            continue
        dolu = df[s].dropna()
        if dolu.empty:
            continue
        # Excel'de sayı olarak girilmiş hücreler (metin olarak girilenler metin kalır: VKN, kod vb.)
        if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in dolu):
            df[s] = pd.to_numeric(df[s], errors="coerce")
        elif all(hasattr(v, "year") for v in dolu):
            df[s] = pd.to_datetime(df[s], errors="coerce")
        elif all(isinstance(v, str) for v in dolu) and not kod_sutunu_mu(s) and sayisal_mi(df[s], 1.0):
            # CSV gibi her şeyin metin geldiği dosyalarda tutar sütunları
            df[s] = sayiya_cevir(df[s])
    return df


def _basliklari_temizle(ham_basliklar: list) -> list[str]:
    sonuc: list[str] = []
    for i, b in enumerate(ham_basliklar, start=1):
        if b is None or (isinstance(b, float) and pd.isna(b)) or str(b).strip() == "":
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
# PDF / Word
# --------------------------------------------------------------------------- #
def _tablo_satirlarindan(satirlar: list[list]) -> pd.DataFrame | None:
    satirlar = [[("" if h is None else " ".join(str(h).split())) for h in s] for s in satirlar if s]
    satirlar = [s for s in satirlar if any(h for h in s)]
    if len(satirlar) < 1:
        return None
    genislik = max(len(s) for s in satirlar)
    satirlar = [s + [""] * (genislik - len(s)) for s in satirlar]
    df = pd.DataFrame(satirlar[1:], columns=_basliklari_temizle(satirlar[0]))
    return df.replace("", None).infer_objects()


def pdf_oku(ad: str, veri: bytes) -> Belge:
    import pdfplumber

    metinler, tablolar = [], []
    try:
        with pdfplumber.open(io.BytesIO(veri)) as pdf:
            for i, sayfa in enumerate(pdf.pages, start=1):
                metin = sayfa.extract_text() or ""
                metinler.append(f"[Sayfa {i}]\n{metin}")
                for t in sayfa.extract_tables():
                    df = _tablo_satirlarindan(t)
                    if df is not None:
                        tablolar.append(df)
            sayfa_sayisi = len(pdf.pages)
    except Exception as e:  # noqa: BLE001
        raise AracHatasi(f"PDF okunamadı: {e}") from e
    metin = "\n\n".join(metinler)
    if not any(m.split("]", 1)[1].strip() for m in metinler):
        metin = ""
    return Belge(ad, "pdf", metin, tablolar, sayfa_sayisi)


def word_oku(ad: str, veri: bytes) -> Belge:
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    try:
        d = docx.Document(io.BytesIO(veri))
    except Exception as e:  # noqa: BLE001
        raise AracHatasi(f"Word dosyası okunamadı: {e}") from e
    parcalar, tablolar = [], []
    # Paragraf ve tabloları belgedeki sırasıyla dolaş
    for oge in d.element.body.iterchildren():
        etiket = oge.tag.rsplit("}", 1)[-1]
        if etiket == "p":
            metin = Paragraph(oge, d).text.strip()
            if metin:
                parcalar.append(metin)
        elif etiket == "tbl":
            tablo = Table(oge, d)
            satirlar = [[h.text for h in satir.cells] for satir in tablo.rows]
            df = _tablo_satirlarindan(satirlar)
            if df is not None:
                tablolar.append(df)
                parcalar.append(f"[Tablo {len(tablolar)}: {' | '.join(map(str, df.columns))}]")
                for satir in df.head(15).itertuples(index=False):
                    parcalar.append("  " + " | ".join("" if v is None else str(v) for v in satir))
    return Belge(ad, "word", "\n".join(parcalar), tablolar, 1)
