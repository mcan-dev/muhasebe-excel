"""Çalışma kitabı: birden fazla sayfa (tablo) ve okunmuş belgeler (PDF/Word).

Asistan her zaman en son duruma göre çalışır. Her sohbet turunda, ilk değişiklikten önce
durumun bir kopyası alınır; böylece "geri al" bir önceki tura döner.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Any

import pandas as pd

from .yardimci import AracHatasi, sayiya_cevir, tr_kucuk

__all__ = ["AracHatasi", "Belge", "Calisma", "KaynakSayfa", "sutun_listesi"]

MAKS_GERI_AL = 30


@dataclass
class Belge:
    """Okunmuş bir PDF/Word/metin belgesi. Değiştirilmez; sadece okunur."""
    ad: str
    tur: str  # "pdf" | "word" | "metin" | "gorsel"
    metin: str
    tablolar: list[pd.DataFrame] = field(default_factory=list)
    sayfa_sayisi: int = 1
    gorsel: bytes | None = field(default=None, repr=False)  # görsel belgelerde küçültülmüş resim (önizleme için)

    def ozet(self) -> str:
        return (f"{self.ad} ({self.tur.upper()}, {self.sayfa_sayisi} sayfa, {len(self.metin)} karakter, "
                f"{len(self.tablolar)} tablo)")


@dataclass
class KaynakSayfa:
    """Excel'den okunan bir sayfanın orijinal dosyadaki yeri. İndirmede orijinal dosya bu bilgiyle düzenlenir
    (başlık satırları, formüller, biçimler ve dokunulmayan sayfalar korunur)."""
    dosya: str                      # orijinal Excel dosyasının adı
    orijinal_ad: str                # dosyadaki sayfa adı
    baslik_satiri: int              # sütun adlarının bulunduğu Excel satırı (1'den başlar)
    ilk_veri: int                   # ilk veri satırı
    son_satir: int                  # orijinal son veri satırı
    sutunlar: dict[str, int]        # sütun adı -> Excel sütun numarası
    formuller: dict[str, tuple[int, str]] = field(default_factory=dict)  # sütun -> (şablon satırı, formül)
    alt_satirlar: list[int] = field(default_factory=list)  # verinin altındaki toplam satırları
    acilis_adi: str = ""            # açıldığında çalışma kitabında aldığı ad (iki dosyada aynı ad varsa ön ekli)
    imza: str = ""                  # okunduğu andaki içerik imzası (dokunulmayan sayfa aynen kalsın diye)


def _oran_sutunu(sutun) -> bool:
    """KDV %, KDV Oranı gibi oran sütunları toplanmaz (oranların toplamı anlamsızdır)."""
    k = tr_kucuk(str(sutun))
    return "%" in k or "oran" in k or "yüzde" in k


def tablo_imzasi(df: pd.DataFrame) -> str:
    try:
        icerik = int(pd.util.hash_pandas_object(df.astype(str).reset_index(drop=True)).sum())  # satır sırası da sayılır
    except Exception:  # noqa: BLE001
        icerik = hash(df.to_csv())
    return f"{list(df.columns)}|{df.shape}|{icerik}"


@dataclass
class Calisma:
    sayfalar: dict[str, pd.DataFrame] = field(default_factory=dict)
    # sayfa -> {sütun -> "para" | "sayi" | "tarih" | "yuzde" | "metin"}
    bicimler: dict[str, dict[str, str]] = field(default_factory=dict)
    # sayfa -> {"sutunlar": [...], "etiket": "TOPLAM"}; toplam satırı her çıktıda yeniden hesaplanır
    toplamlar: dict[str, dict[str, Any]] = field(default_factory=dict)
    belgeler: dict[str, Belge] = field(default_factory=dict)
    aktif: str | None = None  # en son üzerinde çalışılan sayfa
    gecmis: list["Calisma"] = field(default_factory=list, repr=False)
    # Bu turda değiştirilmesine izin verilmeyen sayfalar (kullanıcının mesajında anılmayanlar)
    korunan: set[str] = field(default_factory=set, repr=False)
    # Excel'den gelen sayfaların orijinal dosyadaki yeri ve orijinal dosyalar (indirmede korunmak üzere)
    kaynaklar: dict[str, KaynakSayfa] = field(default_factory=dict)
    dosyalar: dict[str, bytes] = field(default_factory=dict, repr=False)
    # Okurken metinden sayıya çevrilen tutarlar: {"sayfa", "satir", "sutun", "eski", "yeni"}
    donusumler: list[dict[str, Any]] = field(default_factory=list)
    # "İşlem Kaydı" sayfası: ne, neden, kaç satır, hangi madde
    islem_kaydi: list[dict[str, Any]] = field(default_factory=list)
    # Sayfa -> ait olduğu dosya (Excel'den okunanlar ve başka bir dosyaya yazılmak üzere hazırlananlar)
    sayfa_dosyasi: dict[str, str] = field(default_factory=dict)
    # Birbirine bağlı dosyalar: kaynak değişince özeti yeniden hesaplanır (baglanti.py)
    baglantilar: list[dict[str, Any]] = field(default_factory=list)
    # Onay bekleyen işlem: {"arac", "parametreler", "ozet", "madde"}
    bekleyen: dict[str, Any] | None = None
    # Yazıdan çıkarılan iş planı (planlayici.Plan)
    plan: Any = None
    madde: str | None = None  # şu an uygulanan plan maddesi (işlem kaydı için)
    kullanici_metinleri: list[str] = field(default_factory=list, repr=False)
    son_istek: str = field(default="", repr=False)  # şu an işlenen istek (mesaj veya plan maddesi)
    # Araç denemesi sırasında araçların doldurduğu açıklamalar (onay metni ve işlem kaydı için)
    onizleme: str | None = field(default=None, repr=False)
    kayit: dict[str, Any] | None = field(default=None, repr=False)
    _tur_kopyasi_alindi: bool = field(default=False, repr=False)

    def __setstate__(self, durum: dict) -> None:  # bu alanlardan önceki kayıtlar da açılsın
        self.__dict__.update({"sayfa_dosyasi": {}, "baglantilar": [], **durum})

    # ------------------------------------------------------------------ #
    # Sayfa ↔ dosya
    # ------------------------------------------------------------------ #
    def sayfa_dosyasini_bul(self, sayfa: str) -> str | None:
        k = self.kaynaklar.get(sayfa)
        return k.dosya if k is not None else self.sayfa_dosyasi.get(sayfa)

    def dosyadaki_adi(self, sayfa: str) -> str:
        k = self.kaynaklar.get(sayfa)
        if k is None:
            return sayfa
        return k.orijinal_ad if sayfa == (getattr(k, "acilis_adi", "") or k.orijinal_ad) else sayfa

    def dosya_sayfasi(self, dosya: str, ad: str) -> str | None:
        """Bir dosyadaki sayfanın çalışma kitabındaki adı (aynı adlı sayfalara dosya adı ön ek yapılabiliyor)."""
        return next((s for s in self.sayfalar if self.sayfa_dosyasini_bul(s) == dosya
                     and ad in (self.dosyadaki_adi(s), s)), None)

    # ------------------------------------------------------------------ #
    # Sayfa erişimi
    # ------------------------------------------------------------------ #
    def sayfa_adi(self, ad: str | None) -> str:
        """Verilen adı (büyük/küçük harf, boşluk farkıyla da) mevcut bir sayfaya çözer."""
        if not self.sayfalar:
            raise AracHatasi("Çalışma kitabında hiç sayfa yok. Önce bir Excel dosyası yüklenmeli.")
        if ad is None or str(ad).strip() == "":
            if self.aktif in self.sayfalar:
                return self.aktif
            if len(self.sayfalar) == 1:
                return next(iter(self.sayfalar))
            raise AracHatasi(f"Hangi sayfa? 'sayfa' parametresini ver. Sayfalar: {self._liste()}")
        if ad in self.sayfalar:
            return ad
        hedef = _sadelestir(str(ad))
        for mevcut in self.sayfalar:
            if _sadelestir(mevcut) == hedef:
                return mevcut
        raise AracHatasi(f"'{ad}' adında sayfa yok. Mevcut sayfalar: {self._liste()}")

    def df(self, ad: str | None) -> pd.DataFrame:
        return self.sayfalar[self.sayfa_adi(ad)]

    def yaz(self, ad: str, df: pd.DataFrame) -> str:
        """Sayfayı yazar (yoksa oluşturur) ve aktif sayfa yapar. Gerçek adı döner."""
        ad = self._gecerli_ad(ad)
        tekrar = df.columns[df.columns.duplicated()].tolist()
        if tekrar:
            raise AracHatasi(f"Aynı adlı birden fazla sütun oluşuyor: {', '.join(map(str, tekrar))}. "
                             "Yeniden adlandırmada mevcut bir sütunun adını verme.")
        mevcut = next((m for m in self.sayfalar if _sadelestir(m) == _sadelestir(ad)), None)
        ad = mevcut or ad
        self.sayfalar[ad] = df.reset_index(drop=True)
        self.aktif = ad
        # Artık var olmayan sütunların biçim/toplam bilgisini temizle
        if ad in self.bicimler:
            self.bicimler[ad] = {k: v for k, v in self.bicimler[ad].items() if k in df.columns}
        return ad

    def sil(self, ad: str) -> None:
        ad = self.sayfa_adi(ad)
        del self.sayfalar[ad]
        self.bicimler.pop(ad, None)
        self.toplamlar.pop(ad, None)
        self.sayfa_dosyasi.pop(ad, None)
        self.kaynaklar = {k: v for k, v in self.kaynaklar.items() if k != ad}
        if self.aktif == ad:
            self.aktif = next(iter(self.sayfalar), None)

    def yeniden_adlandir(self, ad: str, yeni: str) -> str:
        ad = self.sayfa_adi(ad)
        yeni = self._gecerli_ad(yeni)
        if yeni != ad and any(_sadelestir(m) == _sadelestir(yeni) for m in self.sayfalar if m != ad):
            raise AracHatasi(f"'{yeni}' adında başka bir sayfa zaten var.")
        self.sayfalar = {(yeni if k == ad else k): v for k, v in self.sayfalar.items()}
        dosya = self.sayfa_dosyasini_bul(ad)
        for b in self.baglantilar:
            for taraf in ("kaynak", "hedef"):
                if b[taraf] == dosya and b[f"{taraf}_sayfa"] in (ad, self.dosyadaki_adi(ad)):
                    b[f"{taraf}_sayfa"] = yeni
        for sozluk in (self.bicimler, self.toplamlar, self.sayfa_dosyasi):
            if ad in sozluk:
                sozluk[yeni] = sozluk.pop(ad)
        if ad in self.kaynaklar:
            self.kaynaklar = {(yeni if k == ad else k): v for k, v in self.kaynaklar.items()}
        if self.aktif == ad:
            self.aktif = yeni
        return yeni

    def istek_metni(self) -> str:
        """Şu anki isteğin kendisi. Plan adımında yalnızca o madde: mesajın devamındaki yönlendirme ve önceki
        maddelerin sonuçları bu maddenin isteği sayılmaz."""
        istek = self.son_istek or ""
        return istek.splitlines()[0] if istek.startswith("PLAN ADIMI") else istek

    def yeni_tablo_adi(self, ad: str, varsayilan: str) -> str:
        """Hazırlanacak yeni tablonun sayfa adı. Dosyada baştan var olan bir sayfa (ör. formüllü 'Özet') ya da yazının
        başka bir maddesinde hazırlanan tablo, istekte 'X sayfası' diye anılmadıkça ezilmez."""
        def korunur(aday: str) -> bool:
            mevcut = next((m for m in self.sayfalar if _sadelestir(m) == _sadelestir(aday)), None)
            if mevcut is None or re.search(rf"{re.escape(_sadelestir(mevcut))}\W{{0,3}}sayfa", istek):
                return False
            baska_madde = bool(self.madde) and any(
                k.get("Madde") != self.madde and mevcut in str(k.get("Sayfa", "")).split(", ")
                for k in self.islem_kaydi)
            return mevcut in self.kaynaklar or baska_madde

        istek = _sadelestir(self.istek_metni())
        if not korunur(ad):
            return ad
        adaylar = [varsayilan, *(f"{varsayilan[:27]} {i}" for i in range(2, 100))]
        return next(a for a in adaylar if not korunur(a))

    def _gecerli_ad(self, ad: str) -> str:
        ad = str(ad).strip()
        for c in '[]:*?/\\':
            ad = ad.replace(c, "-")
        if not ad:
            raise AracHatasi("Sayfa adı boş olamaz.")
        if len(ad) > 31:
            raise AracHatasi(f"Excel sayfa adı en fazla 31 karakter olabilir: '{ad}' ({len(ad)} karakter). "
                             "Daha kısa bir ad ver.")
        return ad

    def _liste(self) -> str:
        return ", ".join(f"'{s}'" for s in self.sayfalar)

    # ------------------------------------------------------------------ #
    # Toplam satırı ve çıktı
    # ------------------------------------------------------------------ #
    def toplam_satiri(self, ad: str) -> dict[str, Any] | None:
        spec = self.toplamlar.get(ad)
        df = self.sayfalar.get(ad)
        if not spec or df is None:
            return None
        sutunlar = [s for s in spec["sutunlar"] if s in df.columns and not _oran_sutunu(s)]
        if not sutunlar:
            return None
        haric = spec.get("haric_etiket")
        if haric and len(df.columns):
            df = df[~df[df.columns[0]].astype(str).str.contains(haric, regex=False, na=False)]
        satir: dict[str, Any] = {s: round(float(sayiya_cevir(df[s]).sum()), 6) for s in sutunlar}
        etiket_sutunu = next((s for s in df.columns if s not in sutunlar), None)
        if etiket_sutunu is not None:
            satir[etiket_sutunu] = spec.get("etiket") or "TOPLAM"
        return satir

    def cikti(self, ad: str) -> pd.DataFrame:
        """Gösterilecek/indirilecek sayfa: veri + (varsa) güncel toplam satırı."""
        df = self.sayfalar[ad]
        satir = self.toplam_satiri(ad)
        if satir is None:
            return df
        return pd.concat([df, pd.DataFrame([satir])], ignore_index=True)

    # ------------------------------------------------------------------ #
    # Geri alma
    # ------------------------------------------------------------------ #
    def formulleri_hesapla(self, ad: str) -> None:
        """Excel'den gelen formüllü sütunları (ör. KDV = Matrah × Oran) tablodaki güncel değerlerle yeniden hesaplar;
        böylece ekranda görülen ve indirilen Excel'de çıkacak değerler aynı olur."""
        k = self.kaynaklar.get(ad)
        df = self.sayfalar.get(ad)
        if k is None or df is None or not k.formuller:
            return
        from openpyxl.utils import get_column_letter

        from .excel_okuyucu import _basit_hesapla

        from .excel_okuyucu import vektorel_hesapla

        harften = {get_column_letter(n): s for s, n in k.sutunlar.items() if s in df.columns}
        df = df.copy()
        for s, (sablon_r, f) in k.formuller.items():
            if s not in df.columns:
                continue
            sonuc = vektorel_hesapla(f, sablon_r, lambda h: df[harften[h]] if h in harften else None)
            if sonuc is not None:
                df[s] = sonuc.where(sonuc.notna(), df[s]) if pd.api.types.is_numeric_dtype(df[s]) else sonuc
        self.sayfalar[ad] = df

    def kopya(self) -> "Calisma":
        """Geri alma için durum kopyası (belgeler ve orijinal dosyalar değişmediği için paylaşılır)."""
        return Calisma(
            sayfalar={k: v.copy() for k, v in self.sayfalar.items()},
            bicimler=copy.deepcopy(self.bicimler),
            toplamlar=copy.deepcopy(self.toplamlar),
            belgeler=dict(self.belgeler),
            aktif=self.aktif,
            kaynaklar=dict(self.kaynaklar),
            dosyalar=self.dosyalar,
            donusumler=list(self.donusumler),
            islem_kaydi=[dict(k) for k in self.islem_kaydi],
            sayfa_dosyasi=dict(self.sayfa_dosyasi),
            baglantilar=copy.deepcopy(self.baglantilar),
            plan=self.plan,  # plan ilerlemesi araç denemeleri ve geri almadan bağımsız tek nesnedir
            madde=self.madde,
            kullanici_metinleri=self.kullanici_metinleri,
            son_istek=self.son_istek,
        )

    def durumu_al(self, diger: "Calisma") -> None:
        """Başka bir kopyanın (araç denemesi veya geri alma) verisini bu nesneye aktarır."""
        self.sayfalar, self.bicimler, self.toplamlar = diger.sayfalar, diger.bicimler, diger.toplamlar
        self.aktif, self.kaynaklar, self.islem_kaydi = diger.aktif, diger.kaynaklar, diger.islem_kaydi
        self.donusumler = diger.donusumler
        self.sayfa_dosyasi, self.baglantilar = diger.sayfa_dosyasi, diger.baglantilar

    def anlik(self) -> dict:
        """Değişiklik tespiti için hafif anlık görüntü (tablolar referansla tutulur; araçlar kopya üzerinde çalışır)."""
        return {k: (v, copy.deepcopy(self.toplamlar.get(k)), copy.deepcopy(self.bicimler.get(k)))
                for k, v in self.sayfalar.items()}

    def degisenler(self, anlik: dict) -> list[str]:
        """Anlık görüntüden bu yana içeriği, toplamı veya biçimi değişen ya da yeni oluşan sayfalar."""
        sonuc = []
        for k, v in self.sayfalar.items():
            if k not in anlik:
                sonuc.append(k)
                continue
            eski, toplam, bicim = anlik[k]
            ayni = v is eski or (v.shape == eski.shape and list(v.columns) == list(eski.columns) and v.equals(eski))
            if not ayni or self.toplamlar.get(k) != toplam or self.bicimler.get(k) != bicim:
                sonuc.append(k)
        return sonuc

    def yeni_tur(self) -> None:
        """Yeni bir sohbet turu başlıyor: ilk değişiklikten önce kopya alınacak."""
        self._tur_kopyasi_alindi = False

    def degisiklik_oncesi(self) -> None:
        if not self._tur_kopyasi_alindi:
            self.gecmis.append(self.kopya())
            del self.gecmis[:-MAKS_GERI_AL]
            self._tur_kopyasi_alindi = True

    def geri_alinacaklar(self) -> list[str]:
        """Son onayla yapılan işlemler (en yenisi sonda). İş listesi bir kez onaylandığı için maddelerinin hepsi tek
        birimdir; listeye bağlı olmayan bir işlem tek başına bir birimdir."""
        sonraki, liste, plan = self.islem_kaydi, [], None
        for onceki in reversed(self.gecmis):
            yeni = sonraki[len(onceki.islem_kaydi):]
            maddeli = bool(yeni) and str(yeni[-1].get("Madde") or "").startswith("Madde ")
            if liste and (not maddeli or onceki.plan is not plan):
                break
            liste.append(str(yeni[-1].get("İşlem") or "Son işlem") if yeni else "Son işlem")
            if not maddeli:
                break
            sonraki, plan = onceki.islem_kaydi, onceki.plan
        return liste[::-1]

    def geri_al(self) -> bool:
        if not self.gecmis:
            return False
        onceki = self.gecmis.pop()
        self.durumu_al(onceki)
        self.belgeler = {**onceki.belgeler, **self.belgeler}
        self.bekleyen = None
        self._tur_kopyasi_alindi = False
        self.plan_esitle()
        return True

    def plan_esitle(self) -> None:
        """İş listesindeki 'tamam' maddeler gerçekten uygulanmış mı? İşlem kaydında karşılığı olmayan (ör. geri
        alınmış) madde yeniden 'bekliyor' olur; böylece '5/6' gibi gösterge tablodaki gerçek durumu yansıtır."""
        plan = self.plan
        if plan is None:
            return
        uygulanan = {str(k.get("Madde", "")) for k in self.islem_kaydi}
        for a in plan.adimlar:
            # Aynı tabloyu tarif eden maddeler birlikte uygulanır; kayıtta grubun ilk maddesi yazar
            if a.durum == "tamam" and not any(f"Madde {n}" in uygulanan for n in {a.no, *getattr(a, "grup", ())}):
                a.durum, a.sonuc = "bekliyor", ""

    # ------------------------------------------------------------------ #
    # Modele verilecek özet
    # ------------------------------------------------------------------ #
    def ozet_metni(self, belge_karakter: int = 5000, belge_metni: bool | set[str] = True) -> str:
        parcalar = []
        if self.sayfalar:
            parcalar.append("ÇALIŞMA KİTABI SAYFALARI:")
            cok_dosya = len(self.dosyalar) > 1
            for ad, df in self.sayfalar.items():
                isaret = " (aktif)" if ad == self.aktif else ""
                if ad in self.korunan:
                    isaret += " [korunuyor: bu mesajda değiştirilemez]"
                parcalar.append(f"- '{ad}'{isaret}"
                                + (f" ({self.sayfa_dosyasini_bul(ad)} dosyasında)"
                                   if cok_dosya and self.sayfa_dosyasini_bul(ad) else "")
                                + f": {len(df)} satır. Sütunlar: {sutun_listesi(df)}")
                if ad in self.toplamlar:
                    parcalar.append(f"  (en altta toplam satırı var: {', '.join(self.toplamlar[ad]['sutunlar'])})")
        else:
            parcalar.append("Çalışma kitabında henüz sayfa yok.")
        bos = [d for d in self.dosyalar if not any(self.sayfa_dosyasini_bul(s) == d for s in self.sayfalar)]
        if bos:
            parcalar.append(f"BOŞ EXCEL DOSYALARI (dosyaya_ozetle ile doldurulabilir): {', '.join(bos)}")
        for b in self.baglantilar:
            parcalar.append(f"BAĞLI DOSYALAR: {b['kaynak']} değişince {b['hedef']} kendiliğinden güncellenir.")
        if self.belgeler:
            parcalar.append("\nYÜKLENEN BELGELER (talimat/yazı olabilir):")
            for b in self.belgeler.values():
                parcalar.append(f"- {b.ozet()}")
                metin = b.metin.strip()
                if metin and (not belge_metni or (isinstance(belge_metni, set) and b.ad not in belge_metni)):
                    parcalar.append("  (Metni bu mesajda gösterilmiyor; gerekirse belge_oku ile oku.)")
                elif metin:
                    kesik = metin[:belge_karakter]
                    devam = "\n  [...devamı için belge_oku aracını kullan]" if len(metin) > belge_karakter else ""
                    parcalar.append(f"  --- {b.ad} metni ---\n{kesik}{devam}\n  --- metin sonu ---")
                else:
                    parcalar.append("  (Metin çıkarılamadı; taranmış/resim PDF olabilir.)")
                if b.tablolar and belge_metni and not (isinstance(belge_metni, set) and b.ad not in belge_metni):
                    from .tools import belge_tablo_listesi
                    parcalar.append(f"  Belgedeki tablolar (içerik için belge_oku tablo_no):\n"
                                    f"{belge_tablo_listesi(b, en_fazla=12, sutun_karakter=90)}")
        return "\n".join(parcalar)


def sutun_listesi(df: pd.DataFrame) -> str:
    return ", ".join(f"{s} [{_tip_adi(df[s])}]" for s in df.columns)


def _tip_adi(seri: pd.Series) -> str:
    if pd.api.types.is_bool_dtype(seri):
        return "evet/hayır"
    if pd.api.types.is_numeric_dtype(seri):
        return "sayı"
    if pd.api.types.is_datetime64_any_dtype(seri):
        return "tarih"
    return "metin"


def _sadelestir(metin: str) -> str:
    return " ".join(tr_kucuk(str(metin)).split())
