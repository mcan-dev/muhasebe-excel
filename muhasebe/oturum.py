"""Bir muhasebecinin çalışma oturumu: dosyalar, sohbet, onaylar, yazıdan çıkan iş planı, geri alma, Excel çıktısı.

Arayüz (app.py) ve uçtan uca testler bu sınıfı kullanır; böylece ekranda yapılan her şey testle de yapılabilir.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Callable

from . import baglanti, config, excel_io, klasor, okuyucu
from .agent import Tur, onay_mesaji_mi, onay_sorusu, sor
from .calisma import Calisma, tablo_imzasi
from .excel_okuyucu import excel_oku
from .onay import tutar_sutunu
from .planlayici import (Plan, eksik_basliklar, dosyalar_arasi_ozet_mi, iki_dosya_istegi_mi, madde_adi, onerilen_arac,
                         plan_istegi_mi, plan_olustur, yazi_analizi, yaziya_uydurma_istegi_mi)
from .tools import ETIKETLER, AracHatasi, calistir
from .yardimci import ascii_anahtar, tr_kucuk

Ilerleme = Callable[[dict], None] | None

_RED = ("vazgeç", "vazgec", "iptal", "hayır", "hayir", "yapma", "dur", "istemiyorum")
_OZET_ISTEGI = ("özetle", "ozetle", "ne isteniyor", "neler isteniyor", "ne istendi", "neler istendi",
                "ne istiyor", "maddeleri çıkar", "madde madde", "ne yapmamız", "ne yapmamiz", "yazıda ne",
                "yazıyı oku", "yazıyı incele", "isteklerini")
# "Ne yaptın?" türü sorular: yapılanlar raporlanır, iş yeniden başlatılmaz ("neleri yaptın özetle" dahil)
_YAPILAN_ISTEGI = re.compile(
    r"\bne(ler|leri)? (yapt[ıi]n|yapt[ıi]n[ıi]z|yap[ıi]ld[ıi]|yapm[ıi][şs]t[ıi]n|uygulad[ıi]n|uyguland[ıi]|"
    r"de[ğg]i[şs]ti|de[ğg]i[şs]tirdin)"
    r"|\b(yapt[ıi]n|yapt[ıi]n[ıi]z|yap[ıi]ld[ıi]|uygulad[ıi]n|uyguland[ıi]|tamamlad[ıi]n|tamamland[ıi]|bitirdin|"
    r"bitti|sildin|ta[şs][ıi]d[ıi]n|da[ğg][ıi]tt[ıi]n|hesaplad[ıi]n|haz[ıi]rlad[ıi]n|ekledin) ?m[ıi]\b"
    r"|yapt[ıi][ğg][ıi]n|yapt[ıi]klar[ıi]n|yap[ıi]lanlar|uygulananlar|nereye kadar|hangi madde|durum ne")
_GERI_AL = re.compile(r"^(son (işlem|adım)\w* |bunu |onu |şunu )?geri al(\s*(lütfen|ır m[ıi]s[ıi]n|abilir misin))?[.!?]*$")
_HEPSINI_GERI_AL = re.compile(
    r"^((yapt[ıi][ğg][ıi]n |yap[ıi]lan )?(hepsini|t[üu]m[üu]n[üu]|tamam[ıi]n[ıi]|her [şs]eyi"
    r"|(b[üu]t[üu]n|t[üu]m) (i[şs]lem|ad[ıi]m|de[ğg]i[şs]iklik|madde)\w*)) geri al"
    r"(\s*(l[üu]tfen|[ıi]r m[ıi]s[ıi]n|abilir misin))?[.!?]*$")
_YAZI_ATFI = re.compile(r"\b(yazı|yazi|belge|talimat|bakanlık|bakanlik|üst yazı|madde)")
_DOSYA_SORUSU = re.compile(r"(hangi dosyalar|dosyaları (listele|göster)|dosyalar neler|klasörde (ne|neler|hangi)|"
                           r"klasördeki dosyalar)")


class Oturum:
    _BAGLANTI_KALDIR = re.compile(r"(bağlantı|senkron|eşitleme)\w*.{0,20}\b(kaldır|durdur|kapat|kes|iptal)|"
                                  r"(kaldır|durdur|kes)\w* .{0,20}(bağlantı|senkron)")

    def __init__(self, model: str | None = None, host: str | None = None):
        self.model = model or config.MODEL
        self.host = host or config.OLLAMA_HOST
        self.c = Calisma()
        self.turlar: list[Tur] = []
        self.klasor: Path | None = None
        self._klasor_durumunu_sifirla()

    def _klasor_durumunu_sifirla(self) -> None:
        self.acik: dict[str, dict] = {}       # açılan dosya adı -> {"durum": (mtime, boyut), "ofset": int}
        self.sahip: dict[str, str] = {}       # sayfa adı -> yazılacağı dosya adı
        self.yazilan: dict[str, str] = {}     # dosya adı -> diskteki halinin içerik imzası
        self.ana_dosya: str | None = None     # yeni sayfaların varsayılan dosyası (en son açılan Excel)
        self.yazilamayan: set[str] = set()    # Excel'de açık olduğu için kaydedilemeyen dosyalar
        self._notlar: list[str] = []
        self._soru_metni: str | None = None   # "hangi dosya?" sorusuyla bekletilen asıl istek

    def __setstate__(self, durum: dict) -> None:  # eski kayıtlar (klasör özelliğinden önceki) da açılsın
        self.__dict__.update(durum)
        if "klasor" not in durum:
            self.klasor = None
            self._klasor_durumunu_sifirla()

    # ------------------------------------------------------------------ #
    @property
    def bekleyen(self) -> str | None:
        """Kullanıcının onayını bekleyen şeyin kısa tanımı (yoksa None)."""
        if self.c.bekleyen:
            return self.c.bekleyen["ozet"]
        if self.c.plan is not None and not self.c.plan.onaylandi:
            return "İş planı onayı"
        return None

    @property
    def plan(self) -> Plan | None:
        return self.c.plan

    def dosya_ekle(self, ad: str, veri: bytes) -> str:
        return okuyucu.dosya_ekle(self.c, ad, veri)

    def excel(self) -> bytes:
        return excel_io.yaz(self.c)

    def geri_al(self, adet: int = 1) -> bool:
        """Son `adet` işlemi geri alır; klasörde çalışılıyorsa dosya da o haline döner (dosya açık değilse)."""
        oldu = False
        for _ in range(adet):
            oldu = self.c.geri_al() or oldu
        if oldu:
            for a in self.acik.values():  # geri alınan işlemler kayıttan düştü; sonrakiler de sayılsın
                a["ofset"] = min(a["ofset"], len(self.c.islem_kaydi))
            self._notlar += self._diske_yaz()
        return oldu

    def geri_al_turu(self, kullanici: str = "Geri al", hepsi: bool = False) -> Tur:
        """'Geri al' düğmesi ya da sohbette 'geri al': geri alır; neyin geri alındığını, dosyaya yazılıp yazılmadığını
        ve (iş listesinde yalnızca son adım geri alındıysa) dosyada hâlâ duran işlemleri söyler."""
        islemler = self.c.geri_alinacaklar()
        geri = islemler if hepsi else islemler[-1:]
        kalan = len(islemler) - len(geri)
        oldu = self.geri_al(max(len(geri), 1))
        if not oldu:
            yanit = "Geri alınacak bir işlem yok."
        elif len(geri) > 1:
            yanit = f"Son onayınızla yapılan **{len(geri)} işlemin hepsi** geri alındı."
        else:
            yanit = f"Yalnızca son işlem geri alındı: **{geri[0]}**." if kalan else f"Geri alındı: **{geri[0]}**."
        if oldu and self.klasor:
            if self.yazilamayan:  # dosya Excel'de açık: bellekte geri alındı ama dosya henüz eski haline dönmedi
                adlar = ", ".join(f"**{a}**" for a in sorted(self.yazilamayan))
                yanit += (f" Ancak {adlar} Excel'de açık olduğu için **dosya henüz değişmedi**. Dosyayı Excel'de "
                          "kaydetmeden kapatın, sonra **Şimdi kaydet** düğmesine basın.")
            else:
                yanit += " Dosya da önceki haline getirildi."
        if oldu and kalan:
            yanit += (f"\n\nAynı iş listesinden **{kalan} işlem hâlâ dosyada duruyor**. Onları da geri almak için "
                      "\"hepsini geri al\" yazın ya da **Geri al** düğmesinden seçin.")
        return self._kaydet(Tur(kullanici=kullanici, yanit=yanit))

    def sifirla(self) -> None:
        """Yeni iş: sohbet ve bellekteki durum temizlenir; seçili klasör ve diskteki dosyalar olduğu gibi kalır."""
        self.c = Calisma()
        self.turlar = []
        self._klasor_durumunu_sifirla()
        if self.klasor:  # dosyalar arasındaki bağlantılar yeni işte de sürer
            self.c.baglantilar = baglanti.yukle(self.klasor)

    # ------------------------------------------------------------------ #
    # Çalışma klasörü
    # ------------------------------------------------------------------ #
    def klasor_sec(self, yol: str | Path) -> Path:
        yol = Path(str(yol).strip().strip('"')).expanduser()
        if not yol.is_dir():
            raise AracHatasi(f"'{yol}' adında bir klasör bulunamadı.")
        yol = yol.resolve()
        if self.klasor != yol:
            self.klasor = yol
            self.sifirla()
        return yol

    def klasor_dosyalari(self) -> list[Path]:
        return klasor.dosyalari_listele(self.klasor) if self.klasor else []

    def _dosya_ac(self, yol: Path, veri: bytes | None = None) -> str:
        c = self.c
        once = set(c.sayfalar)
        ofset = len(c.islem_kaydi)
        veri = yol.read_bytes() if veri is None else veri
        mesaj = okuyucu.dosya_ekle(c, yol.name, veri, bos_olabilir=True)
        self.acik[yol.name] = {"durum": klasor.disk_durumu(yol), "ofset": ofset,
                               "onceki_kayit": excel_io.islem_kaydi_oku(veri) if klasor.tablo_mu(yol) else []}
        if klasor.tablo_mu(yol):
            hedef = self._hedef_dosya(yol.name)
            for ad in c.sayfalar:
                if ad not in once:
                    self.sahip[ad] = hedef
                    c.sayfa_dosyasi[ad] = yol.name
                    for g in c.gecmis:  # önceki hallere de ekle: geri alınca bu dosyanın sayfaları kaybolmasın
                        g.sayfalar[ad] = c.sayfalar[ad]
                        g.sayfa_dosyasi[ad] = yol.name
                        if ad in c.kaynaklar:
                            g.kaynaklar[ad] = c.kaynaklar[ad]
                        g.donusumler += [d for d in c.donusumler if d.get("sayfa") == ad]
            if set(c.sayfalar) - once:  # boş Excel ana dosya sayılmaz
                self.ana_dosya = hedef
            self.yazilan[hedef] = self.acik[yol.name]["ilk_imza"] = self._imza(hedef)
        return mesaj

    def _hedef_dosya(self, ad: str) -> str:
        """Bir tablonun değişikliklerinin yazılacağı dosya: .xlsx/.xlsm kendisi; .xls/.csv için yanına .xlsx."""
        yol = Path(ad)
        if yol.suffix.lower() in klasor.YAZILABILIR:
            return ad
        hedef = f"{yol.stem}.xlsx"
        if self.klasor and (self.klasor / hedef).exists() and hedef not in self.yazilan:
            hedef = f"{yol.stem}_duzenlenmis.xlsx"
        return hedef

    def _dosyayi_kapat(self, ad: str) -> None:
        c = self.c
        hedef = self._hedef_dosya(ad) if klasor.tablo_mu(ad) else None
        for sayfa in [s for s in c.sayfalar if hedef and self._sahibi(s) == hedef]:
            c.sayfalar.pop(sayfa, None)
            c.kaynaklar.pop(sayfa, None)
            c.bicimler.pop(sayfa, None)
            c.toplamlar.pop(sayfa, None)
            self.sahip.pop(sayfa, None)
            c.sayfa_dosyasi.pop(sayfa, None)
            c.donusumler = [d for d in c.donusumler if d.get("sayfa") != sayfa]
            for g in c.gecmis:
                for sozluk in (g.sayfalar, g.kaynaklar, g.bicimler, g.toplamlar, g.sayfa_dosyasi):
                    sozluk.pop(sayfa, None)
                g.donusumler = [d for d in g.donusumler if d.get("sayfa") != sayfa]
        c.belgeler.pop(ad, None)
        c.dosyalar.pop(ad, None)
        self.acik.pop(ad, None)
        if hedef:
            self.yazilan.pop(hedef, None)
            self.yazilamayan.discard(hedef)
        if c.aktif not in c.sayfalar:
            c.aktif = next(iter(c.sayfalar), None)

    def _disaridaki_degisiklikleri_oku(self) -> None:
        """Excel'de ya da başka bir programda değiştirilen dosyaları yeniden okur, silinenleri çalışmadan çıkarır."""
        for ad in list(self.acik):
            yol = self.klasor / ad
            durum = klasor.disk_durumu(yol)
            if durum is None:
                self._dosyayi_kapat(ad)
                self._notlar.append(f"🗑️ {ad} klasörde artık yok; çalışmadan çıkarıldı.")
            elif durum != self.acik[ad]["durum"]:
                hedef = self._hedef_dosya(ad) if klasor.tablo_mu(ad) else None
                if hedef in self.yazilamayan:
                    # Asistanın dosyaya yazamadığı değişiklikler (ör. Excel açıkken yapılan geri alma) var: onları
                    # kaybetme; Excel kapatılınca 'Şimdi kaydet' asistandaki hali yazar.
                    self.acik[ad]["durum"] = durum
                    self._notlar.append(
                        f"⚠️ {ad} Excel'de kaydedildi, ama asistanın dosyaya henüz yazamadığı değişiklikler var; "
                        "asistandaki hal korunuyor. Dosyayı Excel'de kapatıp **Şimdi kaydet**'e basın; Excel'de "
                        "kaydettiğiniz hal yerine asistandaki hal yazılır.")
                    continue
                try:
                    veri = yol.read_bytes()
                    if yol.suffix.lower() in klasor.YAZILABILIR and not zipfile.is_zipfile(io.BytesIO(veri)):
                        raise PermissionError  # Excel dosyayı tam şu an yazıyor: yarım hali okuma
                except PermissionError:  # Excel'de açık: eldeki hali bırakma, kapatılınca yeniden denenir
                    if not self.acik[ad].get("okunamadi"):
                        self._notlar.append(f"⚠️ {ad} dışarıda değiştirilmiş ama Excel'de açık olduğu için "
                                            "okunamadı; önceki haliyle devam ediliyor. Excel'de kapatınca son hali "
                                            "okunur.")
                    self.acik[ad]["okunamadi"] = True
                    continue
                self._dosyayi_kapat(ad)
                self.c.gecmis.clear()  # dosya dışarıda değişti: eski hallere geri almak artık güvenli değil
                self._ac(yol, f"🔄 {ad} dışarıda değiştirilmiş; son hali yeniden okundu", veri)

    def _klasoru_esitle(self, metin: str) -> str | None:
        """Mesajdan önce: dışarıda değişen dosyaları yeniden okur, mesajda anılan dosyaları açar.
        Hangi dosyayla çalışılacağı belli değilse kullanıcıya sorulacak metni döner."""
        if not self.klasor:
            return None
        if not self.klasor.is_dir():
            return f"Çalışma klasörü bulunamadı: {self.klasor}. Sol menüden klasörü yeniden seçin."
        dosyalar = self.klasor_dosyalari()
        # 1) Excel'de ya da başka bir programda değiştirilen / silinen dosyalar
        self._disaridaki_degisiklikleri_oku()
        # 2) Mesajda adı geçen dosyalar
        for yol in klasor.anilan_dosyalar(metin, dosyalar):
            if yol.name not in self.acik:
                self._ac(yol, f"📂 {yol.name} açıldı")
            elif klasor.tablo_mu(yol):
                self.ana_dosya = self._hedef_dosya(yol.name)  # açık dosyalardan hangisiyle çalışılacağını söyledi
        # 3) Hiç tablo açılmadıysa: klasörde tek tablo varsa onu aç, birden fazlaysa sor
        tablolar = [d for d in dosyalar if klasor.tablo_mu(d)]
        belgeler = [d for d in dosyalar if not klasor.tablo_mu(d)]
        acik_tablo = any(klasor.tablo_mu(a) for a in self.acik)
        acik_belge = any(not klasor.tablo_mu(a) for a in self.acik)
        yazi_atfi = bool(_YAZI_ATFI.search(tr_kucuk(metin)))
        if len(tablolar) == 2 and iki_dosya_istegi_mi(metin):  # "diğer excele yaz": klasördeki iki Excel de gerekli
            for d in tablolar:
                if d.name not in self.acik:
                    self._ac(d, f"📂 {d.name} açıldı")
            acik_tablo = any(klasor.tablo_mu(a) for a in self.acik)
        if not acik_tablo:
            if len(tablolar) == 1:
                self._ac(tablolar[0], f"📂 {tablolar[0].name} açıldı")
            elif len(tablolar) > 1 and not any(k in tr_kucuk(metin) for k in _OZET_ISTEGI):
                return ("Klasörde birden fazla Excel dosyası var; hangisi üzerinde çalışalım?\n\n" +
                        "\n".join(f"- {d.name}" for d in tablolar) +
                        f"\n\nDosyanın adını yazmanız yeterli (ör. *\"{tablolar[0].stem} dosyasında …\"*).")
        if not acik_belge:
            if len(belgeler) == 1 and (yazi_atfi or not self.turlar):
                self._ac(belgeler[0], f"📂 {belgeler[0].name} açıldı")
            elif len(belgeler) > 1 and yazi_atfi:
                return ("Klasörde birden fazla yazı / belge var; hangisine göre çalışalım?\n\n" +
                        "\n".join(f"- {d.name}" for d in belgeler) + "\n\nDosyanın adını yazmanız yeterli.")
        if not dosyalar:
            return (f"**{self.klasor.name}** klasöründe Excel veya yazı dosyası yok. Dosyaları bu klasöre koyun "
                    "ya da sol menüden başka bir klasör seçin.")
        return None

    def _ac(self, yol: Path, not_: str, veri: bytes | None = None) -> None:
        try:
            self._dosya_ac(yol, veri)
            self._notlar.append(not_)
        except AracHatasi as e:
            self._notlar.append(f"⚠️ {yol.name} açılamadı: {e}")
        except PermissionError:
            self._notlar.append(f"⚠️ {yol.name} başka bir programda kilitli olduğu için okunamadı.")
        except Exception:  # noqa: BLE001 - bozuk dosya vb.
            self._notlar.append(f"⚠️ {yol.name} açılamadı; dosyanın bozuk olmadığından emin olun.")

    def dosya_listesi_metni(self) -> str:
        dosyalar = self.klasor_dosyalari()
        if not dosyalar:
            return f"**{self.klasor.name}** klasöründe Excel veya yazı dosyası yok."
        satirlar = [f"- {'📊' if klasor.tablo_mu(d) else '📄'} {d.name}" + (" *(açık)*" if d.name in self.acik else "")
                    for d in dosyalar]
        return f"**{self.klasor.name}** klasöründeki dosyalar:\n\n" + "\n".join(satirlar)

    def _sahibi(self, sayfa: str) -> str | None:
        k = self.c.kaynaklar.get(sayfa)
        if k is not None and k.dosya in self.acik:
            return self._hedef_dosya(k.dosya)
        dosya = self.c.sayfa_dosyasi.get(sayfa)  # başka bir dosyaya yazılmak üzere hazırlanan sayfa
        if dosya in self.acik:
            return self._hedef_dosya(dosya)
        return self.sahip.get(sayfa)

    def acilacak_dosya(self) -> str | None:
        """'Excel'de aç' düğmesinin açacağı dosya: son değişen sayfanın dosyası."""
        return (self._sahibi(self.c.aktif) if self.c.aktif else None) or self.ana_dosya

    def _sayfalari(self, hedef: str) -> list[str]:
        return [s for s in self.c.sayfalar if self._sahibi(s) == hedef]

    def _kayitlari(self, hedef: str) -> tuple[list[dict], list[dict]]:
        """Bu dosyanın İşlem Kaydı'na girecek satırlar (dosya açıldıktan sonra yapılan, bu dosyanın sayfalarına ait)."""
        kaynak = next((a for a in self.acik if klasor.tablo_mu(a) and self._hedef_dosya(a) == hedef), None)
        ofset = self.acik[kaynak]["ofset"] if kaynak else 0
        sayfalar = set(self._sayfalari(hedef))
        hedefler = {self._hedef_dosya(a) for a in self.acik if klasor.tablo_mu(a)}
        kayitlar = []
        for k in self.c.islem_kaydi[ofset:]:
            yer = str(k.get("Sayfa", ""))
            uyan = ({h for h in hedefler if set(self._sayfalari(h)) & set(yer.split(", "))}
                    or {h for h in hedefler if any(s and s in yer for s in self._sayfalari(h))})
            if hedef in uyan or (not uyan and hedef == self.ana_dosya):
                kayitlar.append(k)
        donusumler = [d for d in self.c.donusumler if d.get("sayfa") in sayfalar]
        return kayitlar, donusumler

    def _sayfa_imzalari(self, hedef: str) -> dict[str, str]:
        c = self.c
        return {s: f"{s}|{tablo_imzasi(c.sayfalar[s])}|{c.toplamlar.get(s)!r}|{c.bicimler.get(s)!r}"
                for s in self._sayfalari(hedef)}

    def _imza(self, hedef: str) -> str:
        parcalar = list(self._sayfa_imzalari(hedef).values())
        kayitlar, _ = self._kayitlari(hedef)
        return "\n".join(parcalar) + f"\n#{len(kayitlar)}"

    def _diske_yaz(self) -> list[str]:
        """Değişen dosyaları klasöre yazar (yedek dosyası oluşturmadan). Kullanıcıya gösterilecek notları döner."""
        if not self.klasor:
            return []
        c = self.c
        self._baglantilari_guncelle()
        esitleme, self._notlar = [n for n in self._notlar if n.startswith("🔗")], \
            [n for n in self._notlar if not n.startswith("🔗")]
        hedefler = {self._hedef_dosya(a) for a in self.acik if klasor.tablo_mu(a)}
        if not hedefler:
            return []
        sahipsiz = [s for s in c.sayfalar if self._sahibi(s) is None]
        if sahipsiz:  # yeni sayfalar: kaynağı bu turda değişen dosyaya, belli değilse en son açılan Excel'e
            degisen = [h for h in hedefler if self._imza(h) != self.yazilan.get(h)]
            varsayilan = degisen[0] if len(degisen) == 1 else (self.ana_dosya or sorted(hedefler)[0])
            for s in sahipsiz:
                self.sahip[s] = varsayilan
        notlar = esitleme
        for hedef in sorted(hedefler):
            imza = self._imza(hedef)
            if imza == self.yazilan.get(hedef):
                continue
            yol = self.klasor / hedef
            kaynak = next((a for a in self.acik if klasor.tablo_mu(a) and self._hedef_dosya(a) == hedef), None)
            temel = kaynak if kaynak and kaynak in c.dosyalar and Path(kaynak).suffix.lower() in klasor.YAZILABILIR \
                else None
            kayitlar, donusumler = self._kayitlari(hedef)
            eski = self.yazilan.get(hedef) or ""
            degisen = [s for s, i in self._sayfa_imzalari(hedef).items() if i not in eski] if eski else []
            acilis = c.aktif if c.aktif in degisen else (degisen[-1] if degisen else None)
            if temel and imza == self.acik[temel].get("ilk_imza"):
                veri = c.dosyalar[temel]  # her şey geri alındı: dosya açıldığı andaki haline birebir döner
            else:
                veri = excel_io.kitap_yaz(c, temel, self._sayfalari(hedef), kayitlar, donusumler, acilis)
            try:
                klasor.guvenli_yaz(yol, veri)
            except (klasor.DosyaKilitli, PermissionError):
                if hedef not in self.yazilamayan:
                    notlar.append(f"⚠️ **{hedef}** Excel'de açık olduğu için kaydedilemedi. Dosyayı Excel'de "
                                  "kapatın; bir sonraki adımda ya da **Şimdi kaydet** ile kaydedilir.")
                self.yazilamayan.add(hedef)
                continue
            self.yazilan[hedef] = imza
            self.yazilamayan.discard(hedef)
            if hedef in self.acik:
                self.acik[hedef]["durum"] = klasor.disk_durumu(yol)
            notlar.append(f"💾 {hedef} kaydedildi" + (f" (değişen sayfa: {', '.join(degisen)})" if degisen else ""))
        for b in c.baglantilar:
            if b["kaynak"] in self.acik:
                b["durum"] = list(self.acik[b["kaynak"]]["durum"] or ())
        baglanti.sakla(self.klasor, c.baglantilar)
        return notlar

    # ------------------------------------------------------------------ #
    # Bağlı dosyalar
    # ------------------------------------------------------------------ #
    def _baglantilari_guncelle(self) -> None:
        """Kaynağı değişen bağlantıların özetini yeniden hesaplar (bellekte; dosyaya _diske_yaz yazar)."""
        c = self.c
        for _ in range(len(c.baglantilar)):  # özetin özeti varsa zincir boyunca ilerler
            degisti = False
            for b in c.baglantilar:
                degisti = self._baglantiyi_guncelle(b) or degisti
            if not degisti:
                return

    def _baglantiyi_guncelle(self, b: dict) -> bool:
        c = self.c
        if b["kaynak"] not in self.acik:
            return False
        kaynak = c.dosya_sayfasi(b["kaynak"], b["kaynak_sayfa"])
        imza = tablo_imzasi(c.sayfalar[kaynak]) if kaynak else "yok"
        if imza == b.get("imza"):
            return False
        aktif, ana = c.aktif, self.ana_dosya
        yol = self.klasor / b["hedef"]
        if b["hedef"] not in self.acik and yol.exists():
            self._ac(yol, f"📂 {yol.name} açıldı")
            c.aktif, self.ana_dosya = aktif, ana
        hedef = c.dosya_sayfasi(b["hedef"], b["hedef_sayfa"]) if b["hedef"] in self.acik else None
        eski, b["imza"] = b.get("imza"), imza  # sorun varsa her seferinde yeniden uyarılmasın
        try:
            if kaynak is None:
                raise AracHatasi(f"{b['kaynak']} dosyasında '{b['kaynak_sayfa']}' sayfası bulunamadı")
            if hedef is None:
                raise AracHatasi(f"{b['hedef']} dosyası ya da içindeki '{b['hedef_sayfa']}' sayfası bulunamadı")
            tablo, bilgi = baglanti.kisi_tablosu(c.sayfalar[kaynak], b)
            if tablo.empty:
                raise AracHatasi(f"{b['kaynak']} dosyasında satır kalmamış")
        except AracHatasi as e:
            self._notlar.append(f"🔗 ⚠️ {b['hedef']} güncellenemedi: {e}. Özet önceki haliyle duruyor.")
            return False
        yeni = baglanti.mevcutla_birlestir(tablo, c.sayfalar[hedef], b)
        b["zaman"] = datetime.now().strftime("%d.%m.%Y %H:%M")
        if baglanti.ayni_mi(yeni, c.sayfalar[hedef]):
            return eski is None
        c.sayfalar[hedef] = yeni.reset_index(drop=True)
        self._notlar.append(f"🔗 {b['kaynak']} değiştiği için {b['hedef']} yeniden hesaplandı "
                            f"({bilgi['satir']} satır → {bilgi['kisi']} satır)")
        return True

    def baglantilari_yokla(self) -> list[str]:
        """Uygulama açıkken birkaç saniyede bir çağrılır: kaynak dosya Excel'de kaydedildiyse bağlı özeti günceller,
        Excel'de açık olduğu için yazılamamış özeti kapatılınca yazar. Yapılan bir şey yoksa boş liste döner."""
        c = self.c
        if not self.klasor or not self.klasor.is_dir() or not c.baglantilar or self.bekleyen:
            return []
        notlar = []
        if any(b["hedef"] in self.yazilamayan and not klasor.kilitli_mi(self.klasor / b["hedef"])
               for b in c.baglantilar):
            notlar += self.simdi_kaydet()
        degisen = []
        for b in c.baglantilar:
            durum = klasor.disk_durumu(self.klasor / b["kaynak"])
            bilinen = self.acik[b["kaynak"]]["durum"] if b["kaynak"] in self.acik else tuple(b.get("durum") or ())
            if durum is not None and durum != bilinen:
                degisen.append(b)
        if not degisen:
            return notlar
        onceden_acik, aktif, ana = set(self.acik), c.aktif, self.ana_dosya
        self._disaridaki_degisiklikleri_oku()
        for b in degisen:
            if b["kaynak"] not in self.acik:
                self._ac(self.klasor / b["kaynak"], f"🔄 {b['kaynak']} okundu")
        yazma = self._diske_yaz()
        hepsi, self._notlar = self._notlar + yazma, []
        for ad in set(self.acik) - onceden_acik:  # yalnız eşitleme için açılanlar sohbete karışmasın
            if self._hedef_dosya(ad) not in self.yazilamayan:
                self._dosyayi_kapat(ad)
        c.aktif = aktif if aktif in c.sayfalar else c.aktif
        self.ana_dosya = ana if ana in self.yazilan else self.ana_dosya
        return notlar + [n for n in hepsi if not n.startswith(("📂", "🔄"))]

    def baglantiyi_kaldir(self, hedef: str | None = None) -> int:
        """Bağlantıyı kaldırır; iki dosya da son haliyle kalır, artık birbirini güncellemez."""
        def kalan(liste):
            return [b for b in liste if hedef is not None and b["hedef"] != hedef]
        n = len(self.c.baglantilar) - len(kalan(self.c.baglantilar))
        for c in [self.c, *self.c.gecmis]:
            c.baglantilar = kalan(c.baglantilar)
        if self.klasor:
            baglanti.sakla(self.klasor, self.c.baglantilar)
        return n

    def simdi_kaydet(self) -> list[str]:
        """Kaydedilemeyen dosyaları yeniden yazmayı dener."""
        for h in list(self.yazilamayan):
            self.yazilan.pop(h, None)
        return self._diske_yaz()

    # ------------------------------------------------------------------ #
    # Sohbet
    # ------------------------------------------------------------------ #
    def mesaj(self, metin: str, ilerleme: Ilerleme = None) -> Tur:
        metin = (metin or "").strip()
        self.c.kullanici_metinleri.append(metin)
        kucuk = tr_kucuk(metin)
        istek = metin  # işlenecek istek; dosya sorusuna verilen cevapta asıl istek budur
        if self.klasor and not self.bekleyen:
            if self.c.baglantilar and self._BAGLANTI_KALDIR.search(kucuk):
                self.baglantiyi_kaldir()
                return self._kaydet(Tur(kullanici=metin, yanit="Dosyalar arasındaki bağlantı kaldırıldı. İki dosya da son "
                                        "haliyle duruyor; bundan sonra biri değişince diğeri güncellenmez."))
            if _DOSYA_SORUSU.search(kucuk):
                return self._kaydet(Tur(kullanici=metin, yanit=self.dosya_listesi_metni()))
            onceki, self._soru_metni = getattr(self, "_soru_metni", None), None
            soru = self._klasoru_esitle(metin)
            if soru:
                self._soru_metni = onceki or metin  # cevap gelince asıl istekle devam edilir
                return self._kaydet(Tur(kullanici=metin, yanit=soru, soru=True))
            if onceki and self._yalniz_dosya_secimi(metin):
                istek = onceki
        if not self.bekleyen and _GERI_AL.search(kucuk.strip()):
            return self.geri_al_turu(kullanici=metin)
        if not self.bekleyen and _HEPSINI_GERI_AL.search(kucuk.strip()):
            return self.geri_al_turu(kullanici=metin, hepsi=True)
        return self._yonlendir(istek, metin, ilerleme)

    def _yalniz_dosya_secimi(self, metin: str) -> bool:
        """Mesaj yalnızca dosya adından ibaret mi ('bakanlik_yazisi.docx', 'giderler dosyası')?"""
        anilan = klasor.anilan_dosyalar(metin, self.klasor_dosyalari())
        if not anilan:
            return False
        ad_kelimeleri = {k for d in anilan for k in klasor.sadelestir(d.name).split()}
        dolgu = {"dosya", "dosyasi", "dosyasinda", "dosyasiyla", "olan", "olani", "bu", "su", "o", "ile", "uzerinde",
                 "calis", "calisalim", "sec", "seciyorum", "lutfen", "tamam", "yazi", "yazisi", "excel", "word", "pdf"}
        kalan = [k for k in klasor.sadelestir(metin).split()
                 if k not in dolgu and not any(k.startswith(a) or a.startswith(k) for a in ad_kelimeleri)]
        return len(kalan) <= 2

    def _yonlendir(self, metin: str, kullanici: str, ilerleme: Ilerleme = None) -> Tur:
        kucuk = tr_kucuk(metin)
        if self.bekleyen and onay_mesaji_mi(metin):
            return self.onayla(ilerleme, kullanici=kullanici)
        if self.bekleyen and any(k in kucuk.split() or k == kucuk for k in _RED):
            return self.vazgec(kullanici=kullanici)
        plan = self.c.plan
        if plan is not None and plan.onaylandi and not plan.bitti and onay_mesaji_mi(metin):
            return self._kaydet(self.plani_yurut(ilerleme, kullanici=kullanici))
        if plan is not None and plan.onaylandi and plan.bitti:
            self.c.madde = None  # bundan sonraki işler yazının son maddesine yazılmasın
            son = self.turlar[-1] if self.turlar else None
            soru_var = son is not None and (son.soru or "?" in son.yanit[-200:])
            if onay_mesaji_mi(metin) and ("devam" in kucuk or not soru_var):
                # yapılacak madde kalmadı: modele gidip biten bir tabloyu yeniden yaptırma
                if any(a.durum != "tamam" for a in plan.adimlar):
                    return self._kaydet(Tur(kullanici=kullanici, yanit=self.durum_raporu()))
                return self._kaydet(Tur(kullanici=kullanici, yanit=(
                    f"Yapılacak iş kalmadı: yazıdaki **{len(plan.adimlar)} maddenin hepsi** uygulandı, dosyada yeni bir "
                    f"değişiklik yapmadım.\n\n{self._sonuc_yeri()}\n\nBaşka bir isteğiniz varsa yazabilirsiniz.")))
        belge, analiz = self._yazi(metin)
        ozet_istegi = any(k in kucuk for k in _OZET_ISTEGI) and not dosyalar_arasi_ozet_mi(metin)
        yapilan_istegi = bool(_YAPILAN_ISTEGI.search(kucuk))
        plan_istegi = plan_istegi_mi(metin) or yaziya_uydurma_istegi_mi(metin)
        mevcut = plan if plan is not None and plan.onaylandi and (analiz is None or plan.belge == belge) else None
        if mevcut is not None and (ozet_istegi or yapilan_istegi or plan_istegi):
            # Aynı yazı için plan zaten onaylanıp uygulandı: sıfırdan kurma, durumu raporla
            if plan_istegi and any(a.durum != "tamam" for a in mevcut.adimlar):
                for a in mevcut.adimlar:  # atlanan / yapılamayan maddeler yeniden denenir
                    if a.durum in ("atlandi", "hata"):
                        a.durum = "bekliyor"
                return self._kaydet(self.plani_yurut(ilerleme, kullanici=kullanici))
            return self._kaydet(Tur(kullanici=kullanici, yanit=self.durum_raporu(tekrar_istegi=plan_istegi)))
        if yapilan_istegi and not plan_istegi:  # "neleri yaptın, özetle" de bir durum sorusudur, yeni iş değil
            return self._kaydet(Tur(kullanici=kullanici, yanit=self.durum_raporu()))
        if analiz and (plan_istegi or ozet_istegi):
            return self._kaydet(self._plan_hazirla(kullanici, belge, analiz, uygula=plan_istegi))
        tur = sor(self.c, metin, self.turlar, model=self.model, host=self.host, ilerleme=ilerleme)
        tur.kullanici = kullanici
        return self._kaydet(tur)

    def onayla(self, ilerleme: Ilerleme = None, kullanici: str = "Onaylıyorum") -> Tur:
        c = self.c
        if c.bekleyen:
            b = c.bekleyen
            c.yeni_tur()
            c.madde = b.get("madde")
            try:
                sonuc = calistir(c, b["arac"], b["parametreler"], onayli=True)
            except AracHatasi as e:
                c.bekleyen = None
                return self._kaydet(Tur(kullanici=kullanici, yanit=f"İşlem uygulanamadı: {e}"))
            c.bekleyen = None
            tur = Tur(kullanici=kullanici, yanit=f"✅ {_sade_sonuc(sonuc)}",
                      olaylar=[{"arac": b["arac"], "parametreler": b["parametreler"], "sonuc": sonuc,
                                "basarili": True}])
            self._kaydet(tur)
            plan = c.plan
            if plan is not None and plan.onaylandi and plan.siradaki and plan.siradaki.durum == "yapiliyor":
                adim = plan.siradaki
                adim.durum = "tamam"
                adim.sonuc = sonuc.splitlines()[0][:300]
                if not plan.durdur:
                    devam = self.plani_yurut(ilerleme)
                    return self._kaydet(devam)
            return tur
        if c.plan is not None and not c.plan.onaylandi:
            c.plan.onaylandi = True
            return self._kaydet(self.plani_yurut(ilerleme, kullanici=kullanici))
        return self._kaydet(Tur(kullanici=kullanici, yanit="Onay bekleyen bir işlem yok."))

    def vazgec(self, kullanici: str = "Vazgeç") -> Tur:
        c = self.c
        if c.bekleyen:
            c.bekleyen = None
            yanit = "Vazgeçildi; hiçbir şey değiştirilmedi."
            plan = c.plan
            if plan is not None and plan.onaylandi and plan.siradaki:
                plan.siradaki.durum = "atlandi"
                if not plan.bitti:
                    yanit += " Bu madde atlandı. Kalan maddelerle devam etmemi ister misiniz?"
            return self._kaydet(Tur(kullanici=kullanici, yanit=yanit))
        if c.plan is not None and not c.plan.onaylandi:
            c.plan = None
            return self._kaydet(Tur(kullanici=kullanici, yanit="Plan iptal edildi; hiçbir şey değiştirilmedi."))
        return self._kaydet(Tur(kullanici=kullanici, yanit="Onay bekleyen bir işlem yok."))

    def durdur(self) -> None:
        if self.c.plan is not None:
            self.c.plan.durdur = True

    def durduruldu(self) -> Tur:
        """'Durdur' düğmesi: çalışan adım yarıda kesildi. Tabloya işlenmiş adım 'tamam' kalır, işlenmemiş olan
        yeniden 'bekliyor' olur; böylece 'devam' denince kaldığı yerden sürer."""
        c = self.c
        plan = c.plan if c.plan is not None and c.plan.onaylandi else None
        if plan is None:
            return self._kaydet(Tur(kullanici="Durdur", yanit="Durduruldu."))
        c.bekleyen = None
        plan.durdur = False
        uygulanan = {str(k.get("Madde", "")) for k in c.islem_kaydi}
        for a in plan.adimlar:
            if a.durum == "yapiliyor":
                a.durum = "tamam" if f"Madde {a.no}" in uygulanan else "bekliyor"
        if all(a.durum == "tamam" for a in plan.adimlar):  # tıklandığında son adım zaten bitmişti
            tur = self._kontrol_ozeti()
            tur.kullanici = "Durdur"
            return self._kaydet(tur)
        return self._kaydet(Tur(kullanici="Durdur", yanit="Durduruldu. Kaldığı yerden sürdürmek için \"devam\" yazın."
                                                          "\n\n" + plan.metin()))

    # ------------------------------------------------------------------ #
    # Plan
    # ------------------------------------------------------------------ #
    def _yazi(self, metin: str = ""):
        """Numaralı istek içeren yazı: mesajda adı geçen, yoksa en çok madde içeren."""
        en_iyi = (None, None)
        anilan = {y.name for y in klasor.anilan_dosyalar(metin, [Path(a) for a in self.c.belgeler])}
        for ad, b in self.c.belgeler.items():
            if anilan and ad not in anilan:
                continue
            analiz = yazi_analizi(b.metin)
            if analiz.maddeler and (en_iyi[1] is None or len(analiz.maddeler) > len(en_iyi[1].maddeler)):
                en_iyi = (ad, analiz)
        return en_iyi

    def _ana_sayfa(self) -> str | None:
        adaylar = [a for a in self.c.sayfalar if a in self.c.kaynaklar and tutar_sutunu(self.c.sayfalar[a])]
        adaylar = adaylar or list(self.c.sayfalar)
        adaylar = [a for a in adaylar if self.ana_dosya and self._sahibi(a) == self.ana_dosya] or adaylar
        return max(adaylar, key=lambda a: len(self.c.sayfalar[a])) if adaylar else None

    def _sablon(self, belge: str | None) -> list[str]:
        """Yazıdaki tablo şablonunun başlıkları (yoksa boş)."""
        b = self.c.belgeler.get(belge)
        return next(([str(s) for s in t.columns] for t in (b.tablolar if b else []) if len(t.columns) >= 3), [])

    def _sablon_eksikleri(self, belge: str) -> tuple[list[str], str | None]:
        """Şablonda istenip çalışılan Excel'de olmayan başlıklar ve (varsa) klasörde bunları içeren diğer Excel."""
        sablon = self._sablon(belge)
        sayfalar = {a: df for a, df in self.c.sayfalar.items()
                    if not self.ana_dosya or self._sahibi(a) == self.ana_dosya}
        eksik = eksik_basliklar(sablon, sayfalar) if sayfalar else []
        if not eksik or not self.klasor:
            return eksik, None
        for yol in self.klasor_dosyalari():
            if yol.name == self.ana_dosya or yol.suffix.lower() not in klasor.YAZILABILIR:
                continue
            try:
                diger = {a: df for a, df, _ in excel_oku(yol.read_bytes(), yol.name)[0]}
            except Exception:  # noqa: BLE001 - açılamayan dosya öneri olamaz
                continue
            if diger and not eksik_basliklar(sablon, diger):
                return eksik, yol.name
        return eksik, None

    def _plan_hazirla(self, metin: str, belge: str, analiz, uygula: bool) -> Tur:
        if self.klasor:  # yazı başka bir Excel'i de adıyla anıyorsa ('… ozet.xlsx dosyasına yazılacaktır') onu da aç
            maddeler, ana_dosya = " ".join(analiz.maddeler).lower(), self.ana_dosya
            for yol in self.klasor_dosyalari():
                if klasor.tablo_mu(yol) and yol.name.lower() in maddeler and yol.name not in self.acik:
                    self._ac(yol, f"📂 {yol.name} açıldı")
            self.ana_dosya = ana_dosya or self.ana_dosya
        ana = self._ana_sayfa()
        eksik, uygun = self._sablon_eksikleri(belge)
        if eksik and uygun and ana and not klasor.anilan_dosyalar(metin, [Path(self.ana_dosya or "")]):
            self._soru_metni = metin  # dosya adı yazılınca aynı istekle devam edilir
            return Tur(kullanici=metin, soru=True, yanit=(
                f"**{belge}** yazısındaki tablo **{', '.join(eksik)}** bilgisini istiyor, ama açık olan "
                f"**{self.ana_dosya}** dosyasında böyle bir sütun yok. Bu bilgiler **{uygun}** dosyasında var.\n\n"
                f"Hangi dosyayla çalışayım? Dosyanın adını yazmanız yeterli (ör. *\"{uygun}\"*)."))
        sutunlar = list(self.c.sayfalar[ana].columns) if ana else []
        self.c.plan = plan_olustur(analiz, ana, belge, sutunlar)
        bas = f"**{belge}** yazısında {len(analiz.maddeler)} istek var"
        if analiz.konu:
            bas += f" (Konu: {analiz.konu})"
        govde = self.c.plan.metin()
        if eksik and ana:
            govde += (f"\n\n⚠️ Yazıdaki tablo **{', '.join(eksik)}** bilgisini istiyor, ama Excel'de böyle bir sütun "
                      "bulamadım. Bu bilgi olmadan tablo istendiği gibi hazırlanamaz.")
        if uygula:
            son = ("\n\nOnaylarsanız bu maddelerin **hepsini sırayla, ayrıca sormadan** uygularım; yalnızca yazıda "
                   "olmayan bir bilgi (ör. oran) gerekirse sorarım. Başlamamı onaylıyor musunuz?")
        else:
            son = ("\n\nBu maddeleri sırayla uygulamamı ister misiniz? Onaylarsanız hepsini **ayrıca sormadan** "
                   "uygularım.")
        if not ana:
            son = ("\n\nUygulamak için Excel dosyasının adını yazın ya da dosyayı klasöre koyun." if self.klasor
                   else "\n\nUygulamak için önce Excel dosyasını yüklemeniz gerekiyor.")
        return Tur(kullanici=metin, yanit=f"{bas}:\n\n{govde}{son}", onay_bekliyor=bool(ana))

    def durum_raporu(self, tekrar_istegi: bool = False) -> str:
        """'Ne isteniyordu, ne yaptın?' sorusunun cevabı: yazıdaki maddeler durumlarıyla ve yapılan işlemler."""
        c = self.c
        parcalar = []
        plan = c.plan
        onceki = [(ad, b["onceki_kayit"]) for ad, b in self.acik.items() if b.get("onceki_kayit")]
        if onceki:  # dosyada daha önceki çalışmalardan kalan İşlem Kaydı
            for ad, satirlar in onceki:
                son = satirlar[-15:]
                liste = "\n".join(f"- {(str(k.get('Madde')) + ': ') if k.get('Madde') else ''}**{k.get('İşlem', '')}**"
                                  f" ({k.get('Sayfa', '')}) — {str(k.get('Açıklama', ''))[:160]}" for k in son)
                fazla = f"\n- … (toplam {len(satirlar)} işlem; tamamı dosyanın 'İşlem Kaydı' sayfasında)" \
                    if len(satirlar) > len(son) else ""
                parcalar.append(f"**{ad}** dosyasında daha önce yapılanlar (dosyanın 'İşlem Kaydı' sayfasından):"
                                f"\n{liste}{fazla}")
        if plan is not None and not plan.onaylandi:
            parcalar.append(f"**{plan.belge or 'Yazı'}** için {len(plan.adimlar)} maddelik plan hazır ama "
                            "**henüz uygulanmadı**; onaylarsanız başlarım.")
        elif plan is not None:
            tamam = sum(a.durum == "tamam" for a in plan.adimlar)
            parcalar.append(f"**{plan.belge or 'Yazı'}** {len(plan.adimlar)} istek içeriyordu; "
                            f"**{tamam} tanesi uygulandı**:\n\n{plan.metin()}")
            if plan.bitti and tamam == len(plan.adimlar):
                parcalar.append(f"Yazıdaki maddelerin **hepsi uygulandı**. {self._sonuc_yeri()}")
            else:
                kalan = [a for a in plan.adimlar if a.durum != "tamam"]
                neden = {"atlandi": "uygulanamadı / atlandı", "hata": "uygulanamadı", "bekliyor": "henüz uygulanmadı "
                         "(ya da geri alındı)", "yapiliyor": "onay bekliyor"}
                parcalar.append("**Tamamlanmayan maddeler:**\n" + "\n".join(
                    f"- {a.no}. {a.kisa} — {neden.get(a.durum, a.durum)}" for a in kalan) +
                    "\n\nBunları uygulamamı isterseniz **Kalan maddeleri uygula** düğmesine basın ya da öyle yazın.")
        if c.islem_kaydi:
            satirlar = []
            for k in c.islem_kaydi:
                madde = f"{k['Madde']}: " if k.get("Madde") else ""
                aciklama = str(k.get("Açıklama", ""))
                aciklama = aciklama if len(aciklama) <= 220 else aciklama[:220] + "…"
                satirlar.append(f"- {madde}**{k['İşlem']}** ({k['Sayfa']}, {k['Etkilenen Satır']} satır) — {aciklama}")
            parcalar.append(f"**{'Bu çalışmada yapılan' if onceki else 'Yapılan'} işlemler** (Excel'deki "
                            "'İşlem Kaydı' sayfasında da yazılı):\n" +
                            "\n".join(satirlar))
        elif plan is None or not plan.onaylandi:
            parcalar.append("Bu çalışmada henüz dosyada bir değişiklik yapılmadı." if onceki
                            else "Henüz çalışma kitabında bir değişiklik yapılmadı.")
        if tekrar_istegi and plan is not None and plan.bitti:
            parcalar.append("Bu maddeleri **tekrar uygulamadım**; aynı işlemleri ikinci kez yapmak mükerrer dağıtım "
                            "ve hesaplara yol açar. Baştan yapmak isterseniz önce **Geri al** ile geri dönün ya da "
                            "**Yeni iş başlat** ile yeniden başlayın.")
        return "\n\n".join(parcalar)

    def plani_yurut(self, ilerleme: Ilerleme = None, kullanici: str = "") -> Tur:
        """Plandaki bekleyen adımları sırayla uygular. Plan onaylandığı için adımların değişiklikleri (silme, taşıma,
        dağıtım) ayrıca sorulmadan uygulanır; eksik bilgi (ör. yazıda olmayan oran) sorulursa ya da hata olursa durur."""
        c = self.c
        plan = c.plan
        son_tur = None
        while plan is not None and plan.siradaki and not plan.durdur:
            plan = c.plan
            adim = plan.siradaki
            adim.durum = "yapiliyor"
            c.madde = f"Madde {adim.no}"
            if ilerleme:
                ilerleme({"tur": "adim", "no": adim.no, "toplam": len(plan.adimlar), "baslik": adim.kisa})
            tur = self._adim_dene(adim, ilerleme)
            tur.kullanici = kullanici if son_tur is None and kullanici else ""
            if tur.onay_bekliyor:
                tur.yanit = f"**Adım {adim.no}/{len(plan.adimlar)}: {adim.kisa}**\n\n{tur.yanit}"
                return tur
            if tur.soru:
                adim.durum = "bekliyor"
                tur.yanit = f"**Adım {adim.no}/{len(plan.adimlar)}:** {tur.yanit}"
                return tur
            basarili = _basarili_islemler(tur)
            if not basarili and not tur.onay_bekliyor:
                hata = next((o["sonuc"] for o in reversed(tur.olaylar) if not o["basarili"]), "")
                if hata:  # bir kez, hatayı göstererek yeniden dene
                    tur2 = self._adim_dene(adim, ilerleme, onceki_hata=hata)
                    tur2.olaylar = tur.olaylar + tur2.olaylar
                    tur2.kullanici = tur.kullanici  # modele giden iç talimat sohbette görünmesin
                    tur = tur2
                    if tur.onay_bekliyor:
                        tur.yanit = f"**Adım {adim.no}/{len(plan.adimlar)}: {adim.kisa}**\n\n{tur.yanit}"
                        return tur
                    if tur.soru:
                        adim.durum = "bekliyor"
                        tur.yanit = f"**Adım {adim.no}/{len(plan.adimlar)}:** {tur.yanit}"
                        return tur
                    basarili = _basarili_islemler(tur)
            if not basarili:
                adim.durum = "hata"
                hata = next((o["sonuc"] for o in reversed(tur.olaylar) if not o["basarili"]), "")
                tur.yanit = (f"**Adım {adim.no}/{len(plan.adimlar)} yapılamadı:** {adim.istek}\n\n"
                             f"{_sade_hata(hata) or tur.yanit}\n\nNe yapalım? Maddeyi kendi cümlelerinizle tekrar "
                             "yazabilir, 'devam' diyerek bu maddeyi atlayıp sonrakine geçebilir ya da geri "
                             "alabilirsiniz.")
                for a in self._birlikte(adim):
                    a.durum = "atlandi"
                return tur
            birlikte = self._birlikte(adim)
            for a in birlikte:
                a.durum, a.sonuc = "tamam", f"Madde {adim.no} ile birlikte, aynı tabloda uygulandı."
            adim.sonuc = basarili[-1]["sonuc"].splitlines()[0][:300]
            if len(birlikte) > 1:  # modelin serbest metni yerine: hangi maddeler, hangi sayfada
                sayfa = basarili[-1]["parametreler"].get("hedef_sayfa")
                nolar = ", ".join(str(n) for n in sorted(a.no for a in birlikte))
                tur.yanit = (f"✅ Yazıdaki **{nolar}. maddeler** aynı tabloyu tarif ettiği için birlikte uygulandı"
                             + (f": **{sayfa}** sayfası hazırlandı." if sayfa else "."))
            self._kaydet(tur)
            son_tur = tur
        if plan is not None and plan.durdur:
            plan.durdur = False
            return Tur(kullanici=kullanici, yanit="⏸️ Durduruldu. Devam etmek için 'devam' yazabilirsiniz.\n\n" +
                       plan.metin())
        return self._kontrol_ozeti()

    def _birlikte(self, adim) -> list:
        """Bu adımla birlikte uygulanan maddeler: aynı tabloyu tarif eden ve henüz yapılmamış olanlar."""
        grup = getattr(adim, "grup", ())
        return [adim] + [a for a in self.c.plan.adimlar
                         if a is not adim and a.no in grup and a.durum in ("bekliyor", "yapiliyor")]

    def _adim_dene(self, adim, ilerleme: Ilerleme, onceki_hata: str = "") -> Tur:
        """Adımı uygular; yazıda tablo şablonu varsa sonucun şablona uyduğunu denetler, uymuyorsa geri alır."""
        c = self.c
        son_hal = c.gecmis[-1] if c.gecmis else None
        tur = self._plan_onayiyla(self._adim_uygula(adim, ilerleme, onceki_hata))
        sablon = self._sablon(c.plan.belge) if getattr(adim, "grup", ()) else []
        if not sablon or tur.soru or tur.onay_bekliyor or not _basarili_islemler(tur):
            return tur
        istenen = {ascii_anahtar(s) for s in sablon}
        if any(istenen <= {ascii_anahtar(s) for s in df.columns} for df in c.sayfalar.values()):
            return tur
        while c.gecmis and c.gecmis[-1] is not son_hal:
            c.geri_al()
        for o in tur.olaylar:
            o["basarili"] = False
        tur.olaylar.append({"arac": "rapor_olustur", "parametreler": {}, "basarili": False, "sonuc":
                            f"HATA: Hazırlanan tablo yazıdaki şablona uymuyor. Tabloda tam olarak şu sütunlar olmalı: "
                            f"{', '.join(sablon)}. Hatalı tablo dosyaya yazılmadı."})
        return tur

    def _plan_onayiyla(self, tur: Tur) -> Tur:
        """Kullanıcı planı bir kez onayladı: adımın onay bekleyen değişikliği ayrıca sorulmadan uygulanır."""
        c = self.c
        b = c.bekleyen
        if not (tur.onay_bekliyor and b and c.plan is not None and c.plan.onaylandi):
            return tur
        c.bekleyen = None
        c.yeni_tur()
        c.madde = b.get("madde")
        olaylar = [o for o in tur.olaylar if not str(o.get("sonuc", "")).startswith("ONAY BEKLENİYOR")]
        try:
            sonuc = calistir(c, b["arac"], b["parametreler"], onayli=True)
        except AracHatasi as e:
            olaylar.append({"arac": b["arac"], "parametreler": b["parametreler"], "sonuc": f"HATA: {e}",
                            "basarili": False})
            return Tur(kullanici=tur.kullanici, yanit=f"İşlem uygulanamadı: {e}", olaylar=olaylar)
        olaylar.append({"arac": b["arac"], "parametreler": b["parametreler"], "sonuc": sonuc, "basarili": True})
        uyari = next((s_ for s_ in b["ozet"].split("\n\n") if s_.startswith("⚠️")), "")
        return Tur(kullanici=tur.kullanici, yanit=f"✅ {_sade_sonuc(sonuc)}" + (f"\n\n{uyari}" if uyari else ""), olaylar=olaylar)

    def _adim_uygula(self, adim, ilerleme: Ilerleme, onceki_hata: str = "") -> Tur:
        plan = self.c.plan
        onceki = "\n".join(f"- Madde {a.no}: {'tamamlandı' if a.durum == 'tamam' else a.durum}. {a.sonuc[:160]}"
                           for a in plan.adimlar if a.no < adim.no)
        birlikte = sorted(self._birlikte(adim), key=lambda a: a.no)
        istek = " ".join(a.istek for a in birlikte)
        arac = onerilen_arac(istek)
        sablon = self._sablon(plan.belge) if getattr(adim, "grup", ()) else []
        ana = self.c.sayfalar.get(adim.sayfa)
        es = [s for s, df in self.c.sayfalar.items() if ana is not None and s in self.c.kaynaklar
              and list(df.columns) == list(ana.columns) and self._sahibi(s) == self._sahibi(adim.sayfa)]
        mesaj = (f"PLAN ADIMI {adim.no}/{len(plan.adimlar)} (yazıdaki madde "
                 f"{', '.join(str(a.no) for a in birlikte)}): {istek}\n"
                 + (f"Veri sayfaları: {', '.join(es)} (aynı yapıda; kaynak_sayfalar'a hepsini yaz)\n" if len(es) > 1
                    else f"Ana veri sayfası: {adim.sayfa}\n")
                 + (f"Bu maddeler TEK bir tabloyu tarif ediyor. rapor_olustur ile tek seferde hazırla; "
                    f"sutun_sirasi={sablon}\n" if sablon else "")
                 + (f"Bu madde için uygun araç: {arac}. Sütun adlarını GÜNCEL DURUM'daki gibi yaz.\n" if arac else "")
                 + "SADECE bunu yap; diğer maddelere geçme. Oranları maddedeki değerlerden al. "
                 "Bitince ne yaptığını tek cümleyle yaz."
                 + (f"\nÖnceki maddeler:\n{onceki}" if onceki else ""))
        if onceki_hata:
            mesaj += (f"\nÖNCEKİ DENEME HATA VERDİ: {onceki_hata[:500]}\nHata mesajındaki gerçek sütun adlarını ve "
                      "değerleri kullanarak, maddedeki ifadeye uygun parametrelerle TEKRAR dene. Önceki maddelerin "
                      "değerlerini (ör. başka bir gider türü) bu maddeye taşıma.")
        return sor(self.c, mesaj, [], model=self.model, host=self.host, ilerleme=ilerleme)

    def _kontrol_ozeti(self) -> Tur:
        plan = self.c.plan
        satirlar = []
        for a in plan.adimlar:
            isaret = {"tamam": "✅", "atlandi": "⏭️", "hata": "⚠️"}.get(a.durum, "")
            satirlar.append(f"- {isaret} **{a.no}.** {madde_adi(a.istek)}: "
                            f"{re.sub(r':$', '.', a.sonuc or a.durum)}")
        tamam = sum(a.durum == "tamam" for a in plan.adimlar)
        son = f"\n\n📅 Son teslim tarihi: **{plan.son_tarih}**" if plan.son_tarih else ""
        return Tur(kullanici="", yanit=(f"**Kontrol özeti:** {len(plan.adimlar)} maddeden {tamam} tanesi "
                                        f"uygulandı.\n\n" + "\n".join(satirlar) + son +
                                        f"\n\n{self._sonuc_yeri()} Yapılan her işlem 'İşlem Kaydı' sayfasında "
                                        "yazılı."))

    def _sonuc_yeri(self) -> str:
        if self.klasor:
            dosyalar = sorted(self.yazilan) or [self.ana_dosya or "Excel dosyası"]
            kayitli = {p.strip() for k in self.c.islem_kaydi for p in str(k.get("Sayfa", "")).split(",")}
            sayfalar = [s for s in self.c.sayfalar if s in kayitli]
            return (f"Değişiklikler klasördeki **{', '.join(dosyalar)}** dosyasına kaydedildi"
                    + (f"; değişen ve eklenen sayfalar: **{', '.join(sayfalar)}**" if sayfalar else "")
                    + ". Excel'de açıp kontrol edebilirsiniz. Bir önceki hale dönmek için **Geri al**.")
        return "Sonucu sağdaki sayfalardan kontrol edip **Excel olarak indir** ile alabilirsiniz."

    # ------------------------------------------------------------------ #
    def _kaydet(self, tur: Tur) -> Tur:
        if tur not in self.turlar:
            self.turlar.append(tur)
        if self.klasor:
            notlar, self._notlar = self._notlar + self._diske_yaz(), []
            if notlar:
                tur.dosya_notu = " · ".join(n for n in [tur.dosya_notu, *notlar] if n)
        return tur


def _basarili_islemler(tur: Tur) -> list[dict]:
    return [o for o in tur.olaylar if o["basarili"] and o["arac"] in ETIKETLER
            and not o["arac"].startswith(("sayfa_onizle", "deger_dagilimi", "belge_oku", "sorgula", "kitap_bilgisi",
                                          "mukerrer_bul"))]


def _sade_sonuc(sonuc: str) -> str:
    """Araç sonucundan modele verilen ham tablo önizlemesini ('Sütunlar: … İlk satırlar: …') çıkarır."""
    return re.split(r"\n'[^\n]*' sayfası: \d+ satır\. Sütunlar", sonuc)[0].strip() or "Uygulandı."


def _sade_hata(metin: str) -> str:
    metin = metin.replace("HATA: ", "").strip()
    return metin.split("\n")[0][:300]


__all__ = ["Oturum", "onay_sorusu"]
