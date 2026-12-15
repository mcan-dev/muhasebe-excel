"""Bir muhasebecinin çalışma oturumu: dosyalar, sohbet, onaylar, yazıdan çıkan iş planı, geri alma, Excel çıktısı.

Arayüz (app.py) ve uçtan uca testler bu sınıfı kullanır; böylece ekranda yapılan her şey testle de yapılabilir.
"""
from __future__ import annotations

from typing import Callable

from . import config, excel_io, okuyucu
from .agent import Tur, onay_mesaji_mi, onay_sorusu, sor
from .calisma import Calisma
from .onay import tutar_sutunu
from .planlayici import Plan, onerilen_arac, plan_istegi_mi, plan_olustur, yazi_analizi
from .tools import ETIKETLER, AracHatasi, calistir
from .yardimci import tr_kucuk

Ilerleme = Callable[[dict], None] | None

_RED = ("vazgeç", "vazgec", "iptal", "hayır", "hayir", "yapma", "dur", "istemiyorum")
_OZET_ISTEGI = ("özetle", "ozetle", "ne isteniyor", "neler isteniyor", "ne istendi", "neler istendi",
                "ne istiyor", "maddeleri çıkar", "madde madde", "ne yapmamız", "ne yapmamiz", "yazıda ne",
                "yazıyı oku", "yazıyı incele", "isteklerini")
_YAPILAN_ISTEGI = ("ne yaptın", "ne yaptin", "neler yaptın", "neler yaptin", "ne yapıldı", "neler yapıldı",
                   "ne yapmıştın", "yaptıklarını", "yaptıkların", "yapılanları", "yapılanlar", "ne değişti",
                   "neler değişti", "nereye kadar", "hangi madde", "durum ne")


class Oturum:
    def __init__(self, model: str | None = None, host: str | None = None):
        self.model = model or config.MODEL
        self.host = host or config.OLLAMA_HOST
        self.c = Calisma()
        self.turlar: list[Tur] = []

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

    def geri_al(self) -> bool:
        return self.c.geri_al()

    def sifirla(self) -> None:
        self.c = Calisma()
        self.turlar = []

    # ------------------------------------------------------------------ #
    # Sohbet
    # ------------------------------------------------------------------ #
    def mesaj(self, metin: str, ilerleme: Ilerleme = None) -> Tur:
        metin = (metin or "").strip()
        self.c.kullanici_metinleri.append(metin)
        kucuk = tr_kucuk(metin)
        if self.bekleyen and onay_mesaji_mi(metin):
            return self.onayla(ilerleme, kullanici=metin)
        if self.bekleyen and any(k in kucuk.split() or k == kucuk for k in _RED):
            return self.vazgec(kullanici=metin)
        plan = self.c.plan
        if plan is not None and plan.onaylandi and not plan.bitti and onay_mesaji_mi(metin):
            return self._kaydet(self.plani_yurut(ilerleme, kullanici=metin))
        belge, analiz = self._yazi()
        ozet_istegi = any(k in kucuk for k in _OZET_ISTEGI)
        yapilan_istegi = any(k in kucuk for k in _YAPILAN_ISTEGI)
        mevcut = plan if plan is not None and plan.onaylandi and (analiz is None or plan.belge == belge) else None
        if mevcut is not None and (ozet_istegi or yapilan_istegi or plan_istegi_mi(metin)):
            # Aynı yazı için plan zaten onaylanıp uygulandı: sıfırdan kurma, durumu raporla
            if plan_istegi_mi(metin) and any(a.durum != "tamam" for a in mevcut.adimlar):
                for a in mevcut.adimlar:  # atlanan / yapılamayan maddeler yeniden denenir
                    if a.durum in ("atlandi", "hata"):
                        a.durum = "bekliyor"
                return self._kaydet(self.plani_yurut(ilerleme, kullanici=metin))
            return self._kaydet(Tur(kullanici=metin, yanit=self.durum_raporu(tekrar_istegi=plan_istegi_mi(metin))))
        if yapilan_istegi and not ozet_istegi and not plan_istegi_mi(metin):
            return self._kaydet(Tur(kullanici=metin, yanit=self.durum_raporu()))
        if analiz and (plan_istegi_mi(metin) or ozet_istegi):
            return self._kaydet(self._plan_hazirla(metin, belge, analiz, uygula=plan_istegi_mi(metin)))
        tur = sor(self.c, metin, self.turlar, model=self.model, host=self.host, ilerleme=ilerleme)
        return self._kaydet(tur)

    def onayla(self, ilerleme: Ilerleme = None, kullanici: str = "✅ Onaylıyorum") -> Tur:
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
            tur = Tur(kullanici=kullanici, yanit=f"✅ Uygulandı. {sonuc}",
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

    def vazgec(self, kullanici: str = "❌ Vazgeç") -> Tur:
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

    # ------------------------------------------------------------------ #
    # Plan
    # ------------------------------------------------------------------ #
    def _yazi(self):
        """Numaralı istek içeren yüklenmiş yazı (en çok madde içeren)."""
        en_iyi = (None, None)
        for ad, b in self.c.belgeler.items():
            analiz = yazi_analizi(b.metin)
            if analiz.maddeler and (en_iyi[1] is None or len(analiz.maddeler) > len(en_iyi[1].maddeler)):
                en_iyi = (ad, analiz)
        return en_iyi

    def _ana_sayfa(self) -> str | None:
        adaylar = [a for a in self.c.sayfalar if a in self.c.kaynaklar and tutar_sutunu(self.c.sayfalar[a])]
        adaylar = adaylar or list(self.c.sayfalar)
        return max(adaylar, key=lambda a: len(self.c.sayfalar[a])) if adaylar else None

    def _plan_hazirla(self, metin: str, belge: str, analiz, uygula: bool) -> Tur:
        ana = self._ana_sayfa()
        sutunlar = list(self.c.sayfalar[ana].columns) if ana else []
        self.c.plan = plan_olustur(analiz, ana, belge, sutunlar)
        bas = f"**{belge}** yazısında {len(analiz.maddeler)} istek var"
        if analiz.konu:
            bas += f" (Konu: {analiz.konu})"
        govde = self.c.plan.metin()
        if uygula:
            son = "\n\nBu maddeleri sırayla uygulayacağım; silme ve taşıma gibi adımlarda ayrıca onayınızı alacağım. " \
                  "Başlamamı onaylıyor musunuz?"
        else:
            son = "\n\nBu maddeleri sırayla uygulamamı ister misiniz?"
        if not ana:
            son = "\n\nUygulamak için önce Excel dosyasını yüklemeniz gerekiyor."
        return Tur(kullanici=metin, yanit=f"{bas}:\n\n{govde}{son}", onay_bekliyor=bool(ana))

    def durum_raporu(self, tekrar_istegi: bool = False) -> str:
        """'Ne isteniyordu, ne yaptın?' sorusunun cevabı: yazıdaki maddeler durumlarıyla ve yapılan işlemler."""
        c = self.c
        parcalar = []
        plan = c.plan
        if plan is not None:
            tamam = sum(a.durum == "tamam" for a in plan.adimlar)
            parcalar.append(f"**{plan.belge or 'Yazı'}** {len(plan.adimlar)} istek içeriyordu; "
                            f"**{tamam} tanesi uygulandı**:\n\n{plan.metin()}")
            if plan.bitti and tamam == len(plan.adimlar):
                parcalar.append("Yazıdaki maddelerin **hepsi uygulandı**. Sonucu sağdaki sayfalardan kontrol edip "
                                "**Excel olarak indir** ile alabilirsiniz.")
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
            parcalar.append("**Yapılan işlemler** (indirilen Excel'deki 'İşlem Kaydı' sayfasında da yazılı):\n" +
                            "\n".join(satirlar))
        elif plan is None:
            parcalar.append("Henüz çalışma kitabında bir değişiklik yapılmadı.")
        if tekrar_istegi and plan is not None and plan.bitti:
            parcalar.append("Bu maddeleri **tekrar uygulamadım**; aynı işlemleri ikinci kez yapmak mükerrer dağıtım "
                            "ve hesaplara yol açar. Baştan yapmak isterseniz önce **↩ Geri al** ile geri dönün ya da "
                            "**🧹 Yeni iş başlat** ile yeniden başlayın.")
        return "\n\n".join(parcalar)

    def plani_yurut(self, ilerleme: Ilerleme = None, kullanici: str = "") -> Tur:
        """Plandaki bekleyen adımları sırayla uygular. Onay gerekirse, soru çıkarsa veya hata olursa durur."""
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
            tur = self._adim_uygula(adim, ilerleme)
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
                    tur2 = self._adim_uygula(adim, ilerleme, onceki_hata=hata)
                    tur2.olaylar = tur.olaylar + tur2.olaylar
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
                adim.durum = "atlandi"
                return tur
            adim.durum, adim.sonuc = "tamam", basarili[-1]["sonuc"].splitlines()[0][:300]
            self._kaydet(tur)
            son_tur = tur
        if plan is not None and plan.durdur:
            plan.durdur = False
            return Tur(kullanici=kullanici, yanit="⏸️ Durduruldu. Devam etmek için 'devam' yazabilirsiniz.\n\n" +
                       plan.metin())
        return self._kontrol_ozeti()

    def _adim_uygula(self, adim, ilerleme: Ilerleme, onceki_hata: str = "") -> Tur:
        plan = self.c.plan
        onceki = "\n".join(f"- Madde {a.no}: {'tamamlandı' if a.durum == 'tamam' else a.durum}. {a.sonuc[:160]}"
                           for a in plan.adimlar if a.no < adim.no)
        arac = onerilen_arac(adim.istek)
        mesaj = (f"PLAN ADIMI {adim.no}/{len(plan.adimlar)} (yazıdaki madde {adim.no}): {adim.istek}\n"
                 f"Ana veri sayfası: {adim.sayfa}\n"
                 + (f"Bu madde için uygun araç: {arac}. Sütun adlarını GÜNCEL DURUM'daki gibi yaz.\n" if arac else "")
                 + "SADECE bu maddeyi yap; diğer maddelere geçme. Oranları maddedeki değerlerden al. "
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
            satirlar.append(f"- {isaret} **{a.no}.** {a.kisa}: {a.sonuc or a.durum}")
        tamam = sum(a.durum == "tamam" for a in plan.adimlar)
        son = f"\n\n📅 Son teslim tarihi: **{plan.son_tarih}**" if plan.son_tarih else ""
        return Tur(kullanici="", yanit=(f"**Kontrol özeti:** {len(plan.adimlar)} maddeden {tamam} tanesi "
                                        f"uygulandı.\n\n" + "\n".join(satirlar) + son +
                                        "\n\nSonucu sağdaki sayfalardan kontrol edip **Excel olarak indir** ile "
                                        "alabilirsiniz. Yapılan her işlem 'İşlem Kaydı' sayfasında yazılı."))

    # ------------------------------------------------------------------ #
    def _kaydet(self, tur: Tur) -> Tur:
        if tur not in self.turlar:
            self.turlar.append(tur)
        return tur


def _basarili_islemler(tur: Tur) -> list[dict]:
    return [o for o in tur.olaylar if o["basarili"] and o["arac"] in ETIKETLER
            and not o["arac"].startswith(("sayfa_onizle", "deger_dagilimi", "belge_oku", "sorgula", "kitap_bilgisi",
                                          "mukerrer_bul"))]


def _sade_hata(metin: str) -> str:
    metin = metin.replace("HATA: ", "").strip()
    return metin.split("\n")[0][:300]


__all__ = ["Oturum", "onay_sorusu"]
