"""Yerel LLM (Ollama) ile çalışan ajan döngüsü.

İki mod vardır:
- Serbest mod: Model Türkçe talimatı okur, tablo araçlarını sırayla çağırarak işi uygular.
- Tarif güncelleme modu: Model tabloya dokunmaz; tarifin adım listesini düzenleme araçlarıyla
  değiştirir. Her düzenlemeden sonra tarif orijinal tabloya baştan uygulanarak doğrulanır.

Hesaplamaların tamamı `tools.py` içindeki Python kodunda yapılır.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Any, Callable

import pandas as pd

from . import config
from .recipes import adimlari_metne_cevir, uygula
from .tools import ARACLAR, AracHatasi, Oturum, calistir

SISTEM_MESAJI = """Sen bir muhasebe biriminde çalışan Excel düzenleme asistanısın.
Kullanıcı Türkçe talimat verir; sen verilen araçları çağırarak tabloyu düzenlersin.

Kurallar:
- Hesap yapma, rakam uydurma. Her değişikliği mutlaka bir araç çağırarak yap.
- SADECE kullanıcının istediğini yap. İstenmeyen ek adım (toplam satırı, sıralama, yuvarlama,
  biçim vb.) ekleme; faydalı olacağını düşünüyorsan özette öner.
- Sütun adlarını tablodaki haliyle, birebir kullan. Emin değilsen önce `tablo_bilgisi` çağır.
- Birden fazla dosya varsa diğerleri `tablo` parametresiyle (dosya2, dosya3...) kullanılır.
  Karşılaştırma/mutabakatta hangi sütunların eşleştiğinden emin değilsen önce `tablolari_listele`
  ile bak; yine emin olamazsan kullanıcıya sor.
- Formüllerde sütun adlarını ters tırnakla yaz: `Tutar` * 0.20
- İşi küçük adımlara böl ve sırayla uygula. Bir araç hata verirse mesajı oku ve düzelterek tekrar dene.
- Talimat belirsizse tahmin yürütme; ne kastedildiğini Türkçe sor.
- İş bitince yaptıklarını kısa maddeler halinde Türkçe özetle."""

TARIF_SISTEM_MESAJI = """Sen bir muhasebe biriminde kayıtlı Excel tariflerini düzenleyen asistansın.
Tarif, sırayla uygulanan adımlardan oluşur. Kullanıcı Türkçe olarak tarifte ne değişeceğini söyler.

Kurallar:
- Tabloyu doğrudan değiştirme. Sadece adım düzenleme araçlarını kullan:
  adim_ekle, adim_sil, adim_degistir, adim_tasi, tarif_goster.
- Sadece istenen değişikliği yap; diğer adımlara dokunma.
- Adım numaraları 1'den başlar. Her düzenlemeden sonra güncel liste sana gösterilir.
- Bir düzenleme hata verirse mesajı oku ve düzelterek tekrar dene.
- Talimat belirsizse tahmin yürütme; Türkçe soru sor.
- Bitince yaptığın değişikliği bir iki cümleyle Türkçe özetle."""


@dataclass
class AjanSonucu:
    yanit: str
    olaylar: list[dict[str, Any]] = field(default_factory=list)  # arayüzde göstermek için


# --------------------------------------------------------------------------- #
# Tarif düzenleme araçları
# --------------------------------------------------------------------------- #
class TarifDuzenleyici:
    """Tarifin adım listesini değiştirir; her değişikliği orijinal tabloda doğrular."""

    def __init__(self, tarif: dict, orijinal: pd.DataFrame, ekler: dict | None = None,
                 ek_adlari: dict | None = None):
        self.tarif = copy.deepcopy(tarif)
        self.tarif.setdefault("adimlar", [])
        self.orijinal = orijinal
        self.ekler = ekler or {}
        self.ek_adlari = ek_adlari or {}
        self.sonuc: Oturum = uygula(self.tarif, orijinal, self.ekler, self.ek_adlari)

    @property
    def adimlar(self) -> list[dict]:
        return self.tarif["adimlar"]

    def _sira(self, sira: Any, ekleme: bool = False) -> int:
        sinir = len(self.adimlar) + (1 if ekleme else 0)
        try:
            i = int(sira)
        except (TypeError, ValueError):
            raise AracHatasi(f"Adım numarası sayı olmalı, verilen: {sira!r}")
        if not 1 <= i <= sinir:
            raise AracHatasi(f"Adım numarası 1 ile {sinir} arasında olmalı, verilen: {i}")
        return i - 1

    def _dogrula_ve_uygula(self, yeni_adimlar: list[dict], mesaj: str) -> str:
        deneme = {**self.tarif, "adimlar": yeni_adimlar}
        try:
            sonuc = uygula(deneme, self.orijinal, self.ekler, self.ek_adlari)
        except RuntimeError as e:
            raise AracHatasi(f"Değişiklik uygulanmadı, tarif bu haliyle çalışmıyor: {e}") from e
        self.tarif["adimlar"] = yeni_adimlar
        self.sonuc = sonuc
        return (
            f"{mesaj}\nGüncel adımlar:\n{adimlari_metne_cevir(yeni_adimlar)}\n"
            f"Sonuç tablosu: {len(sonuc.df)} satır, sütunlar: {', '.join(map(str, sonuc.df.columns))}"
        )

    # --- araçlar ---
    def tarif_goster(self) -> str:
        return adimlari_metne_cevir(self.adimlar)

    def adim_ekle(self, sira: int, arac: str, parametreler: dict | None = None) -> str:
        if arac not in ARACLAR or not ARACLAR[arac].degistirir:
            raise AracHatasi(f"'{arac}' tarife eklenebilecek bir araç değil.")
        i = self._sira(sira, ekleme=True)
        yeni = copy.deepcopy(self.adimlar)
        yeni.insert(i, {"arac": arac, "parametreler": parametreler or {}})
        return self._dogrula_ve_uygula(yeni, f"{i + 1}. sıraya '{arac}' eklendi.")

    def adim_sil(self, sira: int) -> str:
        i = self._sira(sira)
        yeni = copy.deepcopy(self.adimlar)
        silinen = yeni.pop(i)
        return self._dogrula_ve_uygula(yeni, f"{i + 1}. adım ('{silinen['arac']}') silindi.")

    def adim_degistir(self, sira: int, parametreler: dict, arac: str | None = None) -> str:
        i = self._sira(sira)
        yeni = copy.deepcopy(self.adimlar)
        if arac:
            if arac not in ARACLAR or not ARACLAR[arac].degistirir:
                raise AracHatasi(f"'{arac}' tarifte kullanılabilecek bir araç değil.")
            yeni[i]["arac"] = arac
        yeni[i]["parametreler"] = parametreler
        return self._dogrula_ve_uygula(yeni, f"{i + 1}. adım güncellendi.")

    def adim_tasi(self, sira: int, yeni_sira: int) -> str:
        i, j = self._sira(sira), self._sira(yeni_sira)
        yeni = copy.deepcopy(self.adimlar)
        yeni.insert(j, yeni.pop(i))
        return self._dogrula_ve_uygula(yeni, f"{i + 1}. adım {j + 1}. sıraya taşındı.")

    def semalar(self) -> list[dict]:
        sira = {"type": "integer", "description": "Adım numarası (1'den başlar)"}
        prm = {"type": "object", "description": "Aracın parametreleri, örn. {\"sutunlar\": [\"Tutar\"]}"}
        arac = {"type": "string", "enum": [a.ad for a in ARACLAR.values() if a.degistirir]}

        def f(ad, aciklama, props, zorunlu):
            return {"type": "function", "function": {"name": ad, "description": aciklama, "parameters": {
                "type": "object", "properties": props, "required": zorunlu}}}

        return [
            f("tarif_goster", "Tarifin güncel adımlarını listeler.", {}, []),
            f("adim_ekle", "Verilen sıraya yeni adım ekler.", {"sira": sira, "arac": arac, "parametreler": prm},
              ["sira", "arac", "parametreler"]),
            f("adim_sil", "Bir adımı siler.", {"sira": sira}, ["sira"]),
            f("adim_degistir", "Bir adımın parametrelerini (isteğe bağlı aracını da) değiştirir. "
              "Parametrelerin TAMAMINI ver.", {"sira": sira, "parametreler": prm, "arac": arac},
              ["sira", "parametreler"]),
            f("adim_tasi", "Bir adımı başka sıraya taşır.", {"sira": sira, "yeni_sira": sira},
              ["sira", "yeni_sira"]),
        ]

    def calistir(self, ad: str, parametreler: dict) -> str:
        fonk = getattr(self, ad, None) if ad in {"tarif_goster", "adim_ekle", "adim_sil",
                                                   "adim_degistir", "adim_tasi"} else None
        if fonk is None:
            raise AracHatasi(f"Tarif düzenlerken '{ad}' kullanılamaz. Adım düzenleme araçlarını kullan.")
        try:
            return fonk(**parametreler)
        except TypeError as e:
            raise AracHatasi(f"'{ad}' parametreleri hatalı: {e}") from e


def _arac_katalogu() -> str:
    return "\n".join(
        f"- {a.ad}: {a.aciklama} Parametreler: {', '.join(a.parametreler) or 'yok'}"
        for a in ARACLAR.values() if a.degistirir
    )


# --------------------------------------------------------------------------- #
# Ajan döngüsü
# --------------------------------------------------------------------------- #
def calistir_ajan(
    oturum: Oturum,
    talimat: str,
    gecmis: list[dict] | None = None,
    mevcut_tarif: dict | None = None,
    model: str = config.MODEL,
    host: str = config.OLLAMA_HOST,
    ilerleme: Callable[[dict], None] | None = None,
) -> AjanSonucu:
    """Talimatı yerine getirene kadar modeli ve araçları döngüde çalıştırır.

    `mevcut_tarif` verilirse tarif güncelleme modunda çalışır; bu durumda `oturum.df`
    orijinal tablo olmalıdır ve sonunda oturum, güncellenmiş tarifin sonucuyla değiştirilir.
    `gecmis` verilirse sohbet geçmişi olarak kullanılır ve yerinde güncellenir.
    """
    import ollama  # yalnızca ajan kullanılırken gerekli

    istemci = ollama.Client(host=host)
    sutunlar = ", ".join(f"{s} ({oturum.df[s].dtype})" for s in oturum.df.columns)
    if oturum.ekler:
        sutunlar += "\n\nKarşılaştırma için diğer dosyalar:\n" + "\n".join(
            f"- {ad} ({oturum.ek_adlari.get(ad, ad)}): {len(t)} satır. Sütunlar: {', '.join(map(str, t.columns))}"
            for ad, t in oturum.ekler.items()
        )
    mesajlar = gecmis if gecmis is not None else []

    if mevcut_tarif:
        duzenleyici = TarifDuzenleyici(mevcut_tarif, oturum.df, oturum.ekler, oturum.ek_adlari)
        semalar = duzenleyici.semalar()
        if not mesajlar:
            mesajlar.append({"role": "system", "content": TARIF_SISTEM_MESAJI})
        baglam = (
            f"Orijinal tablonun sütunları: {sutunlar}\n\n"
            f"'{mevcut_tarif.get('ad')}' tarifinin adımları:\n{duzenleyici.tarif_goster()}\n\n"
            f"Adımlarda kullanılabilecek araçlar:\n{_arac_katalogu()}"
        )
        arac_calistir = duzenleyici.calistir
    else:
        duzenleyici = None
        semalar = [a.sema() for a in ARACLAR.values()]
        if not mesajlar:
            mesajlar.append({"role": "system", "content": SISTEM_MESAJI})
        baglam = f"Mevcut tablo: {len(oturum.df)} satır. Sütunlar: {sutunlar}"
        arac_calistir = lambda ad, prm: calistir(oturum, ad, prm)  # noqa: E731

    mesajlar.append({"role": "user", "content": f"{baglam}\n\nTalimat: {talimat}"})
    olaylar: list[dict[str, Any]] = []
    yanit_metni = "İzin verilen adım sayısına ulaşıldı; işlem tamamlanamamış olabilir. Lütfen sonucu kontrol edin."

    for _ in range(config.MAKS_AJAN_ADIMI):
        yanit = istemci.chat(
            model=model, messages=mesajlar, tools=semalar,
            options={"temperature": 0},
            think=config.DUSUNME,  # qwen3 gibi modellerde düşünme modu; kapalıyken çok daha hızlı
        )
        mesaj = yanit.message
        mesajlar.append(mesaj.model_dump(exclude_none=True) if hasattr(mesaj, "model_dump") else dict(mesaj))

        if not mesaj.tool_calls:
            yanit_metni = mesaj.content or ""
            break

        for cagri in mesaj.tool_calls:
            ad = cagri.function.name
            parametreler = dict(cagri.function.arguments or {})
            try:
                sonuc = arac_calistir(ad, parametreler)
                basarili = True
            except AracHatasi as e:
                sonuc = f"HATA: {e}"
                basarili = False
            olay = {"arac": ad, "parametreler": parametreler, "sonuc": sonuc, "basarili": basarili}
            olaylar.append(olay)
            if ilerleme:
                ilerleme(olay)
            mesajlar.append({"role": "tool", "content": sonuc, "tool_name": ad})

    if duzenleyici is not None:
        s = duzenleyici.sonuc
        oturum.df, oturum.bicimler, oturum.toplam, oturum.mutabakat = s.df, s.bicimler, s.toplam, s.mutabakat
        oturum.adimlar = duzenleyici.adimlar
    return AjanSonucu(yanit=yanit_metni, olaylar=olaylar)


def baglanti_kontrol(host: str = config.OLLAMA_HOST) -> tuple[bool, list[str]]:
    """Ollama çalışıyor mu, hangi modeller yüklü?"""
    try:
        import ollama

        modeller = ollama.Client(host=host).list().models
        return True, [m.model for m in modeller]
    except Exception:  # noqa: BLE001
        return False, []
