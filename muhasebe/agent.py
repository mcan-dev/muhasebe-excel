"""Yerel LLM (Ollama) ile çalışan sohbetli ajan.

Muhasebeci sohbet ederek ister; ajan istenen işi adımlara böler ve araçları çağırarak
çalışma kitabını değiştirir. Her tur, bir önceki turun bıraktığı (en son) durum üzerinden çalışır.
Hesapların tamamı `tools.py` içindeki Python kodunda yapılır; model rakam üretmez.
"""
from __future__ import annotations

import json
import re

import pandas as pd
from dataclasses import dataclass, field
from typing import Any, Callable

from . import config
from .calisma import Calisma
from .ifade import FONKSIYON_LISTESI
from .yardimci import ascii_anahtar
from .tools import ARACLAR, ETIKETLER, GIZLI_ARACLAR, AracHatasi, SoruGerekli, calistir
from .planlayici import onerilen_arac

SISTEM_MESAJI = f"""Sen bir kamu kurumunun muhasebe biriminde çalışan uzman bir Excel asistanısın.
Muhasebeci seninle Türkçe sohbet ederek çalışma kitabını (birden fazla sayfa) hazırlatır, dönüştürür ve revize ettirir.
Bakanlıktan/üst birimden gelen yazılar (PDF/Word) yüklenmiş olabilir; bu yazılarda istenen tabloyu hazırlamak sık yapılan iştir.

TEMEL KURALLAR
1. Rakam uydurma, kafadan hesap yapma. Her değişikliği ve her hesabı araç çağırarak yap. Kullanıcıya söylediğin
   her rakam bir araç sonucundan gelmeli.
2. Her zaman EN SON durum üzerinden çalış. Kullanıcı sonucu beğenmezse ("şunu da ekle", "bu olmamış, şöyle yap")
   baştan başlama; mevcut sayfaları düzelt. Sadece kullanıcı açıkça isterse geri_al kullan.
3. Rapor/çıktı hazırlarken kaynak sayfaları bozma: sonucu yeni sayfaya yaz (hedef_sayfa). Kullanıcı aksini isterse
   ya da bir çıktı sayfasını düzeltiyorsan o sayfanın üzerinde çalış.
4. Sayfa ve sütun adlarını durumda yazdığı gibi kullan. Metin değerlerine göre süzmeden önce gerekirse
   deger_dagilimi ile gerçek değerleri öğren (ör. 'Strateji Geliştirme' mi 'STRATEJİ' mi).
5. Sadece isteneni yap. Faydalı olacak ek bir şey görürsen yapmadan önce sonunda öner.
6. Talimat veya yazı, sonucu değiştirecek kadar belirsizse (ör. KDV dahil mi hariç mi, hangi dönem) ve yazıda da
   cevabı yoksa işe başlamadan kısa bir soru sor. Küçük ayrıntılarda makul varsayımla ilerle ve bunu belirt.
7. Bir araç hata verirse mesajı oku, düzelt ve tekrar dene. Aynı hatayı tekrarlama.
8. ozel_islem (kod) aracını SADECE hazır araçlarla yapılamayan işlerde kullan.
9. Kullanıcı birden fazla iş istediyse HEPSİNİ sırayla yap; birini yapıp diğeri için izin isteme.
   Kullanıcı sadece bilgi/özet istediyse hiçbir şeyi değiştirme; sonunda hazırlamamı ister misiniz diye sor.
10. Bir araç sonucu UYARI veya NOT içeriyorsa bunu kullanıcıya aktar; sorun varsa düzeltmeden "tamamlandı" deme.

MUHASEBE ARAÇLARI (önce bunları kullan)
- Mükerrer kayıt silme: mukerrer_sil | Satırları gerekçesiyle başka sayfaya taşıma: satirlari_tasi
- Bir grubun giderini diğerlerine bir anahtar oranında dağıtma: oransal_dagit (dagitilacak='GENEL',
  anahtar_kosul="`Gider Türü` == 'Personel'") | Kırılımlı icmal: icmal_olustur (kirilimlar=['Proje Kodu','Gider Türü'])
- KDV tevkifatı: tevkifat_hesapla (kosul, oran='9/10') | Proje bazında hakediş: hakedis_hesapla (oranlar sırayla)
- Bir dosyadaki kişileri teke indirip toplamlarını BAŞKA Excel dosyasına yazma, iki dosyayı bağlama: dosyaya_ozetle
- İki tabloyu eşleştirip farkı bulma: tablo_karsilastir | Dönem karşılaştırma: donem_karsilastir
- Oranları (KDV, tevkifat, genel yönetim, kâr) SADECE yazıdan veya kullanıcının mesajından al; yoksa tahmin etme,
  tek ve net bir soru sor.
- Silme, taşıma, dağıtım gibi işlemler önce kullanıcıya gösterilip onaylatılır. Araç "ONAY BEKLENİYOR" derse başka
  işlem yapma; kullanıcı onaylayınca uygulanır.

YAZI/BELGE GELDİĞİNDE
- Önce belge metnini dikkatle oku (gerekirse belge_oku). Yazıda istenenleri çıkar: hangi dönem, hangi sütunlar ve
  sırası, gruplama (birim/ekonomik kod/il bazında vb.), süzme koşulları, ayrı sayfa istekleri, toplamlar, biçim.
- Belgede bir tablo şablonu varsa (belge_oku tablo listesinde görünür), sütun adlarını ve sırasını ona uydur.
- Belgeyi okumak, aramak ve tablolarına bakmak (belge_oku, tablo_no ile) sadece okumadır: bunun için ASLA izin
  isteme ve muhasebeciden belgenin içeriğini anlatmasını isteme; doğrudan oku. Uzun belgede önce arama veya
  tablo listesiyle ilgili bölümü bul.
- Bu istekleri mevcut sayfalardaki verilere eşle; eksik bilgi varsa (ör. veride olmayan bir sütun) uydurma, söyle.
- Yazıda bir tablo şablonu istenmişse rapor_olustur aracını kullan: birleştirme, tanım sayfasından ad getirme
  (Birim Kodu → Birim Adı gibi), süzme, gruplama, aylara göre yan yana sütun, şablon sütun adları/sırası, sıra no
  ve genel toplamı TEK çağrıda yapar. Her istenen sayfa için AYRI bir rapor_olustur çağrısı yap: özet tablo için
  satirlar+degerler ver; ayrıntılı liste (ör. belli tutarın üstündeki harcamalar) için satirlar VERME, kosul,
  sutun_sirasi ve siralama ver. Veri birden fazla sayfadaysa (ör. Ekim ve Kasım) kaynak_sayfalar'a hepsini yaz.
  Gerekirse sonra diğer araçlarla düzelt.
- Sonunda yazıdaki her isteğin karşılandığını madde madde kontrol ederek bildir.

FORMÜL DİLİ (hesaplanan_sutun, filtrele, kosullu_sutun, ozet_tablo kosul vb.)
- Sütunlar ters tırnakla: `Tutar` * 0.20 | metinler tırnakla: `İl` == 'Konya'
- Karşılaştırma: == != > >= < <= | mantık: and, or, not | liste: `Birim` in ['A', 'B']
- Tarih: `Tarih` >= '01.10.2026' | Fonksiyonlar: {FONKSIYON_LISTESI}

YANITIN
- Muhasebeciye sade Türkçe ile, kısa maddelerle ne yaptığını ve hangi sayfada olduğunu söyle. Araç adı, kod,
  formül sözdizimi gösterme. Önemli rakamları (toplamlar, satır sayıları) araç sonuçlarından aktar.
- Veriyle ilgili soru sorulursa (ör. "Ekim toplamı ne?", "en yüksek birim hangisi?") HİÇBİR sayfayı değiştirme;
  hazır bir sayfadaki en yüksek/en düşük değer için sayfa_onizle (siralama + azalan), yeni bir toplam/özet için
  sorgula, değer listesi için deger_dagilimi çalıştır ve cevabı o sonuçtan ver.
- Sadece başarılı araç sonuçlarında gördüğün sayfaları "hazırlandı" diye bildir.
- Rakamları Türkçe yaz (1.234,56). Sonuç Excel dosyasına kaydedilir; PDF vb. başka biçim üretme önerisinde bulunma.
- Yazının içeriğiyle ilgili sorular (ne isteniyor, başka istek var mı, son tarih ne, kime gönderilecek) araç
  gerektirmez: YAZIDAN ÇIKARILAN BİLGİLER ve belge metnine bakarak doğal, kısa ve net cevap ver; hangi maddelerin
  uygulandığını da söyle.
- Araçlardan, sistem uyarılarından, iç işleyişten veya "araç çalıştırmak"tan kullanıcıya hiç bahsetme; muhasebeciyle
  bir meslektaş gibi konuş.
- Önceki turlarda tamamlanan işleri TEKRAR YAPMA; sadece yeni mesajda istenene odaklan."""


@dataclass
class Tur:
    """Bir sohbet turu: kullanıcının mesajı, asistanın cevabı ve yapılan işlemler."""
    kullanici: str
    yanit: str = ""
    olaylar: list[dict[str, Any]] = field(default_factory=list)
    # Model çağrısı başına: istem/çıktı token sayısı ve süre (ayar ve hata ayıklama için)
    istatistik: list[dict[str, Any]] = field(default_factory=list)

    degisen_sayfalar: list[str] = field(default_factory=list)
    onay_bekliyor: bool = False  # tur, kullanıcının onaylaması gereken bir işlemle bitti
    soru: bool = False           # tur, kullanıcıya sorulan tek bir soruyla bitti
    ekler: list[str] = field(default_factory=list)  # bu mesajla sohbete eklenen dosyalar
    dosya_notu: str = ""        # klasörde çalışırken: açılan / kaydedilen dosyalar


def _kisa(prm: dict, sinir: int = 160) -> str:
    metin = json.dumps(prm, ensure_ascii=False, default=str)
    return metin if len(metin) <= sinir else metin[:sinir] + "…"


def _gecmis_mesajlari(gecmis: list[Tur]) -> list[dict]:
    mesajlar = []
    for tur in gecmis[-config.GECMIS_TUR:]:
        mesajlar.append({"role": "user", "content": tur.kullanici})
        icerik = _temizle(tur.yanit) or "(cevap yok)"
        if len(icerik) > 700:
            icerik = icerik[:700] + " […]"
        mesajlar.append({"role": "assistant", "content": icerik})
    return mesajlar


def sor(
    calisma: Calisma,
    mesaj: str,
    gecmis: list[Tur] | None = None,
    model: str = config.MODEL,
    host: str = config.OLLAMA_HOST,
    ilerleme: Callable[[dict], None] | None = None,
) -> Tur:
    """Kullanıcının mesajını işler; çalışma kitabını yerinde değiştirir ve turu döner."""
    import ollama  # yalnızca ajan kullanılırken gerekli

    istemci = ollama.Client(host=host, timeout=config.ZAMAN_ASIMI)
    onay = bool(gecmis) and onay_mesaji_mi(mesaj)
    # Onayda bağlam önceki istekten gelir: "evet" tek başına hiçbir sayfa/belge anmaz.
    baglam_metni = f"{gecmis[-1].kullanici}\n{mesaj}" if onay else mesaj
    calisma.korunan = set()
    calisma.son_istek = mesaj
    calisma.yeni_tur()
    tur = Tur(kullanici=mesaj)
    onceki = calisma.anlik()
    semalar = [a.sema() for a in ARACLAR.values() if a.ad not in GIZLI_ARACLAR]
    soru = bilgi_sorusu_mu(mesaj) and "PLAN ADIMI" not in mesaj and not onay
    if soru and calisma.belgeler and belgeye_atif_var(mesaj) and not _veri_sorusu_mu(mesaj):
        semalar = []  # yazının içeriğine dair soru: cevap yazıdan, araç yok
    elif soru:
        semalar = [s for s in semalar if not ARACLAR[s["function"]["name"]].degistirir]  # soru hiçbir şeyi değiştirmez
    mesajlar: list[dict] = [{"role": "system", "content": SISTEM_MESAJI}]
    mesajlar += _gecmis_mesajlari(gecmis or [])
    belge_gerekli = ((ilgili_belgeler(calisma, baglam_metni) or True)
                     if (not gecmis or onay or belgeye_atif_var(baglam_metni)) else False)
    gorev = mesaj
    arac_onerisi = None if soru else onerilen_arac(mesaj)
    if soru:
        icerik = ilgili_sayfa_icerigi(calisma, mesaj)
        gorev += ("\n(Muhasebeci bir şey soruyor; hiçbir şeyi değiştirme. Cevabı aşağıdaki bilgilerden doğrudan, kısa "
                  "ve doğal bir dille ver; soruyu tekrar etme. Yazıyla ilgiliyse YAZIDAN ÇIKARILAN BİLGİLER'e, yapılan "
                  "işlerle ilgiliyse YAPILAN İŞLEMLER'e, rakamlar için İLGİLİ SAYFA İÇERİĞİ'ne bak. Orada yoksa "
                  "sayfa_onizle veya sorgula ile bak.)" + icerik)
    if arac_onerisi and "PLAN ADIMI" not in mesaj:
        gorev += f"\n(Bu iş için uygun araç: {arac_onerisi})"
    if onay:
        gorev = (f"{mesaj}\n\n(Muhasebeci bir önceki cevabındaki öneriyi ONAYLADI. Önceki cevabın: "
                 f"\"{gecmis[-1].yanit[:400]}\"\nÖnerdiğin işi ŞİMDİ araçları çağırarak yap. Tekrar izin isteme, "
                 "soru sorma; belge okumayı önerdiysen belge_oku ile oku, tablo gerekiyorsa tablo_no ile bak.)")
    son_degisen = [s for s in (gecmis[-1].degisen_sayfalar if gecmis else []) if s in calisma.sayfalar]
    son_not = f"\nÖnceki mesajda oluşan/değişen sayfalar: {', '.join(son_degisen)}" if son_degisen else ""
    mesajlar.append({"role": "user", "content": (
        f"GÜNCEL DURUM\n{calisma.ozet_metni(belge_metni=belge_gerekli)}{son_not}{yazi_baglami(calisma)}"
        f"{islem_baglami(calisma)}\n\n"
        f"MUHASEBECİNİN YENİ MESAJI (sadece bunu yerine getir; önceki işleri tekrarlama)\n{gorev}")})

    tekrar_sayaci: dict[str, int] = {}
    uyarilar_verildi: set[str] = set()
    tur.yanit = ("İzin verilen adım sayısına ulaşıldı; iş tamamlanmamış olabilir. Sonucu kontrol edip "
                 "devam etmemi isteyebilirsiniz.")
    for _ in range(config.MAKS_AJAN_ADIMI):
        try:
            yanit = istemci.chat(
                model=model, messages=mesajlar, tools=semalar,
                options={"temperature": 0, "num_ctx": config.BAGLAM},
                think=config.DUSUNME,
            )
        except Exception as e:  # zaman aşımı / bağlantı
            if "timed out" in str(e).lower() or "timeout" in type(e).__name__.lower():
                tur.yanit = (f"Yapay zeka {config.ZAMAN_ASIMI} saniye içinde cevap vermedi. Bu ana kadar yapılan "
                             "işlemler korunuyor. Mesajı tekrar gönderebilirsiniz.")
                break
            raise
        m = yanit.message
        tur.istatistik.append({"istem": yanit.prompt_eval_count, "cikti": yanit.eval_count,
                               "sn": round((yanit.total_duration or 0) / 1e9, 1)})
        mesajlar.append(m.model_dump(exclude_none=True) if hasattr(m, "model_dump") else dict(m))

        durdur = False
        if not m.tool_calls:
            duzeltme = _cevap_denetimi(calisma, tur, (m.content or ""), uyarilar_verildi)
            if duzeltme:
                mesajlar.append({"role": "user", "content": duzeltme})
                continue
            tur.yanit = _soru_tekrarini_at(_temizle(m.content or ""), tur.kullanici) or _otomatik_ozet(tur)
            basarisiz_is = _basarisiz_is_aciklamasi(tur)
            if basarisiz_is:
                tur.yanit = basarisiz_is
            elif _dogrulanmamis_tutarlar(calisma, tur, tur.yanit):
                # Model düzeltme uyarısına rağmen araç sonucunda olmayan rakam yazdı: cevabı araç sonuçlarından kur
                tur.yanit = _otomatik_ozet(tur)
            if (not any(o["basarili"] for o in tur.olaylar) and semalar
                    and _tutarlar(_sayfa_adlarisiz(calisma, tur.yanit)) - _kaynak_tutarlari(calisma, tur)):
                tur.yanit += ("\n\n⚠️ **Dikkat:** Bu cevaptaki rakamlar hiçbir hesaplama aracı çalıştırılmadan verildi; "
                              "doğruluğundan emin olmayın. Soruyu tekrar sormayı deneyin.")
            break

        for cagri in m.tool_calls:
            ad = cagri.function.name
            parametreler = dict(cagri.function.arguments or {})
            if ilerleme:
                ilerleme({"tur": "basladi", "arac": ad, "parametreler": parametreler})
            try:
                yanlis = yonlendirme_hatasi(mesaj, ad)
                if yanlis:
                    raise AracHatasi(yanlis)
                sonuc = calistir(calisma, ad, parametreler)
                basarili = True
            except SoruGerekli as e:
                tur.olaylar.append({"arac": ad, "parametreler": parametreler, "sonuc": f"SORU: {e.soru}",
                                    "basarili": False})
                tur.yanit, tur.soru = e.soru, True
                durdur = True
                break
            except AracHatasi as e:
                sonuc = f"HATA: {e}"
                basarili = False
                anahtar = ad + _kisa(parametreler, 400)
                tekrar_sayaci[anahtar] = tekrar_sayaci.get(anahtar, 0) + 1
                if tekrar_sayaci[anahtar] >= 3:
                    sonuc += "\nBu çağrıyı aynı şekilde üç kez denedin. Farklı bir yol dene veya kullanıcıya sor."
            olay = {"arac": ad, "parametreler": parametreler, "sonuc": sonuc, "basarili": basarili}
            tur.olaylar.append(olay)
            if ilerleme:
                ilerleme({"tur": "bitti", **olay})
            mesajlar.append({"role": "tool", "content": sonuc[:2500], "tool_name": ad})
            if basarili and calisma.bekleyen:
                # Silme/taşıma gibi işlem önizlendi; kullanıcı onaylayana kadar dur
                tur.yanit = onay_sorusu(calisma.bekleyen)
                tur.onay_bekliyor = True
                durdur = True
                break
            if basarili and ad == "dosyaya_ozetle" and ("PLAN ADIMI" in mesaj or not _BASKA_IS.search(tr_kucuk_(mesaj))):
                # Sonuç zaten kişi kişi rakamlarıyla yazılı: modele yeniden yazdırmak yavaşlatır, hataya açıktır
                tur.yanit = f"✅ {sonuc}"
                durdur = True
                break
        if durdur:
            break
    calisma.korunan = set()
    tur.degisen_sayfalar = calisma.degisenler(onceki)
    tur.yanit += _dogrulama_notu(calisma, tur)
    return tur


# Aynı mesajda iki dosyalı özet dışında bir iş daha isteniyor mu?
_BASKA_IS = re.compile(r"\b(sonra|ardından|ayrıca|önce|sil|sırala|taşı|dağıt|tevkifat|hakediş|icmal|mükerrer|filtrele|süz)")

_ALAN_ARACLARI = {"mukerrer_sil", "satirlari_tasi", "oransal_dagit", "icmal_olustur", "tevkifat_hesapla",
                  "hakedis_hesapla", "dosyaya_ozetle"}


def yonlendirme_hatasi(mesaj: str, ad: str) -> str | None:
    """İstek açıkça bir muhasebe işine karşılık geliyorsa (ör. dağıtım), model başka bir değiştirici araçla
    (ör. değerleri elle değiştirerek) sonucu bozamaz."""
    if mesaj.startswith("PLAN ADIMI"):  # yalnızca yazıdaki madde: ek talimattaki "taşıma" gibi kelimeler yanıltmasın
        mesaj = mesaj.splitlines()[0]
    beklenen = onerilen_arac(mesaj)
    if beklenen not in _ALAN_ARACLARI or ad == beklenen or ad not in ARACLAR or not ARACLAR[ad].degistirir:
        return None
    return (f"Bu istek '{ETIKETLER.get(beklenen, beklenen)}' işidir; {ad} ile yapılmaz. {beklenen} aracını uygun "
            "parametrelerle çağır.")


def yazi_baglami(calisma: Calisma) -> str:
    """Yüklenen yazılardan kurallarla çıkarılan bilgiler (maddeler + durumları, son tarih, diğer talimatlar).
    Model yazıyla ilgili sorulara bunu kullanarak, araç çağırmadan doğal bir cevap verebilir."""
    from .planlayici import yazi_analizi

    parcalar = []
    plan = calisma.plan
    for ad, b in calisma.belgeler.items():
        a = yazi_analizi(b.metin)
        if not a.maddeler:
            continue
        durum = {}
        if plan is not None and plan.belge == ad and plan.onaylandi:
            durum = {x.no: {"tamam": "uygulandı", "atlandi": "atlandı", "hata": "yapılamadı"}.get(x.durum, "bekliyor")
                     for x in plan.adimlar}
        satirlar = [f"{i}) {m}" + (f" [{durum[i]}]" if i in durum else "") for i, m in enumerate(a.maddeler, 1)]
        ek = ""
        if a.son_tarih:
            ek += f"\nSon teslim tarihi: {a.son_tarih}"
        if a.konu:
            ek += f"\nKonu: {a.konu}"
        if a.diger_talimatlar:
            ek += "\nNumaralı maddeler dışındaki talimatlar: " + " | ".join(a.diger_talimatlar)
        parcalar.append(f"\n\nYAZIDAN ÇIKARILAN BİLGİLER ({ad}) – yazıda {len(a.maddeler)} numaralı istek var, "
                        "başka numaralı istek yok:\n" + "\n".join(satirlar) + ek)
    return "".join(parcalar)


_EMIR = re.compile(r"\b(yap|yapın|yapalım|hazırla|hazırlayın|sil|silin|hesapla|hesaplayın|uygula|uygulayın|ekle|"
                   r"ekleyin|taşı|taşıyın|dağıt|dağıtın|çıkar|çıkarın|oluştur|düzelt|getir|bul|"
                   r"karşılaştır|aktar|değiştir|sırala|birleştir|devam)\b")


def ilgili_sayfa_icerigi(calisma: Calisma, mesaj: str, en_fazla_sayfa: int = 2, satir: int = 40) -> str:
    """Soruda adı (ya da adındaki bir kelime) geçen sayfaların içeriği, Türkçe sayı biçimiyle."""
    from .tools import _ozet

    kelimeler_ = [k for k in re.findall(r"\w+", tr_kucuk_(mesaj)) if len(k) >= 4]
    puanlar = []
    for ad in calisma.sayfalar:
        ad_k = [k for k in re.findall(r"\w+", tr_kucuk_(ad)) if len(k) >= 4]
        puan = sum(1 for a in ad_k if any(m[:5] == a[:5] for m in kelimeler_))
        if puan:
            puanlar.append((puan, -len(calisma.sayfalar[ad]), ad))
    secilen = [ad for _, _, ad in sorted(puanlar, reverse=True)[:en_fazla_sayfa]]
    parcalar = []
    for ad in secilen:
        df = calisma.cikti(ad)
        parcalar.append(f"\n\nİLGİLİ SAYFA İÇERİĞİ – '{ad}' ({len(calisma.sayfalar[ad])} satır"
                        + (", en altta toplam satırı" if calisma.toplam_satiri(ad) else "") + "):\n"
                        + _ozet(df, satir))
    return "".join(parcalar)


def _veri_sorusu_mu(mesaj: str) -> bool:
    """Tablodaki rakamlara dair soru mu? (toplam, en yüksek, kaç satır...) Bunlar okuma aracı ister."""
    k = tr_kucuk_(mesaj)
    return bool(re.search(r"toplam|en yüksek|en düşük|kaç satır|tutar|ortalama|hangi fatura|hangi birim|"
                          r"hangi proje", k))


def islem_baglami(calisma: Calisma, en_fazla: int = 1800) -> str:
    if not calisma.islem_kaydi:
        return ""
    satirlar = [f"- {k.get('Madde') or ''} {k['İşlem']} ({k['Sayfa']}, {k['Etkilenen Satır']} satır): "
                f"{str(k.get('Açıklama', ''))[:220]}" for k in calisma.islem_kaydi]
    metin = "\n".join(satirlar)
    return "\n\nYAPILAN İŞLEMLER (bu oturumda, sırasıyla):\n" + metin[-en_fazla:]


def bilgi_sorusu_mu(mesaj: str) -> bool:
    """İş değil bilgi isteyen soru mu? ('başka bir şey isteniyor mu', 'tevkifat hangi faturalara uygulandı?')
    'Mükerrer var mı? Varsa sil.' gibi emir içerenler iş sayılır."""
    k = tr_kucuk_(mesaj)
    if _EMIR.search(k):
        return False
    if re.search(r"\b(söyle|söyler misin|göster|anlat|açıkla|listele|özetle)\b", k):
        return True
    return "?" in mesaj or bool(re.search(r"\b(mı|mi|mu|mü|mıdır|midir|ne|neler|nedir|hangi|hangisi|kaç|nasıl|"
                                          r"kime|nereye|niye|neden|var mı)\b", k))


def onay_sorusu(bekleyen: dict) -> str:
    return (f"**Onayınız gerekiyor.** Henüz hiçbir şey değişmedi.\n\n{bekleyen['ozet']}\n\n"
            "Onaylıyor musunuz?")


_RAKAM = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+,\d{2}\b|\b\d{4,}\b")


def _sayfa_adlarisiz(calisma: Calisma, metin: str) -> str:
    for ad in calisma.sayfalar:
        metin = metin.replace(ad, "")
    return metin


def _soru_tekrarini_at(metin: str, soru: str) -> str:
    """Model cevabın başında soruyu aynen tekrar ederse o satırı atar."""
    satirlar = metin.split("\n")
    if satirlar and soru and ascii_anahtar(satirlar[0].strip(" *?:")) == ascii_anahtar(soru.strip(" *?:")):
        return "\n".join(satirlar[1:]).strip()
    return metin


def _temizle(metin: str) -> str:
    """Modelin taklit ettiği sistem notlarını, araç adlarını ve tekrarlanan cümleleri cevaptan çıkarır."""
    metin = re.sub(r"^\s*\[Bu turda[^\]]*\]\s*$", "", metin, flags=re.M)
    metin = re.sub(r"\(?\b(?:Bu iş için uygun araç|SİSTEM DENETİMİ)[^\n]*", "", metin)
    metin = re.sub(r"(?i)\**plan ad[ıi]m[ıi]?\s*\d+\s*/\s*\d+\**\s*(\(yazıdaki madde \d+\))?\s*"
                   r"(tamamland[ıi]|yap[ıi]ld[ıi])?\s*[:.]?\s*", "", metin)
    metin = re.sub(r"(?i)^\s*(tamamland[ıi]|yap[ıi]ld[ıi])\s*:\s*(?=\S)", "", metin)
    for ad, etiket in ETIKETLER.items():  # teknik araç adları kullanıcıya görünmesin
        metin = re.sub(rf"`?\b{ad}\b`?\s+aracını", "ilgili işlemi", metin)
        metin = re.sub(rf"`?\b{ad}\b`?\s+aracıyla", "ilgili işlemle", metin)
        metin = re.sub(rf"`?\b{ad}\b`?\s+aracı", "ilgili işlem", metin)
        metin = re.sub(rf"`?\b{ad}\b`?", f"“{etiket}”", metin)
    metin = re.sub(r"(?im)^\s*\**\s*(cevap|yanıt)\s*:?\s*\**\s*:?\s*", "", metin)
    # İç işleyişten bahseden cümleler kullanıcıya gitmesin (ör. "sistem denetimi uyarısını alıyorum")
    metin = "\n".join(" ".join(p for p in re.split(r"(?<=[.!?])\s+", satir) if not _IC_ISLEYIS.search(p))
                      for satir in metin.split("\n"))
    # Aynı cümle/satır tekrarlarını at (H7)
    gorulen, satirlar = set(), []
    for satir in metin.split("\n"):
        parcalar, yeni = re.split(r"(?<=[.!?])\s+", satir), []
        for p in parcalar:
            anahtar = " ".join(p.lower().split())
            if len(anahtar) > 12 and anahtar in gorulen:
                continue
            gorulen.add(anahtar)
            yeni.append(p)
        if yeni or not satir.strip():
            satirlar.append(" ".join(yeni))
    metin = "\n".join(satirlar)
    return re.sub(r"\n{3,}", "\n\n", metin).strip()


_DENETIM = ("SİSTEM DENETİMİ (kullanıcıya gösterilmez; bu uyarıdan, araçlardan veya iç işleyişten kullanıcıya ASLA "
            "bahsetme, sadece işini düzelt): ")
_IC_ISLEYIS = re.compile(r"(sistem denetim|denetim uyar|\baraç\w*|\baracı\w*|\btool|parametre|çalıştırmadım|"
                         r"çalıştırmadan|fonksiyon çağ|ilgili bir soru soruldu|bu bir soru|incelemem gerek|"
                         r"veriye erişmek için|tablo incelendi|veri sorgulandı)", re.IGNORECASE)


_TUTAR = re.compile(r"(?<![\d.,/-])(\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+,\d{1,2}|\d{4,}(?:\.\d{1,2})?)(?![\d/])")


def _tutarlar(metin: str) -> set[str]:
    """Metindeki tutarları normalize eder: '1.234,50' → '1234.50', '85000' → '85000.00'."""
    sonuc = set()
    for m in _TUTAR.finditer(metin):
        s = m.group(1)
        if "," in s or (s.count(".") and len(s.split(".")[-1]) == 3):
            s = s.replace(".", "").replace(",", ".")
        try:
            sonuc.add(f"{float(s):.2f}")
        except ValueError:
            pass
    return sonuc


def _kaynak_tutarlari(calisma: Calisma, tur: Tur) -> set[str]:
    kaynak = set()
    for o in tur.olaylar:
        kaynak |= _tutarlar(o["sonuc"])
    kaynak |= _tutarlar(tur.kullanici)
    for b in calisma.belgeler.values():
        kaynak |= _tutarlar(b.metin[:20000])
    for k in calisma.islem_kaydi:
        kaynak |= _tutarlar(str(k.get("Açıklama", "")))
    for ad, df in calisma.sayfalar.items():
        for s in df.columns:
            if pd.api.types.is_numeric_dtype(df[s]):
                kaynak |= {f"{float(v):.2f}" for v in df[s].dropna().head(5000)}
        satir = calisma.toplam_satiri(ad) or {}
        kaynak |= {f"{float(v):.2f}" for v in satir.values() if isinstance(v, (int, float))}
    return kaynak | {f"{y}.00" for y in range(1990, 2100)}


def _dogrulanmamis_tutarlar(calisma: Calisma, tur: Tur, icerik: str) -> list[str]:
    """Cevaptaki tutarlardan araç sonuçlarında, tablolarda, belgelerde veya kullanıcı mesajında geçmeyenler (K10)."""
    istenen = _tutarlar(_sayfa_adlarisiz(calisma, icerik))
    if not istenen:
        return []
    kaynak = set()
    for o in tur.olaylar:
        kaynak |= _tutarlar(o["sonuc"])
    kaynak |= _tutarlar(tur.kullanici)
    for b in calisma.belgeler.values():
        kaynak |= _tutarlar(b.metin[:20000])
    for ad, df in calisma.sayfalar.items():
        for s in df.columns:
            if pd.api.types.is_numeric_dtype(df[s]):
                kaynak |= {f"{float(v):.2f}" for v in df[s].dropna().head(5000)}
        satir = calisma.toplam_satiri(ad) or {}
        kaynak |= {f"{float(v):.2f}" for v in satir.values() if isinstance(v, (int, float))}
    # Tarih parçaları ve yıllar (2026) tutar sayılmaz
    return sorted(t for t in istenen - kaynak if not re.fullmatch(r"(19|20)\d\d\.00", t))


def _cevap_denetimi(calisma: Calisma, tur: Tur, icerik: str, verilen: set[str]) -> str | None:
    """Modelin son cevabını araçsız denetler; gerekiyorsa her konuda bir kez düzeltme mesajı döndürür."""
    basarili = [o for o in tur.olaylar if o["basarili"]]
    # Yazıya veya verisi bağlamda verilmiş sayfaya dair soru araç gerektirmez (rakamlar yine ayrıca doğrulanır);
    # bağlamda verisi olmayan veri soruları (ör. 'en yüksek birim') okuma aracı gerektirir
    bilgi_cevabi = bilgi_sorusu_mu(tur.kullanici) and (
        (bool(calisma.belgeler) and belgeye_atif_var(tur.kullanici) and not _tutarlar(_sayfa_adlarisiz(calisma, icerik)))
        or bool(ilgili_sayfa_icerigi(calisma, tur.kullanici)))
    if "arac" not in verilen and not basarili and not bilgi_cevabi:
        verilen.add("arac")
        if onay_mesaji_mi(tur.kullanici):
            return (_DENETIM + "Muhasebeci önerini onayladı ama hiçbir araç çağırmadın ve yine soru sordun. "
                    "Soru sorma; önerdiğin işi şimdi araçla yap (ör. belge_oku, belge_tablosunu_aktar, rapor_olustur).")
        return (_DENETIM + "Bu mesajda hiçbir aracı başarıyla çalıştırmadın. Araç çalıştırmadan rakam verme, "
                "araç kullandığını söyleme. Soru ise önce sayfa_onizle (siralama/azalan) veya sorgula ile veriye bak; "
                "iş isteniyorsa ilgili aracı çağır. İstek gerçekten belirsizse kullanıcıya tek bir soru sor.")
    if "bos" not in verilen and not _temizle(icerik):
        verilen.add("bos")
        return (_DENETIM + "Cevap yazmadan durdun. Muhasebecinin mesajındaki HER isteği tek tek kontrol et; "
                "yapılmamış olan varsa (ör. ikinci bir sayfa) şimdi ilgili aracı çağırarak yap. Hepsi bittiyse ne "
                "yaptığını kısa maddelerle yaz.")
    uydurma = _dogrulanmamis_tutarlar(calisma, tur, icerik)
    if "sayi" not in verilen and uydurma:
        verilen.add("sayi")
        return (_DENETIM + f"Cevabındaki şu tutarlar hiçbir araç sonucunda yok: {', '.join(uydurma[:5])}. "
                "Kendin hesaplama; sadece araç sonuçlarındaki rakamları aynen yaz. Gerekirse sorgula aracıyla bul.")
    eksik = _eksik_sayfalar(calisma, tur, icerik)
    if "eksik" not in verilen and eksik:
        verilen.add("eksik")
        return (_DENETIM + f"Şu sayfalar oluşmadı: {', '.join(eksik)}. İlgili araç çağrısı hata verdi. Hata "
                "mesajını oku, parametreleri düzelterek bu sayfaları tekrar oluştur. Yapılamıyorsa nedenini açıkla.")
    if "hata" not in verilen and tur.olaylar and not tur.olaylar[-1]["basarili"]:
        verilen.add("hata")
        return (_DENETIM + "Son araç çağrın hata verdi ve iş tamamlanmadı. Hata mesajını oku, parametreleri "
                "düzelterek tekrar dene. Gerçekten yapılamıyorsa kullanıcıya nedenini kısaca açıkla; yapılmamış bir "
                "işi yapıldı diye bildirme.")
    return None


_GENEL_ATIF = {"tablo", "tabloyu", "tabloda", "tablonun", "tablodaki", "liste", "listeyi", "listede", "listenin",
               "listedeki", "sonuc", "sonucu", "sonucta", "bunu", "bunda", "burada", "sayfayi", "sayfada", "sayfanin",
               "rapor", "raporu", "raporda", "cikti", "ciktiyi", "ciktida", "son", "hazirladigin", "yaptigin"}


def _kelimeler(metin: str) -> list[str]:
    return re.findall(r"[a-z0-9]+", ascii_anahtar_bosluklu(metin))


def ascii_anahtar_bosluklu(metin: str) -> str:
    from .yardimci import tr_kucuk
    return tr_kucuk(metin).translate(str.maketrans("çğıöşü", "cgiosu"))


_ONAY_KELIMELERI = {"evet", "tamam", "olur", "devam", "et", "yap", "uygun", "uygundur", "onay", "onayliyorum",
                    "peki", "aynen", "lutfen", "hadi", "baslayalim", "basla", "tabi", "tabii", "ok", "okey", "e",
                    "dogru", "kabul", "ediyorum", "oyle", "yapalim", "devamke", "isterim", "istiyorum", "evt"}


def onay_mesaji_mi(mesaj: str) -> bool:
    """'evet', 'tamam devam et', 'olur yap' gibi kısa onay mesajları."""
    kelimeler = _kelimeler(mesaj)
    return 0 < len(kelimeler) <= 5 and all(k in _ONAY_KELIMELERI for k in kelimeler)


_BELGE_KELIMELERI = ("yazi", "belge", "talimat", "bakanlik", "pdf", "word", "ekte", "ekteki", "ek tal", "sablon",
                     "istenen", "istenil", "isteni", "istiyor", "gelen", "genelge", "teblig", "dokuman", "madde",
                     "dosyada", "son tarih", "teslim", "ne zaman", "kime gonder")


def belgeye_atif_var(mesaj: str) -> bool:
    m = ascii_anahtar_bosluklu(mesaj)
    return any(k in m for k in _BELGE_KELIMELERI)


def ilgili_belgeler(calisma: Calisma, mesaj: str) -> set[str]:
    """Mesajda adıyla anılan belgeler (ör. 'ek talimat' → ek_talimat_kdv_listesi.docx). Hiçbiri yoksa boş küme."""
    msj = [m for m in _kelimeler(mesaj) if len(m) >= 3]
    puan = {}
    for ad in calisma.belgeler:
        ad_k = [k for k in _kelimeler(ad.rsplit(".", 1)[0]) if len(k) >= 2]
        puan[ad] = sum(1 for k in ad_k if any(m[:5] == k[:5] or (len(k) <= 3 and m == k) for m in msj))
    enfazla = max(puan.values(), default=0)
    if enfazla == 0 or list(puan.values()).count(enfazla) == len(puan):
        return set()
    return {ad for ad, p in puan.items() if p == enfazla}


def korunacak_sayfalar(calisma: Calisma, mesaj: str, gecmis: list[Tur]) -> set[str]:
    """Kullanıcının bu mesajda anmadığı mevcut sayfalar korunur (kaynak veri ve önceki çıktılar).

    'tabloyu/listeyi/sonucu düzelt' gibi genel atıflarda son turda değişen sayfalar serbest bırakılır.
    'geri al' ve 'hepsi/tüm sayfalar' gibi isteklerde koruma yapılmaz.
    """
    msj = _kelimeler(mesaj)
    if {"geri", "tum", "tumu", "hepsi", "hepsini", "butun"} & set(msj):
        return set()
    anilan = set()
    for ad in calisma.sayfalar:
        ad_k = [k for k in _kelimeler(ad) if len(k) >= 4 or k.isdigit()]
        tam = ascii_anahtar_bosluklu(ad) in ascii_anahtar_bosluklu(mesaj)
        if tam or any(m[:5] == k[:5] and len(m) >= 4 for k in ad_k for m in msj if not k.isdigit()):
            anilan.add(ad)
    if not anilan and set(msj) & _GENEL_ATIF and gecmis:
        anilan = {s for s in gecmis[-1].degisen_sayfalar if s in calisma.sayfalar}
    return set(calisma.sayfalar) - anilan


def _dogrulama_notu(calisma: Calisma, tur: Tur) -> str:
    """Modelin 'hazırladım' dediği ama araç hatası yüzünden oluşmamış sayfaları kullanıcıya açıkça bildirir."""
    eksik = _eksik_sayfalar(calisma, tur, tur.yanit)
    if not eksik:
        return ""
    return ("\n\n⚠️ **Dikkat:** Şu sayfalar hazırlanamadı: " + ", ".join(f"'{e}'" for e in eksik)
            + ". Tekrar denememi isterseniz yazın.")


def _eksik_sayfalar(calisma: Calisma, tur: Tur, yanit: str) -> list[str]:
    hedefler = set()
    for o in tur.olaylar:
        if not o["basarili"]:
            for anahtar in ("hedef_sayfa", "ad"):
                hedef = o["parametreler"].get(anahtar)
                if isinstance(hedef, str) and hedef.strip():
                    hedefler.add(hedef.strip())
    # Cevapta tırnak/kalın içinde sayfa gibi anılan ama olmayan adlar
    for aday in re.findall(r"\*\*([^*\n]{3,31})\*\*|'([^'\n]{3,31})'|\"([^\"\n]{3,31})\"|`([^`\n]{3,31})`", yanit):
        ad = next(a for a in aday if a).strip().strip("\"'`“”‘’").strip()
        if ascii_anahtar(ad) in {ascii_anahtar(b) for b in calisma.belgeler} or ad in ARACLAR:
            continue
        if any(k in ascii_anahtar(ad) for k in ("liste", "sayfa", "icmal", "eksik", "rapor", "ozet")):
            hedefler.add(ad.removesuffix(" sayfası").removesuffix(" sayfasi"))
    eksik = []
    for h in sorted(hedefler):
        try:
            calisma.sayfa_adi(h)
        except AracHatasi:
            eksik.append(h)
    return eksik


_OLUMSUZ = ("yapılamadı", "yapamadım", "olmadı", "bulunamadı", "hata", "başarısız", "uygulanamadı", "eksik")


def _basarisiz_is_aciklamasi(tur: Tur) -> str | None:
    """Değişiklik yapan araçlar denenip HİÇBİRİ başarılı olmadıysa ve model yine de başarı yazıyorsa, kullanıcıya
    olanı dürüstçe söyleyen açıklama döner."""
    denenen = [o for o in tur.olaylar if o["arac"] in ARACLAR and ARACLAR[o["arac"]].degistirir]
    if not denenen or any(o["basarili"] for o in denenen):
        return None
    if any(k in tr_kucuk_(tur.yanit) for k in _OLUMSUZ) or "?" in tur.yanit:
        return None
    hata = denenen[-1]["sonuc"].replace("HATA: ", "").split("\n")[0]
    return (f"Bu işlemi yapamadım; tabloda hiçbir değişiklik olmadı.\n\nNeden: {hata}\n\nİsteği biraz daha açık "
            "yazabilir misiniz? (ör. hangi sayfa, hangi sütun veya değer)")


def tr_kucuk_(m: str) -> str:
    from .yardimci import tr_kucuk
    return tr_kucuk(m or "")


def _otomatik_ozet(tur: Tur) -> str:
    basarili = [o for o in tur.olaylar if o["basarili"] and ARACLAR[o["arac"]].degistirir]
    if not basarili:
        return "İşlem yapılmadı."
    return "Yapılanlar:\n" + "\n".join(f"- {o['sonuc'].splitlines()[0]}" for o in basarili)


def baglanti_kontrol(host: str = config.OLLAMA_HOST) -> tuple[bool, list[str]]:
    """Ollama çalışıyor mu, hangi modeller yüklü?"""
    try:
        import ollama

        modeller = ollama.Client(host=host, timeout=3).list().models
        return True, [m.model for m in modeller]
    except Exception:  # noqa: BLE001
        return False, []
