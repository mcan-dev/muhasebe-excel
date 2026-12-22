"""Muhasebe Asistanı - yerel sohbet arayüzü.

Asistan seçilen klasördeki Excel ve yazılar üzerinde çalışır; değişiklikler doğrudan dosyaya kaydedilir
(klasöre yedek dosyası yazılmaz; geri alma uygulamanın kendi kaydından yapılır).

Çalıştırma:  streamlit run app.py
"""
from __future__ import annotations

import html
import re
import shutil
from datetime import datetime
from pathlib import Path

import streamlit as st

from muhasebe import config, kayit, klasor
from muhasebe.agent import Tur, baglanti_kontrol
from muhasebe.agent import _temizle as temizle
from muhasebe.oturum import Oturum
from muhasebe.planlayici import madde_adi
from muhasebe.tools import ETIKETLER
from muhasebe.yardimci import AracHatasi

st.set_page_config(page_title="Muhasebe Asistanı", page_icon=":material/table_chart:", layout="wide",
                   initial_sidebar_state="expanded")
ss = st.session_state

st.markdown(f"<style>{(config.PROJE_KOKU / 'muhasebe' / 'stil.css').read_text(encoding='utf-8')}</style>",
            unsafe_allow_html=True)

# Araç çalışırken durum satırında gösterilecek ifade
SURUYOR = {
    "rapor_olustur": "Tablo hazırlanıyor", "sorgula": "Veriye bakılıyor", "sayfa_onizle": "Tablo inceleniyor",
    "deger_dagilimi": "Değerler inceleniyor", "belge_oku": "Belge okunuyor", "sayfalari_birlestir":
    "Sayfalar eşleştiriliyor", "alt_alta_birlestir": "Sayfalar birleştiriliyor", "filtrele": "Süzülüyor",
    "toplam_satiri": "Toplam satırı ekleniyor", "ozel_islem": "Özel işlem yapılıyor",
    "mukerrer_sil": "Mükerrer kayıtlar aranıyor", "satirlari_tasi": "Satırlar hazırlanıyor",
    "oransal_dagit": "Dağıtım hesaplanıyor", "icmal_olustur": "İcmal hazırlanıyor",
    "tevkifat_hesapla": "Tevkifat hesaplanıyor", "hakedis_hesapla": "Hakediş hesaplanıyor",
    "dosyaya_ozetle": "Diğer dosyaya özetleniyor", "tablo_karsilastir": "Tablolar karşılaştırılıyor", "donem_karsilastir": "Dönemler karşılaştırılıyor",
}
# Madde durumu -> (ikon, yazı, stil sınıfı); durum yalnız renkle değil ikon ve yazıyla da belli olur
DURUM = {
    "tamam": ("check_circle", "Tamamlandı", "tamam"), "yapiliyor": ("progress_activity", "Yapılıyor", "suruyor"),
    "hata": ("error", "Yapılamadı", "hata"), "atlandi": ("skip_next", "Atlandı", "bekliyor"),
    "bekliyor": ("radio_button_unchecked", "Bekliyor", "bekliyor"),
}
# Cevap metinlerindeki işaretler ekranda ikon olarak çizilir (kayıtlı metin değişmez)
IKONLAR = {
    "✅": ":green[:material/check_circle:]", "⚠": ":orange[:material/warning:]", "❌": ":red[:material/cancel:]",
    "⏭": ":material/skip_next:", "⏳": ":material/hourglass_top:", "⏸": ":material/pause_circle:",
    "❓": ":orange[:material/help:]", "📅": ":material/event:", "📂": ":material/folder_open:",
    "💾": ":material/save:", "🔗": ":material/link:", "🔄": ":material/sync:", "📊": ":material/table_chart:", "📄": ":material/description:",
}
ORNEK_KAYNAK = config.PROJE_KOKU / "ornek_veriler" / "test_paketi" / "1_bakanlik_yazisi"
ORNEK_DOSYALAR = ["giderler_2026.xlsx", "bakanlik_yazisi.pdf"]


def ikon(ad: str, sinif: str = "") -> str:
    """HTML içinde Material ikonu (yazı tipi Streamlit ile gelir; internet gerekmez)."""
    return f"<span class='ikon {sinif}' aria-hidden='true'>{ad}</span>"


def ikonla(metin: str) -> str:
    return re.sub("([" + "".join(IKONLAR) + "])\ufe0f?", lambda m: IKONLAR[m.group(1)], metin or "")


def sadelestir(metin: str, plan_adimi: bool = False) -> str:
    """Cevabı ekranda daha okunur gösterir; kayıtlı metin ve rakamlar değişmez."""
    metin = re.sub(r"(?m)^- +((?:[✅⚠❌⏭⏳]\ufe0f?)? *)\*\*(\d+)\.\*\* *", r"\2. \1", metin)  # hem nokta hem numara olmasın
    metin = re.sub(r"'?`([^`]+)` == '([^']+)''?", r"**\1: \2**", metin)                    # süzme ifadesi yerine düz yazı
    metin = re.sub(r"(?m)^(- .+)\n(?=[^\s-])", r"\1\n\n", metin)  # listeden sonraki cümle son maddeye yapışmasın
    if plan_adimi:  # iş listesi kendiliğinden sürer; cevap bekleniyormuş gibi görünmesin
        metin = re.sub(r"(?mi)^\W*devam etmek ister(?: misiniz|seniz)\b.*$", "", metin)
    return ikonla(metin.strip())


def ornek_klasor_yolu() -> Path:
    belgeler = Path.home() / "Documents"
    return (belgeler if belgeler.is_dir() else Path.home()) / "Muhasebe Asistanı Örnek"


# --------------------------------------------------------------------------- #
# Durum: oturum + bilgisayara kayıt (sayfa yenilenince geri yüklenir)
# --------------------------------------------------------------------------- #
def _bos_durum() -> None:
    ss.oturum = Oturum()
    ss.bekleyen_mesaj = ss.bekleyen_eylem = None


def kaydet() -> None:
    kayit.kaydet(ss.oturum, {})


def sifirla() -> None:
    """Yeni iş: sohbet temizlenir; seçili klasör ve içindeki dosyalar olduğu gibi kalır."""
    eski = ss.oturum.klasor
    kayit.sil()
    _bos_durum()
    if eski is not None and Path(eski).is_dir():
        ss.oturum.klasor_sec(eski)


def klasoru_ac(yol: str | Path) -> str | None:
    """Klasörü çalışma klasörü yapar; hata varsa mesajını döner."""
    try:
        yeni = Path(str(yol).strip().strip('"'))
        if ss.oturum.klasor is not None and yeni.resolve() != ss.oturum.klasor:
            kayit.sil()
            _bos_durum()
        ss.oturum.klasor_sec(yeni)
    except (AracHatasi, OSError) as e:
        return str(e)
    klasor.son_klasoru_kaydet(ss.oturum.klasor)
    kaydet()
    return None


if "oturum" not in ss:
    _bos_durum()
    geri = kayit.yukle()
    if geri is not None:
        oturum, _ek, zaman = geri
        oturum.c.plan_esitle()  # geri alınmış maddeler iş listesinde 'tamam' görünmesin
        ss.oturum = oturum
        if oturum.turlar:
            st.toast(f"Kaldığınız yerden devam ediyorsunuz ({zaman:%d.%m.%Y %H:%M} kaydı).", icon=":material/history:")
    if ss.oturum.klasor is None and (son := klasor.son_klasor()) is not None:
        ss.oturum.klasor_sec(son)

o: Oturum = ss.oturum
c = o.c


@st.cache_data(ttl=20, show_spinner=False)
def model_durumu() -> tuple[bool, bool]:
    calisiyor, modeller = baglanti_kontrol()
    return calisiyor, any(m.split(":")[0] == config.MODEL.split(":")[0] and
                          (":" not in config.MODEL or m == config.MODEL) for m in modeller)


def klasor_secici(anahtar: str, birincil: bool = False) -> None:
    """'Klasör seç' düğmesi (Windows klasör penceresi) ve elle yol yazma kutusu."""
    if birincil:
        sec_yeri, yol_yeri = st.container(), st.expander("Klasör yolunu elle yaz")
    else:
        k1, k2 = st.columns(2)
        sec_yeri, yol_yeri = k1, k2.popover("Yolu yaz", width="stretch", help="Klasör yolunu elle yazın")
    if sec_yeri.button("Klasör seç" if birincil else "Değiştir", key=f"sec_{anahtar}",
                 icon=":material/folder_open:",
                 type="primary" if birincil else "secondary", width="stretch",
                 help="Windows'un klasör seçme penceresi açılır (pencere arkada kalırsa görev çubuğuna bakın)."):
        with st.spinner("Klasör seçme penceresi açık…"):
            secilen = klasor.pencereyle_sec(o.klasor or Path.home())
        if secilen is not None:
            hata = klasoru_ac(secilen)
            if hata:
                st.error(hata)
            else:
                st.rerun()
    with yol_yeri:
        yol = st.text_input("Klasör yolu", placeholder=r"C:\Muhasebe\Aralık", key=f"yol_{anahtar}",
                            label_visibility="collapsed")
        if st.button("Bu klasörü aç", key=f"ac_{anahtar}", width="stretch", disabled=not yol.strip()):
            hata = klasoru_ac(yol)
            if hata:
                st.error(hata)
            else:
                st.rerun()


# --------------------------------------------------------------------------- #
# Kenar çubuğu: çalışma klasörü
# --------------------------------------------------------------------------- #
def plan_listesi() -> str:
    """İş listesi kartı: ilerleme çubuğu ve maddelerin durumu."""
    p = o.plan
    tamam = sum(a.durum == "tamam" for a in p.adimlar)
    satirlar = []
    for a in p.adimlar:
        simge, yazi_, sinif = DURUM.get(a.durum, DURUM["bekliyor"])
        ad = madde_adi(a.istek)
        satirlar.append(f"<li class='{sinif}' title='{html.escape(a.istek, quote=True)}'>{ikon(simge)}"
                        f"<span class='madde'>{a.no}. {html.escape(ad)}</span><span class='durum'>{yazi_}</span></li>")
    tarih = f"<div class='son-tarih'>{ikon('event')} Son tarih: <b>{html.escape(p.son_tarih)}</b></div>" \
        if p.son_tarih else ""
    return (f"<div class='is-listesi'><div class='ust'><b>İş listesi</b><span>{tamam}/{len(p.adimlar)} madde</span></div>"
            f"<div class='cubuk'><i style='width:{100 * tamam // max(len(p.adimlar), 1)}%'></i></div>"
            f"<ul>{''.join(satirlar)}</ul>{tarih}</div>")


def plan_ciz() -> None:
    if o.plan is not None and o.plan.onaylandi:
        plan_alani.markdown(plan_listesi(), unsafe_allow_html=True)


with st.sidebar:
    st.markdown(f"<div class='marka'><span class='logo'>{ikon('table_chart')}</span><div><b>Muhasebe Asistanı</b>"
                "<small>Bu bilgisayarda, çevrimdışı çalışır</small></div></div>", unsafe_allow_html=True)
    if st.button("Yeni iş başlat", width="stretch", icon=":material/add:",
                 help="Sohbeti temizler. Klasördeki dosyalar olduğu gibi kalır."):
        sifirla()
        st.rerun()
    plan_alani = st.empty()  # iş sürerken de güncellenir
    plan_ciz()
    st.markdown("<div class='bolum'>Çalışma klasörü</div>", unsafe_allow_html=True)
    if o.klasor is not None:
        dosyalar = o.klasor_dosyalari()
        satirlar = "".join(
            f"<li title='{html.escape(d.name, quote=True)}'>"
            f"{ikon('table_chart' if klasor.tablo_mu(d) else 'description', 'tablo' if klasor.tablo_mu(d) else 'yazi')}"
            f"<span class='ad'>{html.escape(d.name)}</span>"
            + ("<span class='rozet' title='Asistan bu dosyayı okudu'>Okundu</span>" if d.name in o.acik else "") + "</li>" for d in dosyalar)
        st.markdown(f"<div class='klasor-karti' title='{html.escape(str(o.klasor), quote=True)}'>"
                    f"<div class='klasor-adi'>{ikon('folder')}<b>{html.escape(o.klasor.name)}</b></div>"
                    + (f"<ul class='dosyalar'>{satirlar}</ul>" if dosyalar else
                       "<p class='bos'>Bu klasörde Excel veya yazı dosyası yok.</p>") + "</div>",
                    unsafe_allow_html=True)
        if o.yazilamayan:
            st.warning("Kaydedilemeyen dosya: " + ", ".join(sorted(o.yazilamayan)) +
                       ". Excel'de açıksa kapatıp tekrar deneyin.")
            if st.button("Şimdi kaydet", width="stretch", icon=":material/save:", type="primary"):
                notlar = o.simdi_kaydet()
                if o.turlar:
                    o.turlar[-1].dosya_notu = " · ".join(n for n in [o.turlar[-1].dosya_notu, *notlar] if n)
                kaydet()
                st.rerun()
        if c.baglantilar:
            st.markdown("<div class='bolum'>Bağlı dosyalar</div>", unsafe_allow_html=True)
            for b in c.baglantilar:
                st.markdown(f"<div class='klasor-karti baglanti' title='İlk dosya değişip kaydedilince ikincisi "
                            f"kendiliğinden yeniden hesaplanır'>{ikon('link')}<span>{html.escape(b['kaynak'])} "
                            f"{ikon('arrow_forward')} <b>{html.escape(b['hedef'])}</b>"
                            + (f"<small>Son güncelleme: {html.escape(b['zaman'])}</small>" if b.get("zaman") else "")
                            + "</span></div>", unsafe_allow_html=True)
                if st.button("Bağlantıyı kaldır", key=f"bag_{b['kaynak']}_{b['hedef']}", icon=":material/link_off:",
                             width="stretch", disabled=bool(o.bekleyen),
                             help="Dosyalar son haliyle kalır; artık birbirini güncellemez."):
                    o.baglantiyi_kaldir(b["hedef"])
                    kaydet()
                    st.rerun()
        klasor_secici("kenar")
    else:
        st.caption("Henüz klasör seçilmedi.")

    with st.expander("Nasıl kullanılır?", icon=":material/help:"):
        st.markdown(
            "1. Excel dosyanızın ve gelen **yazının** (PDF/Word, fotoğraf) bulunduğu **klasörü** seçin.\n"
            "2. Ne istediğinizi yazın; dosya adını anmanız yeterli (ör. *\"giderler_2026 dosyasındaki mükerrer "
            "kayıtları sil\"*).\n"
            "3. Silme, taşıma, dağıtım gibi işlemlerden önce ne değişeceği gösterilir; **Onayla** ya da "
            "**Vazgeç** deyin.\n"
            "4. Onaylanan her değişiklik **hemen Excel dosyasına kaydedilir**. **Geri al** dosyayı da önceki "
            "haline döndürür: isterseniz yalnızca son işlemi, isterseniz hepsini; klasörde ayrıca yedek dosyası oluşmaz.\n"
            "5. Yapılan her işlem Excel'deki **İşlem Kaydı** sayfasına yazılır.\n\n"
            "Dosya Excel'de açıksa kaydedilemez; önce Excel'de kapatın.")
    _servis, _yuklu = model_durumu()
    _model_durum = "hazır" if _servis and _yuklu else ("yüklü değil" if _servis else "servis kapalı")
    _sinif = "hazir" if _servis and _yuklu else "kapali"
    st.markdown(f"<div class='model {_sinif}' title='Bu bilgisayarda çalışan yerel yapay zekâ modeli. Değiştirmek için "
                f"README → Ayarlar.'><i></i><span>Yapay zekâ modeli</span><b>{html.escape(config.MODEL)}</b>"
                f"<span>{_model_durum}</span></div>", unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Başlık
# --------------------------------------------------------------------------- #
calisiyor, model_var = model_durumu()
st.markdown("<h1 class='baslik'>" + ("Muhasebe Asistanı" if o.klasor is None else html.escape(o.klasor.name)) + "</h1>"
            + ("" if o.turlar else "<p class='alt-baslik'>Klasördeki Excel ve yazılar üzerinde çalışır; onayladığınız "
               "değişiklikler doğrudan dosyaya kaydedilir.</p>"), unsafe_allow_html=True)
if not calisiyor:
    st.error("Yapay zekâ servisi (Ollama) çalışmıyor; sohbet şu an kullanılamaz. Başlat menüsünden Ollama'yı açın.")
elif not model_var:
    st.warning(f"'{config.MODEL}' yapay zekâ modeli bu bilgisayarda yüklü değil. Bilgi İşlem'e bildirin.")

# --------------------------------------------------------------------------- #
# Karşılama: klasör seçilmedi
# --------------------------------------------------------------------------- #
if o.klasor is None:
    st.write("")
    k1, k2, k3 = st.columns(3)
    for no, kolon, (baslik, metin) in zip((1, 2, 3), (k1, k2, k3), [
        ("Klasörü seçin", "Excel listenizin ve bakanlıktan gelen yazının (PDF, Word ya da fotoğraf) "
                             "bulunduğu klasör."),
        ("Ne istediğinizi yazın", "\"Yazıda istenenlerin hepsini yap\" gibi; asistan maddeleri çıkarıp "
                                    "sırayla uygular, değişikliklerden önce onay ister."),
        ("Excel'de kontrol edin", "Değişiklikler dosyanın kendisine kaydedilir; formüller ve başlıklar korunur, "
                                     "Geri al ile önceki haline dönülür."),
    ]):
        kolon.markdown(f"<div class='kart'><span class='no'>{no}</span><h4>{baslik}</h4><p>{metin}</p></div>", unsafe_allow_html=True)
    st.write("")
    orta = st.columns([1, 2, 1])[1]
    with orta:
        klasor_secici("ana", birincil=True)
        if all((ORNEK_KAYNAK / d).exists() for d in ORNEK_DOSYALAR):
            hedef = ornek_klasor_yolu()
            if st.button("Örnek klasörle dene", width="stretch", icon=":material/science:",
                         help=f"Hayali bir gider listesi ve bakanlık yazısı '{hedef}' klasörüne kopyalanır "
                              "(klasör varsa içindeki örnek dosyalar yenilenir)."):
                hedef.mkdir(parents=True, exist_ok=True)
                for d in ORNEK_DOSYALAR:
                    shutil.copy2(ORNEK_KAYNAK / d, hedef / d)
                hata = klasoru_ac(hedef)
                if hata:
                    st.error(hata)
                else:
                    st.rerun()
    st.stop()


# --------------------------------------------------------------------------- #
# Sohbet
# --------------------------------------------------------------------------- #
def islem_listesi(tur: Tur) -> None:
    gorunen = [x for x in tur.olaylar if x["basarili"] and not x["sonuc"].startswith("ONAY")]
    if len(gorunen) < 2:  # tek işlem zaten cevapta anlatılıyor
        return
    with st.expander(f"Ayrıntılar ({len(gorunen)} işlem)", icon=":material/list_alt:"):
        for x in gorunen:
            ilk = x["sonuc"].splitlines()[0] if x["sonuc"] else ""
            st.markdown(f"{IKONLAR['✅']} **{ETIKETLER.get(x['arac'], 'İşlem')}** — {sadelestir(ilk[:300])}")


def calistir_ve_goster(eylem: str, mesaj: str = "") -> None:
    """Kullanıcı eylemini (mesaj / onay / vazgeç) işler; ilerlemeyi canlı gösterir."""
    if eylem == "mesaj":
        with st.chat_message("user", avatar=":material/person:"):
            st.markdown(mesaj)
    with st.chat_message("assistant", avatar=":material/table_chart:"):
        durum = st.status("Çalışıyorum…", expanded=True)
        plan_adimi = {"var": False}

        def ilerleme(olay: dict) -> None:
            if olay["tur"] == "adim":
                kaydet()  # iş sürerken sayfa yenilenir ya da kapanırsa tamamlanan adımlar kayıtta kalsın
                plan_adimi["var"] = True
                durum.update(label=f"Adım {olay['no']}/{olay['toplam']}: {olay['baslik']}…")
                durum.write(f"**Adım {olay['no']}/{olay['toplam']}:** {olay['baslik']}")
                plan_ciz()
            elif olay["tur"] == "basladi":
                if not plan_adimi["var"]:
                    durum.update(label=f"{SURUYOR.get(olay['arac'], 'Çalışıyorum')}…")
            elif olay["basarili"] and not olay["sonuc"].startswith("ONAY"):
                durum.write(f"{IKONLAR['✅']} {ETIKETLER.get(olay['arac'], 'İşlem')}")

        baslangic = datetime.now()
        try:
            if eylem == "onayla":
                o.onayla(ilerleme)
            elif eylem == "vazgec":
                o.vazgec()
            else:
                o.mesaj(mesaj, ilerleme)
        except Exception:  # noqa: BLE001 - teknik hata metni kullanıcıya gösterilmez, sunucu kaydına yazılır
            import traceback
            traceback.print_exc()
            o.turlar.append(Tur(kullanici=mesaj, yanit="⚠️ Yapay zekâya ulaşılamadı ya da beklenmeyen bir sorun "
                                                       "oldu. Ollama'nın açık olduğundan emin olup tekrar deneyin. "
                                                       "Kaydedilen değişiklikler dosyada duruyor."))
        sure = (datetime.now() - baslangic).seconds
        durum.update(label=f"Bitti ({sure} sn)", state="complete", expanded=False)


EXCELDE_AC = "\0excelde_ac"  # sohbete gönderilmez: dosyayı Excel'de açar
ANA_EYLEMLER = {"Yazıdakilerin hepsini uygula", "Kalan maddeleri uygula", "Excel'de aç"}  # vurgulu düğme


def hizli_eylemler() -> list[tuple[str, str, str]]:
    """O anki duruma göre önerilen tek tıklık istekler: (düğme yazısı, gönderilecek mesaj, ikon)."""
    plan = o.plan
    if o.bekleyen:
        return []
    ac = [("Excel'de aç", EXCELDE_AC, "open_in_new")] if c.islem_kaydi and o.acilacak_dosya() and not o.yazilamayan else []
    if plan is not None and plan.onaylandi and any(a.durum != "tamam" for a in plan.adimlar):
        return [("Kalan maddeleri uygula", "Yazıdaki kalan maddeleri uygula", "play_arrow"),
                ("Neler yapıldı?", "Yazıda ne isteniyordu, sen ne yaptın?", "checklist"), *ac]
    if plan is not None and plan.onaylandi and plan.bitti:
        icmal = next((s for s in c.sayfalar if "icmal" in s.replace("İ", "i").lower()), None)
        return [*ac, ("Neler yapıldı?", "Yazıda ne isteniyordu, sen ne yaptın?", "checklist"),
                *([("İcmali göster", f"{icmal} sayfasındaki toplamları söyle", "table_chart")] if icmal else [])]
    dosyalar = o.klasor_dosyalari()
    belge_var = any(b.metin.strip() for b in c.belgeler.values()) or any(not klasor.tablo_mu(d) for d in dosyalar)
    tablo_var = bool(c.sayfalar) or any(klasor.tablo_mu(d) for d in dosyalar)
    eylemler = []
    if belge_var:
        eylemler += [("Yazıyı özetle", "Yazıyı özetle, bizden ne isteniyor?", "description"),
                     ("Yazıdakilerin hepsini uygula", "Yazıda istenenlerin hepsini yap", "play_arrow")]
    if tablo_var:
        eylemler += [("Mükerrer kayıt var mı?", "Mükerrer kayıt var mı? Varsa sil.", "search"),
                     ("Proje bazında icmal", "Proje ve gider türü bazında KDV hariç icmal hazırla", "table_chart")]
    return [*ac, *eylemler][:4]


def karsilama_metni() -> str:
    dosyalar = o.klasor_dosyalari()
    if not dosyalar:
        return (f"**{o.klasor.name}** klasöründe henüz Excel veya yazı dosyası yok. Dosyaları bu klasöre koyun ya da "
                "sol menüden başka bir klasör seçin.")
    tablolar = [d.name for d in dosyalar if klasor.tablo_mu(d)]
    belgeler = [d.name for d in dosyalar if not klasor.tablo_mu(d)]
    parcalar = [f"Merhaba! **{o.klasor.name}** klasöründe çalışıyorum."]
    if tablolar:
        parcalar.append("📊 Excel: " + ", ".join(tablolar))
    if belgeler:
        parcalar.append("📄 Yazılar: " + ", ".join(belgeler))
    ornek = Path(tablolar[0]).stem if tablolar else "dosya"
    parcalar.append(f"Ne yapmamı istediğinizi yazın; dosyanın adını anmanız yeterli (ör. *\"{ornek} dosyasındaki "
                    "mükerrer kayıtları sil\"*). Değişiklikleri onayınızdan sonra doğrudan dosyaya kaydederim; "
                    "**Geri al** ile önceki haline dönebilirsiniz.")
    return "\n\n".join(parcalar)


plan = o.plan
sohbet = st.container(height=540, border=True, key="sohbet")
with sohbet:
    if not o.turlar:
        with st.chat_message("assistant", avatar=":material/table_chart:"):
            st.markdown(ikonla(karsilama_metni()))
    for tur in o.turlar:
        if tur.kullanici:
            with st.chat_message("user", avatar=":material/person:"):
                st.markdown(tur.kullanici)
        with st.chat_message("assistant", avatar=":material/table_chart:"):
            ara_adim = not tur.kullanici and tur is not o.turlar[-1]
            st.markdown(sadelestir(temizle(tur.yanit) or tur.yanit, plan_adimi=ara_adim))
            notu = getattr(tur, "dosya_notu", "")
            if notu and not (ara_adim and notu.startswith("💾") and "⚠" not in notu):  # her adımda "kaydedildi" yinelenmesin
                st.caption(ikonla(tur.dosya_notu))
            islem_listesi(tur)

# Onay kartı (sohbet kaydırılsa da hep görünür) ya da hızlı eylemler
eylem_alani = st.empty()
with eylem_alani.container():
    if o.bekleyen:
        st.markdown(f"<div class='onay-karti' role='status'>{ikon('pending_actions')}<div><b>Onayınız bekleniyor</b>"
                    "<span>Yapılacaklar yukarıdaki mesajda. Siz onaylamadan dosyada hiçbir şey değişmez.</span></div>"
                    "</div>", unsafe_allow_html=True)
        b1, b2 = st.columns([2, 1])
        if b1.button("Onayla", type="primary", icon=":material/check:", width="stretch", key=f"onay_{len(o.turlar)}"):
            ss.bekleyen_eylem = "onayla"
        if b2.button("Vazgeç", icon=":material/close:", width="stretch", key=f"vazgec_{len(o.turlar)}"):
            ss.bekleyen_eylem = "vazgec"
    else:
        eylemler = hizli_eylemler()
        if eylemler:
            vurgulu = next((e for e, *_ in eylemler if e in ANA_EYLEMLER), None)  # aynı anda tek vurgulu düğme
            for kolon, (etiket, mesaj_, simge) in zip(st.columns(len(eylemler)), eylemler):
                if kolon.button(etiket, width="stretch", icon=f":material/{simge}:",
                                key=f"hizli_{etiket}_{len(o.turlar)}",
                                type="primary" if etiket == vurgulu else "secondary"):
                    if mesaj_ != EXCELDE_AC:
                        ss.bekleyen_mesaj = mesaj_
                    elif klasor.programda_ac(o.klasor / o.acilacak_dosya()):
                        st.toast(f"{o.acilacak_dosya()} açılıyor. Yeni bir değişiklik istemeden önce Excel'de kapatın.",
                                 icon=":material/open_in_new:")
                    else:
                        st.toast("Dosya açılamadı; klasörden kendiniz açabilirsiniz.", icon=":material/error:")

def geri_al(hepsi: bool = False) -> None:
    o.geri_al_turu(kullanici="Hepsini geri al" if hepsi else "Geri al", hepsi=hepsi)
    kaydet()
    st.rerun()


def durdur() -> None:
    o.durduruldu()
    kaydet()


yazi, dugme_alani = st.columns([5, 1.3], vertical_alignment="bottom")
with yazi:
    girdi = st.chat_input("Ne yapmamı istersiniz?", key="yazi_kutusu",
                          disabled=not calisiyor)
is_basliyor = bool(girdi or ss.bekleyen_mesaj or ss.bekleyen_eylem)
with dugme_alani:  # iş sürerken "Durdur", diğer zamanlarda "Geri al"
    islemler = c.geri_alinacaklar()
    if is_basliyor:
        # on_click: tıklama süren işi keser; bir sonraki çizimde düğme olmayacağı için sonucu geri çağrı işler
        st.button("Durdur", width="stretch", icon=":material/stop_circle:", key="durdur", on_click=durdur,
                  help="Süren adım bitince durur; o ana kadar yapılanlar dosyada kalır.")
    elif len(islemler) > 1:  # iş listesi tek onayla yapıldı: hepsi birden de geri alınabilir
        with st.popover("Geri al", icon=":material/undo:", width="stretch", disabled=bool(o.bekleyen)):
            st.markdown("**Ne geri alınsın?** Excel dosyası da o haline döner.")
            if st.button(f"Hepsini geri al ({len(islemler)} işlem)", type="primary", width="stretch",
                         icon=":material/restart_alt:", key="geri_hepsi",
                         help="Son onayınızla yapılan bütün işlemler geri alınır."):
                geri_al(hepsi=True)
            if st.button(f"Yalnızca sonuncu: {islemler[-1]}", width="stretch", icon=":material/undo:", key="geri_son"):
                geri_al()
    elif st.button("Geri al", width="stretch", icon=":material/undo:", key="geri_tek",
                   disabled=not c.gecmis or bool(o.bekleyen),
                   help="Son işlemi geri alır; Excel dosyası da önceki haline döner."):
        geri_al()

mesaj = (girdi or "").strip() if girdi else (ss.bekleyen_mesaj or "")
eylem = ss.bekleyen_eylem
if eylem or mesaj:
    ss.bekleyen_mesaj = ss.bekleyen_eylem = None
    eylem_alani.empty()  # işlem sürerken eski düğmelere tekrar basılamasın
    with sohbet:
        calistir_ve_goster(eylem or "mesaj", mesaj)
    kaydet()
    st.rerun()


# --------------------------------------------------------------------------- #
# Bağlı dosyalar: kaynak Excel'de kaydedilince özet dosya da güncellenir
# --------------------------------------------------------------------------- #
@st.fragment(run_every=3)
def baglantilari_izle() -> None:
    notlar = o.baglantilari_yokla()
    if notlar:
        ss.bildirim = notlar
        kaydet()
        st.rerun()


for n in ss.pop("bildirim", []):
    st.toast(ikonla(n))
if c.baglantilar:
    baglantilari_izle()
