"""Muhasebe Asistanı - yerel sohbet arayüzü.

Çalıştırma:  streamlit run app.py
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

from muhasebe import config, kayit, okuyucu
from muhasebe.agent import Tur, baglanti_kontrol
from muhasebe.agent import _temizle as temizle
from muhasebe.gorunum import oran_gosterimi, oran_mi, turkce_sayi
from muhasebe.oturum import Oturum
from muhasebe.tools import ETIKETLER
from muhasebe.yardimci import AracHatasi

st.set_page_config(page_title="Muhasebe Asistanı", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")
ss = st.session_state

# Görünüm: sade kartlar, Türkçe yükleyici yazıları, tablo araç çubuğu gizli
st.markdown("""
<style>
.block-container {padding-top: 1.2rem; padding-bottom: 0.5rem; max-width: 100%;}
[data-testid="stChatMessage"] p, [data-testid="stChatMessage"] li {font-size: 0.98rem; line-height: 1.5;}
.kucuk-not {color: #6b7280; font-size: 0.85rem;}
.dosya-satiri {font-size: 0.92rem; margin: 0.15rem 0;}
.baslik {font-size: 1.6rem; font-weight: 700; margin: 0;}
.alt-baslik {color: #6b7280; font-size: 0.9rem; margin-top: -0.2rem;}
.rozet {display: inline-block; padding: 0.15rem 0.6rem; border-radius: 999px; font-size: 0.8rem;
        margin: 0.1rem 0.15rem; border: 1px solid #e5e7eb; background: #f9fafb; color: #374151;}
.rozet.yesil {background: #ecfdf5; border-color: #a7f3d0; color: #065f46;}
.rozet.kirmizi {background: #fef2f2; border-color: #fecaca; color: #991b1b;}
.kart {border: 1px solid #e5e7eb; border-radius: 12px; padding: 1rem 1.1rem; background: #ffffff; height: 100%;}
.kart h4 {margin: 0 0 0.3rem 0; font-size: 1.02rem;}
.kart p {margin: 0; color: #4b5563; font-size: 0.9rem;}
.onay-karti {border: 2px solid #f59e0b; background: #fffbeb; border-radius: 12px; padding: 0.6rem 0.9rem;
             margin: 0.4rem 0; font-weight: 600; color: #92400e;}
[data-testid="stElementToolbar"] {display: none !important;}
[data-testid="stFileUploaderDropzoneInstructions"] > div > span,
[data-testid="stFileUploaderDropzoneInstructions"] > div > small {display: none;}
[data-testid="stFileUploaderDropzoneInstructions"] > div::before {content: "Dosyaları buraya sürükleyin";
  font-size: 0.9rem;}
[data-testid="stFileUploaderDropzoneInstructions"] > div::after {content: "Excel, Word, PDF, CSV, görsel · en fazla 200 MB";
  display: block; font-size: 0.75rem; color: #6b7280;}
[data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"] [data-testid="stMarkdownContainer"]
  {display: none;}
[data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]::after {content: "Dosya seç";
  font-size: 0.9rem; white-space: nowrap;}
section[data-testid="stSidebar"] {width: 260px !important; min-width: 260px !important;}
</style>
""", unsafe_allow_html=True)

# Araç çalışırken durum satırında gösterilecek ifade
SURUYOR = {
    "rapor_olustur": "Tablo hazırlanıyor", "sorgula": "Veriye bakılıyor", "sayfa_onizle": "Tablo inceleniyor",
    "deger_dagilimi": "Değerler inceleniyor", "belge_oku": "Belge okunuyor", "sayfalari_birlestir":
    "Sayfalar eşleştiriliyor", "alt_alta_birlestir": "Sayfalar birleştiriliyor", "filtrele": "Süzülüyor",
    "toplam_satiri": "Toplam satırı ekleniyor", "ozel_islem": "Özel işlem yapılıyor",
    "mukerrer_sil": "Mükerrer kayıtlar aranıyor", "satirlari_tasi": "Satırlar hazırlanıyor",
    "oransal_dagit": "Dağıtım hesaplanıyor", "icmal_olustur": "İcmal hazırlanıyor",
    "tevkifat_hesapla": "Tevkifat hesaplanıyor", "hakedis_hesapla": "Hakediş hesaplanıyor",
    "tablo_karsilastir": "Tablolar karşılaştırılıyor", "donem_karsilastir": "Dönemler karşılaştırılıyor",
}
ORNEK_KLASOR = config.PROJE_KOKU / "ornek_veriler" / "test_paketi" / "1_bakanlik_yazisi"
ORNEK_DOSYALAR = ["giderler_2026.xlsx", "bakanlik_yazisi.pdf"]


# --------------------------------------------------------------------------- #
# Durum: oturum + bilgisayara kayıt (sayfa yenilenince geri yüklenir)
# --------------------------------------------------------------------------- #
def _bos_durum() -> None:
    ss.oturum = Oturum()
    ss.yuklenen = {}      # dosya kimliği -> (durum, mesaj)
    ss.dosya_adlari = []  # indirme adı için
    ss.secili_sayfa = None
    ss.son_degisen = set()
    ss.onceki_tablolar = {}
    ss.son_kayit = None


def sifirla() -> None:
    kayit.sil()
    _bos_durum()
    ss.yukleyici_anahtari = ss.get("yukleyici_anahtari", 0) + 1
    ss.bekleyen_mesaj = ss.bekleyen_eylem = None


def kaydet() -> None:
    zaman = kayit.kaydet(ss.oturum, {"yuklenen": ss.yuklenen, "dosya_adlari": ss.dosya_adlari,
                                     "secili_sayfa": ss.secili_sayfa, "son_degisen": sorted(ss.son_degisen),
                                     "gorunum": ss.get("gorunum", "Yan yana")})
    if zaman:
        ss.son_kayit = zaman


if "oturum" not in ss:
    _bos_durum()
    ss.yukleyici_anahtari = 0
    ss.bekleyen_mesaj = ss.bekleyen_eylem = None
    geri = kayit.yukle()
    if geri is not None:
        oturum, ek, zaman = geri
        oturum.c.plan_esitle()  # geri alınmış maddeler iş listesinde 'tamam' görünmesin
        ss.oturum = oturum
        ss.yuklenen = ek.get("yuklenen", {})
        ss.dosya_adlari = ek.get("dosya_adlari", [])
        ss.secili_sayfa = ek.get("secili_sayfa")
        ss.gorunum = ek.get("gorunum", "Yan yana")
        ss.son_degisen = set(ek.get("son_degisen", []))
        ss.son_kayit = zaman
        if oturum.c.sayfalar or oturum.c.belgeler or oturum.turlar:
            st.toast(f"Kaldığınız yerden devam ediyorsunuz ({zaman:%d.%m.%Y %H:%M} kaydı).", icon="💾")

o: Oturum = ss.oturum
c = o.c
DOSYA_TURLERI = [u.lstrip(".") for u in okuyucu.DESTEKLENEN]


def dosya_ekle(ad: str, veri: bytes, boyut: int | None = None) -> tuple[str, str]:
    """Dosyayı ekler. (durum, mesaj) döner; aynı dosya iki kez eklenmez."""
    kimlik = f"{ad}:{boyut if boyut is not None else len(veri)}"
    if kimlik in ss.yuklenen:
        return ss.yuklenen[kimlik]
    try:
        sonuc = ("ok", o.dosya_ekle(ad, veri))
        ss.dosya_adlari.append(ad)
        if ss.secili_sayfa is None and o.c.sayfalar:
            ss.secili_sayfa = o.c.aktif
    except AracHatasi as e:
        sonuc = ("hata", f"{ad}: {e}")
    except Exception:  # noqa: BLE001 - bozuk dosya vb.
        sonuc = ("hata", f"{ad}: dosya açılamadı. Dosyanın bozuk olmadığından emin olun.")
    ss.yuklenen[kimlik] = sonuc
    return sonuc


def yuklenenleri_isle(dosyalar) -> bool:
    eklendi = False
    if dosyalar:
        with st.spinner("Dosyalar okunuyor…"):
            for d in dosyalar:
                once = len(ss.yuklenen)
                dosya_ekle(d.name, d.getvalue(), d.size)
                eklendi = eklendi or len(ss.yuklenen) > once
    if eklendi:
        kaydet()
    return eklendi


def belge_simgesi(tur: str) -> str:
    return {"pdf": "📕", "word": "📘", "gorsel": "🖼️"}.get(tur, "📄")


@st.cache_data(ttl=20, show_spinner=False)
def model_durumu() -> tuple[bool, bool]:
    calisiyor, modeller = baglanti_kontrol()
    return calisiyor, any(m.split(":")[0] == config.MODEL.split(":")[0] and
                          (":" not in config.MODEL or m == config.MODEL) for m in modeller)


# --------------------------------------------------------------------------- #
# Kenar çubuğu: dosyalar
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.markdown("### 📁 Dosyalar")
    yuklenenler = st.file_uploader(
        "Excel dosyanızı ve gelen yazıyı ekleyin", type=DOSYA_TURLERI, accept_multiple_files=True,
        key=f"yukleyici_{ss.yukleyici_anahtari}",
        help="Excel'in tüm sayfaları çalışma kitabına eklenir. Word/PDF yazılar ve görseller (fotoğraf, taranmış "
             "belge) asistanın okuyacağı belgeler olur. Sohbet kutusundaki ataşla da ekleyebilirsiniz.")
    yuklenenleri_isle(yuklenenler)
    # Liste sabit bir yer tutucuda: "Yeni iş başlat" sonrası eski adlar bir an bile kalmasın
    liste_alani = st.empty()
    satirlar_html = [f"<div class='kucuk-not'>⚠️ {m}</div>" for d, m in ss.yuklenen.values() if d == "hata"]
    if c.sayfalar:
        satirlar_html.append("<b>Tablolar</b>")
        satirlar_html += [f"<div class='dosya-satiri'>📄 {ad} <span class='kucuk-not'>· {len(df)} satır</span></div>"
                          for ad, df in c.sayfalar.items()]
    if c.belgeler:
        satirlar_html.append("<br><b>Yazılar / belgeler</b>")
        satirlar_html += [f"<div class='dosya-satiri'>{belge_simgesi(b.tur)} {b.ad}"
                          + ("" if b.metin.strip() else " <span class='kucuk-not'>· yazı okunamadı</span>") + "</div>"
                          for b in c.belgeler.values()]
    if satirlar_html:
        liste_alani.markdown("\n".join(satirlar_html), unsafe_allow_html=True)
    else:
        liste_alani.empty()

    st.divider()
    if st.button("🧹 Yeni iş başlat", width="stretch",
                 help="Tüm dosyaları, sohbeti ve değişiklikleri temizler; kayıtlı çalışma da silinir."):
        sifirla()
        st.rerun()
    with st.expander("❓ Nasıl kullanılır?"):
        st.markdown(
            "1. **Excel** dosyanızı ve gelen **yazıyı** (PDF/Word, fotoğraf) ekleyin.\n"
            "2. Ne istediğinizi kendi cümlelerinizle yazın ya da hazır düğmelere basın.\n"
            "3. Silme, taşıma, dağıtım gibi işlemlerden önce ne değişeceği gösterilir; **Onayla** ya da "
            "**Vazgeç** deyin.\n"
            "4. Sonucu sağda kontrol edin; değişen hücreler sarı görünür. **↩ Geri al** bir önceki hale döner.\n"
            "5. **⬇ Excel olarak indir**: formüller ve başlıklar korunur, yapılanlar 'İşlem Kaydı' sayfasına "
            "yazılır.\n\n"
            "Çalışmanız bu bilgisayara otomatik kaydedilir; sayfayı yenileseniz de kaldığınız yerden devam "
            "edersiniz.")
    _servis, _yuklu = model_durumu()
    _model_durum = "hazır" if _servis and _yuklu else ("yüklü değil" if _servis else "servis kapalı")
    st.caption(f"{'🟢' if _servis and _yuklu else '🔴'} Yapay zekâ modeli: **{config.MODEL}** · {_model_durum}",
               help="Bu bilgisayarda çalışan yerel model. Değiştirmek için MUHASEBE_MODEL ayarını verip "
                    "uygulamayı yeniden başlatın (README → Ayarlar).")


# --------------------------------------------------------------------------- #
# Yardımcı gösterimler
# --------------------------------------------------------------------------- #
def islem_listesi(tur: Tur) -> None:
    gorunen = [x for x in tur.olaylar if x["basarili"] and not x["sonuc"].startswith("ONAY")]
    if not gorunen:
        return
    with st.expander(f"🔧 Ayrıntılar ({len(gorunen)} işlem)"):
        for x in gorunen:
            ilk = x["sonuc"].splitlines()[0] if x["sonuc"] else ""
            st.markdown(f"✅ **{ETIKETLER.get(x['arac'], 'İşlem')}** — {ilk[:300]}")


def ekleri_goster(ekler: list[str]) -> None:
    gorseller = [c.belgeler[a] for a in ekler if a in c.belgeler and c.belgeler[a].gorsel]
    digerleri = [a for a in ekler if a not in {g.ad for g in gorseller}]
    for sutun, g in zip(st.columns(max(1, min(len(gorseller), 3))), gorseller):
        sutun.image(g.gorsel, caption=g.ad, width="stretch")
    if digerleri:
        st.markdown("<span class='kucuk-not'>📎 " + " · ".join(digerleri) + "</span>", unsafe_allow_html=True)


def calistir_ve_goster(eylem: str, mesaj: str = "", dosyalar: list | None = None) -> None:
    """Kullanıcı eylemini (mesaj / onay / vazgeç) işler; ilerlemeyi canlı gösterir."""
    ss.onceki_tablolar = {k: v for k, v in c.sayfalar.items()}
    once = c.anlik()
    dosyalar = dosyalar or []
    ekler, ek_notlari = [], []
    if eylem == "mesaj":
        with st.chat_message("user", avatar="🧑‍💼"):
            if dosyalar:
                with st.spinner("Dosyalar okunuyor…"):
                    for d in dosyalar:
                        durum, not_ = dosya_ekle(d.name, d.getvalue(), d.size)
                        ek_notlari.append(("✅" if durum == "ok" else "⚠️") + " " + not_)
                        if durum == "ok":
                            ekler.append(d.name)
                ekleri_goster(ekler)
            if mesaj:
                st.markdown(mesaj)
        if not mesaj:
            yanit = ("Dosyaları ekledim:\n" if ekler else "Dosya eklenemedi:\n") + "\n".join(
                f"- {n}" for n in ek_notlari) + ("\n\nNe yapmamı istersiniz?" if ekler else "")
            o.turlar.append(Tur(kullanici="", yanit=yanit, ekler=ekler))
            ss.son_degisen = set(c.degisenler(once))
            return
    with st.chat_message("assistant", avatar="📊"):
        durum = st.status("Çalışıyorum…", expanded=True)
        plan_adimi = {"var": False}

        def ilerleme(olay: dict) -> None:
            if olay["tur"] == "adim":
                plan_adimi["var"] = True
                durum.update(label=f"Adım {olay['no']}/{olay['toplam']}: {olay['baslik']}…")
                durum.write(f"**Adım {olay['no']}/{olay['toplam']}:** {olay['baslik']}")
            elif olay["tur"] == "basladi":
                if not plan_adimi["var"]:
                    durum.update(label=f"{SURUYOR.get(olay['arac'], 'Çalışıyorum')}…")
            elif olay["basarili"] and not olay["sonuc"].startswith("ONAY"):
                durum.write(f"✅ {ETIKETLER.get(olay['arac'], 'İşlem')}")

        baslangic = datetime.now()
        try:
            if eylem == "onayla":
                tur = o.onayla(ilerleme)
            elif eylem == "vazgec":
                tur = o.vazgec()
            else:
                metin = mesaj
                if ekler:
                    metin += f"\n\n(Bu mesajla eklenen dosyalar: {', '.join(ekler)}.)"
                tur = o.mesaj(metin, ilerleme)
                tur.kullanici = mesaj
                tur.ekler = ekler
        except Exception:  # noqa: BLE001 - teknik hata metni kullanıcıya gösterilmez, sunucu kaydına yazılır
            import traceback
            traceback.print_exc()
            tur = Tur(kullanici=mesaj, yanit="⚠️ Yapay zekâya ulaşılamadı ya da beklenmeyen bir sorun oldu. "
                                             "Ollama'nın açık olduğundan emin olup tekrar deneyin. Yapılan "
                                             "işlemler sağdaki tabloda duruyor.")
            o.turlar.append(tur)
        sure = (datetime.now() - baslangic).seconds
        durum.update(label=f"Bitti ({sure} sn)", state="complete", expanded=False)
    if eylem == "mesaj" and ek_notlari and any(n.startswith("⚠️") for n in ek_notlari):
        tur.yanit = "\n".join(ek_notlari) + "\n\n" + tur.yanit
    ss.son_degisen = set(c.degisenler(once))
    if c.aktif in c.sayfalar and ss.son_degisen:
        ss.secili_sayfa = c.aktif if c.aktif in ss.son_degisen else sorted(ss.son_degisen)[0]


def tablo_goster(ad: str, yukseklik: int = 400, arama: str = "") -> None:
    df = c.cikti(ad)
    if arama.strip():
        from muhasebe.yardimci import tr_kucuk
        aranan = tr_kucuk(arama.strip())
        uyan = df.astype(str).apply(lambda s: s.map(tr_kucuk).str.contains(aranan, regex=False)).any(axis=1)
        df = df[uyan]
    toplam_var = c.toplam_satiri(ad) is not None
    goster = df.copy()
    for s in goster.columns:
        if pd.api.types.is_datetime64_any_dtype(goster[s]):
            goster[s] = goster[s].dt.strftime("%d.%m.%Y").fillna("")
    onceki = ss.onceki_tablolar.get(ad)
    renk = None
    if len(goster) <= 3000:
        sayisal = [s for s in goster.columns if pd.api.types.is_float_dtype(goster[s])]
        oran = [s for s in sayisal if oran_mi(goster, s)]
        sag_yasli = [s for s in goster.columns if pd.api.types.is_numeric_dtype(goster[s])]
        # Boş hücreler ekranda "None" yazmasın: gösterim tablosunda boş metin olur
        goster = goster.astype(object).where(goster.notna(), "")
        stil = goster.style.format(subset=[s for s in sayisal if s not in oran], formatter=turkce_sayi)
        if oran:
            stil = stil.format(subset=oran, formatter=oran_gosterimi)
        stil = stil.format(na_rep="", formatter=_bos_degil, subset=[s for s in goster.columns if s not in sayisal])
        if sag_yasli:
            stil = stil.set_properties(subset=sag_yasli, **{"text-align": "right"})
        renk = None if arama.strip() else _degisen_hucreler(onceki, c.sayfalar[ad], ad in ss.son_degisen)
        if renk is not None:
            stil = stil.apply(lambda _: renk.reindex(index=goster.index, columns=goster.columns, fill_value=""),
                              axis=None)
        if toplam_var:
            son = len(goster) - 1
            stil = stil.apply(lambda r: ["font-weight: bold; background-color: #f2f2f2"] * len(r)
                              if r.name == son else [""] * len(r), axis=1)
        st.dataframe(stil, width="stretch", height=yukseklik, hide_index=True)
    else:
        st.dataframe(goster.astype(object).where(goster.notna(), ""), width="stretch", height=yukseklik,
                     hide_index=True)
    not_ = (f"Aramaya uyan {len(df)} satır" if arama.strip() else f"{len(c.sayfalar[ad])} satır") + \
        f" × {len(df.columns)} sütun"
    if toplam_var:
        not_ += " · en alttaki toplam satırı otomatik hesaplanır"
    if renk is not None:
        not_ += " · 🟨 son işlemde değişen hücreler"
    st.caption(not_)


def _bos_degil(v):
    """Boş hücre (None, NaN, NA) ekranda boş görünsün; 'None' yazmasın."""
    try:
        if v is None or pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return v


def _degisen_hucreler(onceki: pd.DataFrame | None, simdi: pd.DataFrame, degisti: bool) -> pd.DataFrame | None:
    """Son işlemde değişen hücreler sarı; yeni eklenen sütunlar da sarı."""
    if not degisti or onceki is None or len(simdi) > 3000:
        return None
    renk = pd.DataFrame("", index=simdi.index, columns=simdi.columns)
    sari = "background-color: #fff2cc"
    for s in simdi.columns:
        if s not in onceki.columns:
            renk[s] = sari
        elif len(onceki) == len(simdi):
            a, b = onceki[s].reset_index(drop=True), simdi[s].reset_index(drop=True)
            farkli = ~((a == b) | (a.isna() & b.isna()))
            renk.loc[farkli.values, s] = sari
    return renk


def hizli_eylemler() -> list[tuple[str, str]]:
    """O anki duruma göre önerilen tek tıklık istekler: (düğme yazısı, gönderilecek mesaj)."""
    plan = o.plan
    if o.bekleyen:
        return []
    belge_var = any(b.metin.strip() for b in c.belgeler.values())
    if plan is not None and plan.onaylandi and any(a.durum != "tamam" for a in plan.adimlar):
        return [("▶️ Kalan maddeleri uygula", "Yazıdaki kalan maddeleri uygula"),
                ("❓ Neler yapıldı?", "Yazıda ne isteniyordu, sen ne yaptın?")]
    if plan is not None and plan.onaylandi and plan.bitti:
        return [("❓ Neler yapıldı?", "Yazıda ne isteniyordu, sen ne yaptın?"),
                ("📊 İcmali göster", "İcmal sayfasındaki proje toplamlarını söyle")]
    eylemler = []
    if belge_var:
        eylemler += [("📄 Yazıyı özetle", "Yazıyı özetle, bizden ne isteniyor?"),
                     ("▶️ Yazıdakilerin hepsini uygula", "Yazıda istenenlerin hepsini yap")]
    if c.sayfalar:
        eylemler += [("🔍 Mükerrer kayıt var mı?", "Mükerrer kayıt var mı? Varsa sil."),
                     ("📊 Proje bazında icmal", "Proje ve gider türü bazında KDV hariç icmal hazırla")]
    return eylemler[:4]


# --------------------------------------------------------------------------- #
# Üst çubuk: başlık + görünüm seçimi
# --------------------------------------------------------------------------- #
GORUNUMLER = {"Yan yana": "↔️ Yan yana", "Alt alta": "↕️ Alt alta", "Sohbet": "💬 Sohbet", "Tablo": "📊 Tablo"}
calisiyor, model_var = model_durumu()
calisma_var = bool(c.sayfalar or c.belgeler or o.turlar)
ust_sol, ust_sag = st.columns([5, 4], vertical_alignment="center")
with ust_sol:
    st.markdown("<p class='baslik'>📊 Muhasebe Asistanı</p><p class='alt-baslik'>Excel'inizi ve gelen yazıyı "
                "ekleyin, ne istediğinizi yazın; asistan hesaplasın, siz onaylayın.</p>", unsafe_allow_html=True)
with ust_sag:
    if calisma_var:
        secilen = st.segmented_control("Görünüm", list(GORUNUMLER), default=ss.get("gorunum", "Yan yana"),
                                       format_func=GORUNUMLER.get, label_visibility="collapsed",
                                       key="gorunum_secici", help="Ekran düzeni: sohbet ve tablo yan yana, alt alta "
                                                                  "ya da yalnız birini geniş göster.")
        if secilen and secilen != ss.get("gorunum"):
            ss.gorunum = secilen
            kaydet()
if not calisiyor:
    st.error("Yapay zekâ servisi (Ollama) çalışmıyor; sohbet şu an kullanılamaz. Başlat menüsünden Ollama'yı açın.")
elif not model_var:
    st.warning(f"'{config.MODEL}' yapay zekâ modeli bu bilgisayarda yüklü değil. Bilgi İşlem'e bildirin.")

# --------------------------------------------------------------------------- #
# Karşılama (henüz dosya yok)
# --------------------------------------------------------------------------- #
if not calisma_var:
    st.write("")
    k1, k2, k3 = st.columns(3)
    for kolon, (baslik, metin) in zip((k1, k2, k3), [
        ("1️⃣ Dosyaları ekleyin", "Excel listeniz ve bakanlıktan gelen yazı (PDF, Word ya da fotoğrafı)."),
        ("2️⃣ Ne istediğinizi yazın", "\"Yazıda istenenlerin hepsini yap\" gibi; asistan maddeleri çıkarıp "
                                    "sırayla uygular."),
        ("3️⃣ Kontrol edip indirin", "Değişiklikler sarı görünür. Excel'iniz formülleri ve başlıklarıyla "
                                    "korunarak indirilir."),
    ]):
        kolon.markdown(f"<div class='kart'><h4>{baslik}</h4><p>{metin}</p></div>", unsafe_allow_html=True)
    st.write("")
    orta = st.columns([1, 2, 1])[1]
    with orta:
        ilk = st.file_uploader("Dosyalarınızı buraya bırakın", type=DOSYA_TURLERI, accept_multiple_files=True,
                               key=f"ana_yukleyici_{ss.yukleyici_anahtari}")
        if yuklenenleri_isle(ilk):
            st.rerun()
        if all((ORNEK_KLASOR / d).exists() for d in ORNEK_DOSYALAR):
            if st.button("🧪 Örnek dosyalarla dene", width="stretch",
                         help="Hayali bir gider listesi ve bakanlık yazısı yüklenir."):
                for d in ORNEK_DOSYALAR:
                    dosya_ekle(d, (ORNEK_KLASOR / d).read_bytes())
                kaydet()
                st.rerun()
    girdi = st.chat_input("Ya da dosyayı 📎 ile ekleyip ne yapmamı istediğinizi yazın",
                          accept_file="multiple", file_type=DOSYA_TURLERI, disabled=not calisiyor)
    if girdi:
        with st.container():
            calistir_ve_goster("mesaj", (girdi.text or "").strip(), list(girdi.files or []))
        kaydet()
        st.rerun()
    st.stop()


# --------------------------------------------------------------------------- #
# Çalışma ekranı bölümleri
# --------------------------------------------------------------------------- #
def sohbet_bolumu(yukseklik: int) -> None:
    plan = o.plan
    if plan is not None and plan.onaylandi:
        tamam = sum(a.durum == "tamam" for a in plan.adimlar)
        st.progress(tamam / max(len(plan.adimlar), 1),
                    text=f"📋 İş listesi: **{tamam}/{len(plan.adimlar)}** madde tamamlandı"
                         + (f" · son tarih **{plan.son_tarih}**" if plan.son_tarih else ""))
    sohbet = st.container(height=yukseklik, border=True)
    with sohbet:
        if not o.turlar:
            with st.chat_message("assistant", avatar="📊"):
                st.markdown("Merhaba! Dosyalarınızı inceledim. Aşağıdaki hazır düğmelerden birine basabilir ya da "
                            "ne yapmamı istediğinizi kendi cümlelerinizle yazabilirsiniz.")
        for tur in o.turlar:
            if tur.kullanici or tur.ekler:
                with st.chat_message("user", avatar="🧑‍💼"):
                    ekleri_goster(tur.ekler)
                    if tur.kullanici:
                        st.markdown(tur.kullanici)
            with st.chat_message("assistant", avatar="📊"):
                st.markdown(temizle(tur.yanit) or tur.yanit)
                islem_listesi(tur)

    # Onay kartı (sohbet kaydırılsa da hep görünür) ya da hızlı eylemler
    eylem_alani = st.empty()
    with eylem_alani.container():
        if o.bekleyen:
            st.markdown("<div class='onay-karti'>⚠️ Onayınız bekleniyor: değişiklik yukarıdaki mesajda "
                        "açıklandı. Onaylamadan hiçbir şey değişmez.</div>", unsafe_allow_html=True)
            b1, b2 = st.columns(2)
            if b1.button("✅ Onayla", type="primary", width="stretch", key=f"onay_{len(o.turlar)}"):
                ss.bekleyen_eylem = "onayla"
            if b2.button("❌ Vazgeç", width="stretch", key=f"vazgec_{len(o.turlar)}"):
                ss.bekleyen_eylem = "vazgec"
        else:
            eylemler = hizli_eylemler()
            if eylemler:
                for kolon, (etiket, mesaj_) in zip(st.columns(len(eylemler)), eylemler):
                    if kolon.button(etiket, width="stretch", key=f"hizli_{etiket}_{len(o.turlar)}"):
                        ss.bekleyen_mesaj = mesaj_

    yazi, durdur_alani = st.columns([5, 1.4], vertical_alignment="bottom")
    with yazi:
        girdi = st.chat_input("Ne yapmamı istersiniz? Dosya veya görsel eklemek için 📎",
                              accept_file="multiple", file_type=DOSYA_TURLERI, disabled=not calisiyor)
    with durdur_alani:
        if st.button("⏹ Durdur", width="stretch", help="Çok adımlı işi şu anki adımdan sonra durdurur.",
                     disabled=plan is None or plan.bitti or not plan.onaylandi):
            o.durdur()

    if girdi:
        mesaj, dosyalar = (girdi.text or "").strip(), list(girdi.files or [])
    else:
        mesaj, dosyalar = ss.bekleyen_mesaj or "", []
    eylem = ss.bekleyen_eylem
    if eylem or mesaj or dosyalar:
        ss.bekleyen_mesaj = ss.bekleyen_eylem = None
        eylem_alani.empty()  # işlem sürerken eski düğmelere tekrar basılamasın
        with sohbet:
            calistir_ve_goster(eylem or "mesaj", mesaj, dosyalar)
        kaydet()
        st.rerun()


def calisma_kitabi_bolumu(tablo_yuksekligi: int) -> None:
    geri, indir = st.columns([2, 3], vertical_alignment="bottom")
    if geri.button("↩ Geri al", width="stretch", disabled=not c.gecmis,
                   help="Son işlemi geri alır; tablo bir önceki haline döner."):
        o.geri_al()
        o.turlar.append(Tur(kullanici="↩ Geri al", yanit="Bir önceki duruma dönüldü."))
        ss.son_degisen = set()
        kaydet()
        st.rerun()
    if c.sayfalar:
        ad = Path(next((a for a in ss.dosya_adlari if Path(a).suffix.lower() in okuyucu.EXCEL_UZANTILARI),
                       "calisma_kitabi.xlsx")).stem
        try:
            veri = o.excel()
            indir.download_button("⬇ Excel olarak indir", data=veri, type="primary", width="stretch",
                                  file_name=f"{ad}_duzenlenmis_{datetime.now():%Y%m%d_%H%M}.xlsx",
                                  mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception:  # noqa: BLE001
            indir.warning("Excel hazırlanamadı.")

    plan = o.plan
    sekme_adlari = ["📊 Tablolar"]
    if plan is not None:
        sekme_adlari.append("📋 İş listesi")
    sekme_adlari += ["🧾 İşlem kaydı", "📄 Belgeler"]
    sekmeler = dict(zip(sekme_adlari, st.tabs(sekme_adlari)))

    with sekmeler["📊 Tablolar"]:
        if c.sayfalar:
            adlar = list(c.sayfalar)
            if ss.secili_sayfa not in adlar:
                ss.secili_sayfa = c.aktif if c.aktif in adlar else adlar[0]
            secim = st.pills("Sayfa", adlar, default=ss.secili_sayfa, label_visibility="collapsed",
                             format_func=lambda a: f"🆕 {a}" if a in ss.son_degisen else a,
                             key=f"sayfa_{len(o.turlar)}_{len(adlar)}")
            if secim:
                ss.secili_sayfa = secim
            arama = st.text_input("Tabloda ara", placeholder="🔎 Tabloda ara (ör. F-002, SSB-01, Hizmet)",
                                  label_visibility="collapsed", key=f"arama_{ss.secili_sayfa}")
            tablo_goster(ss.secili_sayfa, tablo_yuksekligi, arama)
        else:
            st.info("Henüz tablo yok. Excel dosyanızı ekleyin.")

    if plan is not None:
        with sekmeler["📋 İş listesi"]:
            tamam = sum(a.durum == "tamam" for a in plan.adimlar)
            st.markdown(f"**{plan.belge or 'Yazı'}** · {tamam}/{len(plan.adimlar)} madde tamamlandı"
                        + (f" · son tarih **{plan.son_tarih}**" if plan.son_tarih else ""))
            for a in plan.adimlar:
                isaret = {"tamam": "✅", "atlandi": "⏭️", "hata": "⚠️", "yapiliyor": "⏳"}.get(a.durum, "⬜")
                with st.container(border=True):
                    st.markdown(f"{isaret} **{a.no}.** {a.istek}")
                    if a.sonuc:
                        st.caption(a.sonuc)
                    elif not plan.onaylandi:
                        st.caption("Onayınızdan sonra uygulanacak.")

    with sekmeler["🧾 İşlem kaydı"]:
        kayitlar = [{"Madde": "", "İşlem": "Metin tutar sayıya çevrildi", "Sayfa": d["sayfa"], "Etkilenen Satır": 1,
                     "Açıklama": f"{d['harf']}{d['satir']}: '{d['eski']}'"} for d in c.donusumler]
        kayitlar += [{k: v for k, v in x.items() if k != "Zaman"} for x in c.islem_kaydi]
        if kayitlar:
            st.dataframe(pd.DataFrame(kayitlar), width="stretch", height=tablo_yuksekligi, hide_index=True)
            st.caption("Bu kayıt indirilen Excel'de 'İşlem Kaydı' sayfasında da yer alır.")
        else:
            st.info("Henüz bir işlem yapılmadı.")

    with sekmeler["📄 Belgeler"]:
        if c.belgeler:
            for b in c.belgeler.values():
                with st.expander(f"{belge_simgesi(b.tur)} {b.ad}"):
                    if b.gorsel:
                        st.image(b.gorsel, width=320)
                    st.text(b.metin[:20000] or "(yazı okunamadı)")
        else:
            st.info("Yüklenmiş yazı veya belge yok.")


# --------------------------------------------------------------------------- #
# Seçilen görünüme göre yerleşim
# --------------------------------------------------------------------------- #
gorunum = ss.get("gorunum", "Yan yana")
if gorunum == "Alt alta":
    sohbet_bolumu(320)
    st.divider()
    calisma_kitabi_bolumu(460)
elif gorunum == "Sohbet":
    sohbet_bolumu(560)
elif gorunum == "Tablo":
    calisma_kitabi_bolumu(560)
    with st.expander("💬 Sohbet", expanded=bool(o.bekleyen)):
        sohbet_bolumu(260)
else:
    sol, sag = st.columns([11, 10], gap="medium")
    with sol:
        sohbet_bolumu(400)
    with sag:
        calisma_kitabi_bolumu(400)
