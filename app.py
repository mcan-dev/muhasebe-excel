"""Muhasebe Excel Asistanı - yerel arayüz.

Çalıştırma:  streamlit run app.py
"""
from datetime import datetime

import streamlit as st

from muhasebe import config, excel_io, recipes
from muhasebe.agent import baglanti_kontrol, calistir_ajan
from muhasebe.tools import AracHatasi, Oturum, calistir

st.set_page_config(page_title="Muhasebe Excel Asistanı", page_icon="📊", layout="wide")
ss = st.session_state
ss.setdefault("ekler", {})
ss.setdefault("ek_adlari", {})


def yeni_oturum() -> Oturum:
    return Oturum(df=ss.orijinal.copy(), ekler=dict(ss.ekler), ek_adlari=dict(ss.ek_adlari))


def oturumu_sifirla():
    ss.oturum = yeni_oturum()
    ss.gecmis = []
    ss.sohbet = []


def tahmin(sutunlar, anahtar_kelimeler, varsayilan=None):
    """Sütun adına bakarak makul bir varsayılan seçer (Fatura No, Tutar, Tarih gibi)."""
    for kelime in anahtar_kelimeler:
        for s in sutunlar:
            if kelime in str(s).lower():
                return s
    return varsayilan


# --------------------------------------------------------------------------- #
# Kenar çubuğu: model durumu ve dosya yükleme
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.header("⚙️ Ayarlar")
    calisiyor, modeller = baglanti_kontrol()
    if calisiyor:
        st.success("Yerel yapay zeka (Ollama) çalışıyor")
        varsayilan = modeller.index(config.MODEL) if config.MODEL in modeller else 0
        model = st.selectbox("Model", modeller or [config.MODEL], index=varsayilan)
    else:
        st.error("Ollama'ya bağlanılamadı. Tarifler yine çalışır; serbest talimat için Ollama gerekir.")
        model = config.MODEL

    st.header("📁 Dosya")
    yuklenen = st.file_uploader("Excel dosyası", type=["xlsx", "xls"])
    if yuklenen:
        sayfalar = excel_io.sayfalari_listele(yuklenen)
        sayfa = st.selectbox("Sayfa", sayfalar)
        baslik = st.number_input("Başlık satırı (0 = ilk satır)", min_value=0, value=0)
        anahtar = (yuklenen.name, yuklenen.size, sayfa, baslik)
        if ss.get("dosya_anahtari") != anahtar:
            ss.orijinal = excel_io.oku(yuklenen, sayfa=sayfa, baslik_satiri=int(baslik))
            ss.dosya_anahtari = anahtar
            ss.dosya_adi = yuklenen.name.rsplit(".", 1)[0]
            oturumu_sifirla()

    st.header("🔀 Karşılaştırma dosyaları")
    digerleri = st.file_uploader(
        "Diğer dosyalar (karşı taraf ekstresi, banka ekstresi, hesap planı...)",
        type=["xlsx", "xls"], accept_multiple_files=True,
        help="Mutabakat, birleştirme veya bilgi getirme için. Sırayla dosya2, dosya3... olarak adlandırılır.",
    )
    ekler, ek_adlari = {}, {}
    for n, dosya in enumerate(digerleri or [], start=2):
        ad = f"dosya{n}"
        d_sayfalar = excel_io.sayfalari_listele(dosya)
        d_sayfa = st.selectbox(f"{ad}: {dosya.name} — sayfa", d_sayfalar, key=f"sayfa_{dosya.name}_{dosya.size}")
        onbellek = ss.setdefault("ek_onbellek", {})
        anahtar = (dosya.name, dosya.size, d_sayfa)
        if anahtar not in onbellek:
            onbellek[anahtar] = excel_io.oku(dosya, sayfa=d_sayfa)
        ekler[ad], ek_adlari[ad] = onbellek[anahtar], dosya.name
    if list(ek_adlari.items()) != list(ss.ek_adlari.items()) or any(
        ekler[k] is not ss.ekler.get(k) for k in ekler
    ):
        ss.ekler, ss.ek_adlari = ekler, ek_adlari
        if "oturum" in ss:
            ss.oturum.ekler, ss.oturum.ek_adlari = dict(ekler), dict(ek_adlari)

    if "oturum" in ss and st.button("↩️ Değişiklikleri geri al (orijinale dön)"):
        oturumu_sifirla()
        st.rerun()

st.title("📊 Muhasebe Excel Asistanı")

if "oturum" not in ss:
    st.info("Başlamak için soldan bir Excel dosyası yükleyin.")
    st.stop()

sol, sag = st.columns([3, 2])

# --------------------------------------------------------------------------- #
# Sağ: tarifler ve serbest talimat
# --------------------------------------------------------------------------- #
with sag:
    sekme_tarif, sekme_talimat, sekme_karsilastir = st.tabs(
        ["📋 Kayıtlı tarifler", "💬 Türkçe talimat", "🔀 Karşılaştır"]
    )

    with sekme_karsilastir:
        if not ss.ekler:
            st.info("Karşılaştırma için soldan en az bir 'diğer dosya' yükleyin. "
                    "Ana dosya bizim kayıtlarımız, diğer dosya karşı taraf kabul edilir.")
        else:
            islem = st.radio("İşlem", ["Mutabakat (karşılaştır)", "Alt alta birleştir", "Bilgi getir (DÜŞEYARA)"],
                             horizontal=True)
            tablo = st.selectbox("Diğer dosya", list(ss.ekler),
                                 format_func=lambda k: f"{k} — {ss.ek_adlari.get(k, k)}")
            ana_s = list(map(str, ss.oturum.df.columns))
            karsi_s = list(map(str, ss.ekler[tablo].columns))
            YOK = "(kullanma)"

            def sec(etiket, secenekler, onerilen, key, bos=True):
                liste = ([YOK] if bos else []) + secenekler
                idx = liste.index(onerilen) if onerilen in liste else 0
                deger = st.selectbox(etiket, liste, index=idx, key=key)
                return None if deger == YOK else deger

            parametreler = None
            if islem.startswith("Mutabakat"):
                st.caption("Önce fatura/belge no ile eşleştirir; anahtar seçmezseniz tutar ve tarihle eşleştirir "
                           "(banka ekstresi için).")
                c1, c2 = st.columns(2)
                with c1:
                    st.markdown("**Bizim dosya**")
                    a_anahtar = sec("Anahtar (fatura/belge no)", ana_s, tahmin(ana_s, ["fatura no", "belge no", "fiş no", " no"]), "m_aa")
                    a_tutar = sec("Tutar", ana_s, tahmin(ana_s, ["tutar", "borç", "alacak"], ana_s[0]), "m_at", bos=False)
                    a_tarih = sec("Tarih", ana_s, tahmin(ana_s, ["tarih"]), "m_atr")
                with c2:
                    st.markdown(f"**{ss.ek_adlari.get(tablo, tablo)}**")
                    b_anahtar = sec("Anahtar", karsi_s, tahmin(karsi_s, ["fatura no", "belge no", "fiş no", " no"]), "m_ba")
                    b_tutar = sec("Tutar", karsi_s, tahmin(karsi_s, ["tutar", "borç", "alacak"], karsi_s[0]), "m_bt", bos=False)
                    b_tarih = sec("Tarih", karsi_s, tahmin(karsi_s, ["tarih"]), "m_btr")
                c3, c4, c5 = st.columns(3)
                gun = c3.number_input("Tarih toleransı (gün)", 0, 60, 0 if a_anahtar else 3)
                tol = c4.number_input("Tutar toleransı (₺)", 0.0, value=0.01, step=0.01, format="%.2f")
                ters = c5.checkbox("Karşı tarafta işaret ters", help="Örn. bizde ödeme +, bankada -")
                if bool(a_anahtar) != bool(b_anahtar):
                    st.warning("Anahtar her iki dosya için de seçilmeli (ya da ikisi de boş bırakılmalı).")
                elif bool(a_tarih) != bool(b_tarih):
                    st.warning("Tarih her iki dosya için de seçilmeli (ya da ikisi de boş bırakılmalı).")
                else:
                    parametreler = ("mutabakat", {
                        "tablo": tablo, "tutar_sutunu": a_tutar, "karsi_tutar_sutunu": b_tutar,
                        **({"anahtar_eslesme": {a_anahtar: b_anahtar}} if a_anahtar else {}),
                        **({"tarih_sutunu": a_tarih, "karsi_tarih_sutunu": b_tarih,
                            "tarih_toleransi_gun": int(gun)} if a_tarih else {}),
                        "tutar_toleransi": float(tol), "karsi_isaret_ters": ters,
                    })
            elif islem.startswith("Alt alta"):
                farkli = [s for s in karsi_s if s not in ana_s]
                if farkli:
                    st.warning("Ana dosyada olmayan sütunlar yeni sütun olarak eklenecek: " + ", ".join(farkli))
                kaynak = st.text_input("Kaynak sütunu (boş bırakılabilir)", value="Kaynak")
                parametreler = ("alt_alta_ekle", {"tablo": tablo, **({"kaynak_sutunu": kaynak} if kaynak else {})})
            else:
                c1, c2 = st.columns(2)
                a_anahtar = sec("Bizim dosyadaki ortak sütun", ana_s, tahmin(ana_s, ["kod", " no"], ana_s[0]), "b_a", bos=False)
                b_anahtar = sec("Diğer dosyadaki karşılığı", karsi_s, tahmin(karsi_s, ["kod", " no"], karsi_s[0]), "b_b", bos=False)
                getir = st.multiselect("Getirilecek sütunlar", [s for s in karsi_s if s != b_anahtar])
                if getir:
                    parametreler = ("bilgi_getir", {"tablo": tablo, "anahtar_eslesme": {a_anahtar: b_anahtar},
                                                    "getirilecek_sutunlar": getir})
            if st.button("▶️ Uygula", type="primary", disabled=parametreler is None, key="karsilastir_uygula"):
                try:
                    st.success(calistir(ss.oturum, *parametreler))
                except AracHatasi as e:
                    st.error(str(e))
            st.caption("Bu işlem de adım olarak kaydedilir; 'Tarif olarak kaydet' ile her ay tekrar kullanılabilir. "
                       "Tarif uygulanırken diğer dosyalar aynı sırayla yüklenmelidir.")

    with sekme_tarif:
        tarifler = recipes.listele()
        if not tarifler:
            st.caption("Henüz tarif yok. Talimat sekmesinde bir işlem yapıp tarif olarak kaydedebilirsiniz.")
        else:
            secili = st.selectbox("Tarif", tarifler, format_func=lambda t: t.get("ad", "?"))
            st.caption(secili.get("aciklama") or "")
            with st.expander("Adımlar"):
                st.code(recipes.adimlari_metne_cevir(secili.get("adimlar", [])), language=None)
            if st.button("▶️ Tarifi uygula", type="primary"):
                try:
                    ss.oturum = recipes.uygula(secili, ss.orijinal, ss.ekler, ss.ek_adlari)
                    st.success("Tarif uygulandı.")
                except RuntimeError as e:
                    st.error(str(e))
            ss.guncellenecek_tarif = secili if st.checkbox(
                "Bu tarifi talimatla güncellemek istiyorum",
                help="Talimat sekmesine yazacağınız istek bu tarifin adımlarını değiştirir.",
            ) else None

    with sekme_talimat:
        guncellenecek = ss.get("guncellenecek_tarif")
        if guncellenecek:
            st.warning(f"Güncelleme modu: **{guncellenecek['ad']}** tarifi baştan yeniden oluşturulacak.")
        for rol, metin in ss.sohbet:
            st.chat_message(rol).markdown(metin)

        talimat = st.chat_input("Ör: B ve D sütunlarını sil, cariye göre toplam al, tutarları TL yap",
                                disabled=not calisiyor)
        if talimat:
            st.chat_message("user").markdown(talimat)
            ss.sohbet.append(("user", talimat))
            if guncellenecek:  # tarif güncellemesi her zaman orijinal tablodan başlar
                ss.oturum = yeni_oturum()
                ss.gecmis = []
            with st.chat_message("assistant"):
                durum = st.status("Düşünüyor ve uyguluyor...", expanded=True)
                try:
                    sonuc = calistir_ajan(
                        ss.oturum, talimat, gecmis=ss.gecmis, mevcut_tarif=guncellenecek, model=model,
                        ilerleme=lambda o: durum.write(f"{'✅' if o['basarili'] else '⚠️'} `{o['arac']}` → {o['sonuc']}"),
                    )
                    durum.update(label="Tamamlandı", state="complete", expanded=False)
                    st.markdown(sonuc.yanit)
                    ss.sohbet.append(("assistant", sonuc.yanit))
                except Exception as e:  # noqa: BLE001
                    durum.update(label="Hata", state="error")
                    st.error(f"Yapay zeka çalıştırılamadı: {e}")

        st.divider()
        st.subheader("💾 Tarif olarak kaydet")
        st.caption("Şu ana kadar uygulanan adımlar: " + str(len(ss.oturum.adimlar)))
        with st.expander("Adımları göster"):
            st.code(recipes.adimlari_metne_cevir(ss.oturum.adimlar), language=None)
        ad = st.text_input("Tarif adı", value=guncellenecek["ad"] if guncellenecek else "")
        aciklama = st.text_input("Açıklama", value=guncellenecek.get("aciklama", "") if guncellenecek else "")
        if st.button("Kaydet", disabled=not (ad and ss.oturum.adimlar)):
            yol = recipes.kaydet(ad, ss.oturum.adimlar, aciklama)
            st.success(f"Kaydedildi: {yol.name}")

# --------------------------------------------------------------------------- #
# Sol: önizleme ve indirme
# --------------------------------------------------------------------------- #
with sol:
    o = ss.oturum
    if o.mutabakat and "Durum" in o.df.columns:
        st.subheader("Mutabakat özeti")
        st.dataframe(o.mutabakat_ozeti(), width="stretch", hide_index=True)
    st.subheader(f"Sonuç önizleme — {len(o.df)} satır, {len(o.df.columns)} sütun")
    st.dataframe(o.cikti(), width="stretch", height=500)
    with st.expander("Orijinal dosya"):
        st.dataframe(ss.orijinal, width="stretch", height=300)
    for ad, tablo_df in ss.ekler.items():
        with st.expander(f"{ad}: {ss.ek_adlari.get(ad, ad)}"):
            st.dataframe(tablo_df, width="stretch", height=300)
    sayfalar = o.sayfalar()
    if len(sayfalar) > 1:
        st.caption("İndirilecek dosyadaki sayfalar: " + ", ".join(sayfalar))
    zaman = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button(
        "⬇️ Sonucu Excel olarak indir",
        data=excel_io.yaz_sayfalar(sayfalar, o.bicimler),
        file_name=f"{ss.dosya_adi}_duzenlenmis_{zaman}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
