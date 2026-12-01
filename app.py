"""Muhasebe Excel Asistanı - yerel arayüz.

Çalıştırma:  streamlit run app.py
"""
from datetime import datetime

import streamlit as st

from muhasebe import config, excel_io, recipes
from muhasebe.agent import baglanti_kontrol, calistir_ajan
from muhasebe.tools import Oturum

st.set_page_config(page_title="Muhasebe Excel Asistanı", page_icon="📊", layout="wide")
ss = st.session_state


def oturumu_sifirla():
    ss.oturum = Oturum(df=ss.orijinal.copy())
    ss.gecmis = []
    ss.sohbet = []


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
    sekme_tarif, sekme_talimat = st.tabs(["📋 Kayıtlı tarifler", "💬 Türkçe talimat"])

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
                    ss.oturum = recipes.uygula(secili, ss.orijinal)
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
                ss.oturum = Oturum(df=ss.orijinal.copy())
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
    st.subheader(f"Sonuç önizleme — {len(o.df)} satır, {len(o.df.columns)} sütun")
    st.dataframe(o.df, use_container_width=True, height=500)
    with st.expander("Orijinal dosya"):
        st.dataframe(ss.orijinal, use_container_width=True, height=300)
    zaman = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button(
        "⬇️ Sonucu Excel olarak indir",
        data=excel_io.yaz(o.df, o.bicimler),
        file_name=f"{ss.dosya_adi}_duzenlenmis_{zaman}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
