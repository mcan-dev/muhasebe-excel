"""Klasörde çalışma: dosyalar seçilen klasörden açılır, değişiklikler doğrudan dosyaya yazılır.

Kullanıcı isteği: "her defasında dosya seçimi olmayacak; klasörün içindeki söylediğim dosyalar üzerinden değişiklik
yapacak; excel güncellemeleri anlık olarak seçtiğim klasör içinde değişecek". Kararlar: yerinde yazma,
klasör bir kez seçilir ve hatırlanır, değişiklikten önce onay, yeni tablolar aynı Excel'e yeni sayfa.
Sonraki karar: "yedekler klasöründe sürekli geçmiş excel tutulmasın; geri alma ayrı klasör olmadan yapılsın" —
klasöre yedek dosyası yazılmaz, geri alma uygulamanın kendi kaydından yapılır.
"""
from __future__ import annotations

import shutil
import subprocess
import tempfile
import time
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import VERI
from muhasebe import klasor
from muhasebe.agent import Tur
from muhasebe.excel_okuyucu import excel_oku
from muhasebe.oturum import Oturum
from muhasebe.tools import calistir
from muhasebe.yardimci import AracHatasi


def _klasor(*dosyalar: str) -> Path:
    k = Path(tempfile.mkdtemp(prefix="muhasebe_klasor_"))
    for d in dosyalar:
        shutil.copy2(VERI / d, k / d)
    return k


def _oturum(*dosyalar: str, mesaj: str = "") -> Oturum:
    o = Oturum()
    o.klasor_sec(_klasor(*dosyalar))
    assert o._klasoru_esitle(mesaj) is None
    return o


def _uygula(o: Oturum, arac: str, prm: dict, madde: str | None = None) -> Tur:
    """Onaylanmış bir aracı uygular (arayüzde Onayla'ya basılmış gibi) ve oturumun kaydetme adımını çalıştırır."""
    o.c.yeni_tur()
    o.c.madde = madde
    sonuc = calistir(o.c, arac, prm, onayli=True)
    return o._kaydet(Tur(kullanici=arac, yanit=sonuc))


def _satirlar(yol: Path) -> dict[str, int]:
    return {a: len(df) for a, df, _ in excel_oku(yol.read_bytes(), yol.name)[0]}


def test_tek_excel_ve_tek_yazi_kendiliginden_acilir():
    o = _oturum("giderler_2026.xlsx", "talimat_yazisi.docx")
    assert set(o.c.sayfalar) >= {"Giderler"} and "talimat_yazisi.docx" in o.c.belgeler
    assert any("giderler_2026.xlsx açıldı" in n for n in o._notlar)


def test_degisiklik_aninda_dosyaya_yazilir_formuller_korunur_klasore_yedek_yazilmaz():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    assert _satirlar(x)["Giderler"] == 14
    tur = _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"}, "Madde 1")
    assert "giderler_2026.xlsx kaydedildi" in tur.dosya_notu
    assert _satirlar(x)["Giderler"] == 13
    wb = load_workbook(x)
    assert str(wb["Giderler"]["H4"].value).startswith("=")  # KDV formülü korunur
    assert "Özet" in wb.sheetnames and "İşlem Kaydı" in wb.sheetnames
    assert sorted(d.name for d in o.klasor.iterdir()) == ["giderler_2026.xlsx"]  # Yedekler klasörü yok


def test_yeni_tablo_ayni_excele_yeni_sayfa_olarak_eklenir():
    o = _oturum("giderler_2026.xlsx")
    _uygula(o, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu", "Gider Türü"],
                                 "hedef_sayfa": "İcmal"}, "Madde 4")
    wb = load_workbook(o.klasor / "giderler_2026.xlsx")
    assert "İcmal" in wb.sheetnames and "Giderler" in wb.sheetnames
    assert [p.name for p in o.klasor.iterdir() if p.is_file()] == ["giderler_2026.xlsx"]  # ayrı dosya oluşmaz


def test_geri_al_dosyayi_da_onceki_haline_dondurur_uygulama_yeniden_acilsa_da():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    _uygula(o, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "hedef_sayfa": "İcmal"})
    assert "İcmal" in load_workbook(x).sheetnames
    tur = o.geri_al_turu()
    assert "İcmal" not in load_workbook(x).sheetnames and _satirlar(x)["Giderler"] == 13
    assert "kaydedildi" in tur.dosya_notu
    from muhasebe import kayit  # uygulama kapatılıp açıldı: geri alma geçmişi kayıttan gelir
    kayit_yeri = Path(tempfile.mkdtemp(prefix="muhasebe_kayit_"))
    kayit.kaydet(o, {}, klasor=kayit_yeri)
    o = kayit.yukle(klasor=kayit_yeri)[0]
    assert "Dosya da önceki haline" in o.geri_al_turu().yanit
    assert _satirlar(x)["Giderler"] == 14
    assert sorted(d.name for d in o.klasor.iterdir()) == ["giderler_2026.xlsx"]  # yedek dosyası yok


def test_onay_bekleyen_islem_dosyayi_degistirmez():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    once = x.read_bytes()
    o.c.yeni_tur()
    sonuc = calistir(o.c, "mukerrer_sil", {"sayfa": "Giderler"})  # onaysız: önizleme
    o._kaydet(Tur(kullanici="sil", yanit=sonuc, onay_bekliyor=True))
    assert o.c.bekleyen and x.read_bytes() == once
    assert sorted(d.name for d in o.klasor.iterdir()) == ["giderler_2026.xlsx"]


def test_excelde_acik_dosya_kaydedilemez_kapaninca_kaydedilir():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    kilit = subprocess.Popen(["powershell", "-NoProfile", "-Command",
                              f"$f=[System.IO.File]::Open('{x}','Open','ReadWrite','None'); Start-Sleep 5; $f.Close()"])
    try:
        time.sleep(2.5)
        tur = _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
        assert "Excel'de açık olduğu için kaydedilemedi" in tur.dosya_notu and o.yazilamayan
    finally:
        kilit.wait()
    assert not list(o.klasor.glob(".*yaziliyor"))  # yarım dosya kalmaz
    assert o.simdi_kaydet() == ["💾 giderler_2026.xlsx kaydedildi"] and not o.yazilamayan
    assert _satirlar(x)["Giderler"] == 13


def test_disarida_degisen_dosya_yeniden_okunur():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    time.sleep(0.05)
    wb = load_workbook(x)
    wb["Giderler"]["B4"] = "Excel'de düzeltildi"
    wb.save(x)
    o._notlar = []
    assert o._klasoru_esitle("devam") is None
    assert any("dışarıda değiştirilmiş" in n for n in o._notlar)
    assert "Excel'de düzeltildi" in o.c.sayfalar["Giderler"].astype(str).values


def test_birden_fazla_excel_varsa_hangisi_diye_sorar_adi_gecince_acar():
    o = Oturum()
    o.klasor_sec(_klasor("giderler_2026.xlsx", "ikinci_set.xlsx"))
    soru = o._klasoru_esitle("Mükerrer kayıtları sil")
    assert soru and "giderler_2026.xlsx" in soru and "ikinci_set.xlsx" in soru and not o.c.sayfalar
    assert o._klasoru_esitle("ikinci set dosyasındaki mükerrer kayıtları sil") is None
    assert list(o.acik) == ["ikinci_set.xlsx"]


def test_mesajda_anilan_dosya_bulunur():
    dosyalar = [Path("giderler_2026.xlsx"), Path("mutabakat_ocak_mart.xlsx"), Path("bakanlik_yazisi.pdf"),
                Path("bakanlik_yazisi_taranmis.pdf")]
    bul = lambda m: [d.name for d in klasor.anilan_dosyalar(m, dosyalar)]  # noqa: E731
    assert bul("giderler_2026.xlsx dosyasını aç") == ["giderler_2026.xlsx"]
    assert bul("Giderlerdeki mükerrerleri sil") == ["giderler_2026.xlsx"]
    assert bul("mutabakat dosyasında farkları bul") == ["mutabakat_ocak_mart.xlsx"]
    assert bul("bakanlık yazısı taranmış olanı oku") == ["bakanlik_yazisi_taranmis.pdf"]
    assert bul("bakanlik_yazisi.pdf'e göre çalış") == ["bakanlik_yazisi.pdf"]
    # uzantısıyla yazılan ad, aynı adlı başka uzantılı dosyayı açtırmaz
    ikili = [Path("bakanlik_yazisi.docx"), Path("bakanlik_yazisi.pdf")]
    assert [d.name for d in klasor.anilan_dosyalar("bakanlik_yazisi.docx", ikili)] == ["bakanlik_yazisi.docx"]
    assert bul("yazıyı özetle") == []


def test_islem_kaydi_sonraki_oturumlarda_korunur_ve_tablo_sanilmaz():
    o = _oturum("giderler_2026.xlsx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"}, "Madde 1")
    x = o.klasor / "giderler_2026.xlsx"
    ilk = load_workbook(x)["İşlem Kaydı"].max_row
    o2 = Oturum()
    o2.klasor_sec(o.klasor)  # ertesi gün: yeni oturum, aynı klasör
    assert o2._klasoru_esitle("") is None
    assert "İşlem Kaydı" not in o2.c.sayfalar
    _uygula(o2, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "hedef_sayfa": "İcmal"})
    ws = load_workbook(x)["İşlem Kaydı"]
    assert ws.max_row == ilk + 1  # eski satırlar silinmedi, yenisi eklendi
    assert [ws.cell(r, 1).value for r in range(2, ws.max_row + 1)] == list(range(1, ws.max_row))


def test_yeni_is_baslat_klasoru_ve_dosyalari_korur():
    o = _oturum("giderler_2026.xlsx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    k = o.klasor
    o.sifirla()
    assert o.klasor == k and not o.c.sayfalar and not o.turlar
    assert _satirlar(k / "giderler_2026.xlsx")["Giderler"] == 13


def test_son_klasor_hatirlanir():
    k = _klasor("giderler_2026.xlsx")
    klasor.son_klasoru_kaydet(k)
    assert klasor.son_klasor() == k
    klasor.son_klasoru_kaydet(None)
    assert klasor.son_klasor() is None


def test_eski_kayitli_oturum_klasor_ozelligi_olmadan_acilir():
    import pickle
    o = Oturum()
    for alan in ("klasor", "acik", "sahip", "yazilan", "ana_dosya", "yazilamayan", "_notlar"):
        o.__dict__.pop(alan)
    o2 = pickle.loads(pickle.dumps(o))
    assert o2.klasor is None and o2.acik == {} and o2._diske_yaz() == []


def _modelsiz(monkeypatch):
    """Bu sorular modele gitmeden cevaplanmalı; giderse test düşer."""
    import muhasebe.oturum as om
    monkeypatch.setattr(om, "sor", lambda *a, **k: (_ for _ in ()).throw(AssertionError(f"modele gitti: {a[1]}")))


def test_dosya_sorusuna_cevap_verilince_asil_istekle_devam_edilir(monkeypatch):
    """Kullanıcı bildirimi: 'Yazıyı özetle' → hangi yazı? → 'talimat_yazisi.docx' cevabı modele dosya adı olarak
    gitti, model kendiliğinden mükerrer silme önerdi; aynı adlı PDF de açıldı."""
    _modelsiz(monkeypatch)
    o = Oturum()
    o.klasor_sec(_klasor("giderler_2026.xlsx", "talimat_yazisi.docx", "talimat_yazisi.pdf"))
    t = o.mesaj("Yazıyı özetle, bizden ne isteniyor?")
    assert t.soru and "talimat_yazisi.docx" in t.yanit
    t = o.mesaj("talimat_yazisi.docx")
    assert t.kullanici == "talimat_yazisi.docx"
    assert "istek var" in t.yanit and o.c.plan is not None and not o.c.plan.onaylandi
    assert "talimat_yazisi.docx" in o.c.belgeler and "talimat_yazisi.pdf" not in o.c.belgeler


def test_ne_yaptin_sorusu_isi_yeniden_baslatmaz_onceki_kaydi_da_soyler(monkeypatch):
    """Kullanıcı bildirimi: 'neleri yaptın kısaca özetle' sorusuna yazının maddeleri yeniden plan olarak geldi."""
    _modelsiz(monkeypatch)
    o = _oturum("giderler_2026.xlsx", "talimat_yazisi.docx")
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"}, "Madde 1")
    for soru in ("neleri yaptın kısaca özetle", "yapılması gerekenleri yaptın mı dosyada yazan"):
        t = o.mesaj(soru)
        assert not t.onay_bekliyor and o.c.plan is None, soru
        assert "Mükerrer" in t.yanit and "istek var" not in t.yanit, soru
    # ertesi gün yeni oturum: dosyanın İşlem Kaydı'ndaki önceki işlemler de anlatılır, plan kurulmaz
    o2 = Oturum()
    o2.klasor_sec(o.klasor)
    t = o2.mesaj("neler yaptın özetle")
    assert "daha önce yapılanlar" in t.yanit and "Mükerrer" in t.yanit and o2.c.plan is None


def _kilitle(yol: Path, saniye: float = 5) -> subprocess.Popen:
    """Dosyayı Excel gibi başka bir programda açık tutar (okuma ve yazma kapalı)."""
    kilit = subprocess.Popen(["powershell", "-NoProfile", "-Command",
                              f"$f=[System.IO.File]::Open('{yol}','Open','ReadWrite','None'); "
                              f"Start-Sleep -Milliseconds {int(saniye * 1000)}; $f.Close()"])
    time.sleep(2.5)
    return kilit


def _excelde_degistir(yol: Path) -> None:
    time.sleep(0.05)
    wb = load_workbook(yol)
    wb["Giderler"]["B4"] = "Excel'de değişti"
    wb.save(yol)


def test_excel_acikken_geri_al_dosyanin_degismedigini_soyler_excel_kaydi_geri_almayi_ezmez():
    """Kullanıcı bildirimi: 'geri almasını söyledim ama hâlâ aynı excel dosyası'. Dosya Excel'de açıkken geri alındı,
    asistan 'dosya da önceki haline getirildi' dedi; sonra Excel'den kaydedilen dosya okunamayınca tablolar kayboldu."""
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    _uygula(o, "mukerrer_sil", {"sayfa": "Giderler"})
    _uygula(o, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "hedef_sayfa": "İcmal"})
    kilit = _kilitle(x)
    try:
        tur = o.mesaj("geri al")  # sohbette yazmak da düğme gibi geri alır
        assert tur.kullanici == "geri al"
        assert "dosya henüz değişmedi" in tur.yanit and "Dosya da önceki haline" not in tur.yanit
        assert o.yazilamayan == {"giderler_2026.xlsx"}
    finally:
        kilit.wait()
    _excelde_degistir(x)  # kullanıcı Excel'de kaydedip kapattı: İcmal hâlâ dosyada
    o._notlar = []
    assert o._klasoru_esitle("devam") is None
    assert "İcmal" not in o.c.sayfalar and len(o.c.sayfalar["Giderler"]) == 13  # geri alma kaybolmadı
    assert any("asistandaki hal korunuyor" in n for n in o._notlar)
    assert o.simdi_kaydet() == ["💾 giderler_2026.xlsx kaydedildi"]
    assert "İcmal" not in load_workbook(x).sheetnames and _satirlar(x)["Giderler"] == 13
    assert sorted(d.name for d in o.klasor.iterdir()) == ["giderler_2026.xlsx"]


def test_disarida_degisen_dosya_acikken_okunamazsa_eldeki_hal_birakilmaz():
    o = _oturum("giderler_2026.xlsx")
    x = o.klasor / "giderler_2026.xlsx"
    _excelde_degistir(x)
    kilit = _kilitle(x, 4)
    try:
        o._notlar = []
        assert o._klasoru_esitle("devam") is None
        assert "Giderler" in o.c.sayfalar and any("okunamadı" in n for n in o._notlar)
    finally:
        kilit.wait()
    o._notlar = []
    assert o._klasoru_esitle("devam") is None  # Excel kapandı: son hali okunur
    assert "Excel'de değişti" in o.c.sayfalar["Giderler"].astype(str).values


def test_plan_bir_kez_onaylaninca_maddeler_ayrica_onay_sorulmadan_uygulanir(monkeypatch):
    """Kullanıcı isteği: 'kullanıcı yapılacak işlemleri inceledikten sonra 1 defa onay verdikten sonra orada yazan
    bütün işlemler yapılsın, ayrı ayrı onay sormasın'. Model yerine adımların araçlarını çağıran sahte bir ajan."""
    import re as _re

    import muhasebe.oturum as om

    araclar = {1: ("mukerrer_sil", {"sayfa": "Giderler"}),
               2: ("satirlari_tasi", {"sayfa": "Giderler", "kosul": "`Gider Türü` == 'Temsil-Ağırlama'",
                                      "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Temsil-ağırlama gideri"})}

    def sahte_ajan(c, mesaj, *a, **k):
        no = int(_re.search(r"PLAN ADIMI (\d+)/", mesaj).group(1))
        if no not in araclar:  # 3. maddede oran soruluyormuş gibi dur
            return Tur(kullanici=mesaj, yanit="Dağıtım için hangi oranı kullanayım?", soru=True)
        arac, prm = araclar[no]
        sonuc = calistir(c, arac, prm)  # onaysız: model önizleme aldı, onay bekleniyor
        return Tur(kullanici=mesaj, yanit="Onayınız gerekiyor.", onay_bekliyor=bool(c.bekleyen),
                   olaylar=[{"arac": arac, "parametreler": prm, "sonuc": sonuc, "basarili": True}])

    monkeypatch.setattr(om, "sor", sahte_ajan)
    o = _oturum("giderler_2026.xlsx", "talimat_yazisi.docx")
    x = o.klasor / "giderler_2026.xlsx"
    plan_turu = o.mesaj("Yazıda istenenlerin hepsini yap")
    assert plan_turu.onay_bekliyor and "ayrıca sormadan" in plan_turu.yanit
    tur = o.mesaj("Onaylıyorum")  # tek onay
    assert not o.c.bekleyen and not tur.onay_bekliyor, "adımlar için ayrıca onay sorulmamalı"
    assert [a.durum for a in o.c.plan.adimlar[:3]] == ["tamam", "tamam", "bekliyor"] and tur.soru
    assert _satirlar(x)["Giderler"] == 12 and _satirlar(x)["Kabul Edilmeyen"] == 1  # dosyaya yazıldı
    adim_turlari = [t for t in o.turlar if t.yanit.startswith("✅")]
    assert len(adim_turlari) == 2 and "F-002" in adim_turlari[0].yanit
    assert sum(t.onay_bekliyor for t in o.turlar) == 1  # yalnızca planın kendisi onay istedi
    o.geri_al_turu()  # adımlar tek tek geri alınabilir
    assert "Kabul Edilmeyen" not in _satirlar(x) and _satirlar(x)["Giderler"] == 13


# ----------------------------------------------------------------------------- Tek tabloyu tarif eden maddeler
SABLON = ["Sıra No", "Harcama Birimi", "Ekonomik Kod", "Ekonomik Kod Adı", "Ekim", "Kasım", "Toplam"]


def _icmal_klasoru() -> Path:
    """Şablonlu üst yazı + yazıya uygun Excel (harcama.xlsx) + yazının istediği sütunları olmayan Excel (kayitlar.xlsx)."""
    import pandas as pd

    k = Path(tempfile.mkdtemp(prefix="muhasebe_klasor_"))
    shutil.copy2(VERI.parents[2] / "ornek_veriler" / "ust_yazi_harcama_icmali.pdf", k / "ust_yazi.pdf")

    def ay(no: int, tutarlar: list[float]) -> pd.DataFrame:
        return pd.DataFrame({"Fiş No": [f"{no}-{i}" for i in range(3)],
                             "Tarih": pd.to_datetime([f"2026-{no}-0{i + 1}" for i in range(3)]),
                             "Birim Kodu": ["B02", "B01", "B02"], "Ekonomik Kod": ["03.2", "03.2", "03.5"],
                             "Tutar (KDV Hariç)": tutarlar})
    with pd.ExcelWriter(k / "harcama.xlsx") as w:
        ay(10, [100.0, 200.0, 300.0]).to_excel(w, sheet_name="Ekim", index=False)
        ay(11, [10.0, 20.0, 30.0]).to_excel(w, sheet_name="Kasım", index=False)
        pd.DataFrame({"Birim Kodu": ["B01", "B02"], "Birim Adı": ["Strateji", "Bilgi İşlem"]}).to_excel(
            w, sheet_name="Birimler", index=False)
        pd.DataFrame({"Ekonomik Kod": ["03.2", "03.5"], "Ekonomik Kod Adı": ["Kırtasiye", "Haberleşme"]}).to_excel(
            w, sheet_name="Ekonomik Kodlar", index=False)
    pd.DataFrame({"Fiş No": ["F1", "F2"], "Tarih": pd.to_datetime(["2026-10-01", "2026-11-01"]),
                  "Hesap Kodu": ["153", "770"], "Tutar": [5.0, 6.0]}).to_excel(
        k / "kayitlar.xlsx", sheet_name="Kayıtlar", index=False)
    return k


def _rapor(**ek) -> dict:
    return {"hedef_sayfa": "Harcama İcmali", "kaynak_sayfalar": ["Ekim", "Kasım"], "degerler": ["Tutar (KDV Hariç)"],
            "satirlar": ["Birim Adı", "Ekonomik Kod"], "sutun_adlari": {"Birim Kodu": "Harcama Birimi"},
            "sutun_sirasi": SABLON, "toplam_sutunu": "Toplam", "toplam_satiri": True, **ek}


def _icmal_plani(monkeypatch, ilk_denemede_yanlis: bool = False):
    import muhasebe.oturum as om

    istekler: list[str] = []

    def sahte_ajan(c, mesaj, *a, **k):
        istekler.append(mesaj)
        prm = _rapor()
        if ilk_denemede_yanlis and len(istekler) == 1:
            prm = _rapor(sutun_sirasi=["Harcama Birimi", "Tutar (KDV Hariç)"], toplam_sutunu=None)
        if "10.000 TL" in mesaj.splitlines()[0]:
            prm = {"hedef_sayfa": "Büyük Harcamalar", "kaynak_sayfalar": ["Ekim"], "sutun_sirasi": ["Fiş No", "Tarih"]}
        c.yeni_tur()
        sonuc = calistir(c, "rapor_olustur", prm, onayli=True)
        return Tur(kullanici=mesaj, yanit="tamam", olaylar=[
            {"arac": "rapor_olustur", "parametreler": prm, "sonuc": sonuc, "basarili": True}])

    monkeypatch.setattr(om, "sor", sahte_ajan)
    o = Oturum()
    o.klasor_sec(_icmal_klasoru())
    o.mesaj("harcama.xlsx için yazıda istenenlerin hepsini yap")
    o.mesaj("Onaylıyorum")
    return o, istekler


def test_ayni_tabloyu_tarif_eden_maddeler_birlikte_uygulanir(monkeypatch):
    """Kullanıcı bildirimi: plan 2/5'te durdu. Dört madde tek tabloyu tarif ediyordu; tek tek uygulanınca her madde
    öncekinin tablosunu bozuyordu."""
    o, istekler = _icmal_plani(monkeypatch)
    assert len(istekler) == 2, "1, 2, 3 ve 5. maddeler tek adım; 4. madde (ayrı liste) ayrı adım"
    assert [a.durum for a in o.c.plan.adimlar] == ["tamam"] * 5
    df = o.c.sayfalar["Harcama İcmali"]
    assert list(df.columns) == SABLON
    assert set(df["Harcama Birimi"]) == {"Strateji", "Bilgi İşlem"}, "kod değil birim adı yazılmalı"
    assert df["Toplam"].sum() == 660
    o.c.plan_esitle()  # sayfa yenilenince birlikte uygulanan maddeler 'bekliyor'a dönmesin
    assert o.c.plan.bitti


def test_sablona_uymayan_tablo_kabul_edilmez_ic_talimat_sohbete_yazilmaz(monkeypatch):
    """Kullanıcı bildirimi: şablona uymayan tablo 'tamamlandı' sayıldı; 'PLAN ADIMI 2/5…' metni kullanıcı mesajı
    gibi göründü."""
    o, istekler = _icmal_plani(monkeypatch, ilk_denemede_yanlis=True)
    assert "ÖNCEKİ DENEME HATA VERDİ" in istekler[1] and "şablona uymuyor" in istekler[1]
    assert list(o.c.sayfalar["Harcama İcmali"].columns) == SABLON and o.c.plan.bitti
    assert not any("PLAN ADIMI" in t.kullanici + t.yanit for t in o.turlar)


def test_yazinin_istedigi_sutunlar_acik_excelde_yoksa_uygun_dosya_sorulur(monkeypatch):
    """Kullanıcı bildirimi: yazı 'Harcama Birimi' istiyordu, açık Excel'de yoktu; asistan yine de uygulamaya çalıştı."""
    _modelsiz(monkeypatch)
    o = Oturum()
    o.klasor_sec(_icmal_klasoru())
    o._klasoru_esitle("kayitlar.xlsx")
    t = o.mesaj("Yazıda istenenlerin hepsini yap")
    assert t.soru and "Harcama Birimi" in t.yanit and "harcama.xlsx" in t.yanit and o.c.plan is None
    t = o.mesaj("harcama.xlsx")
    assert t.onay_bekliyor and o.c.plan.adimlar[0].sayfa in ("Ekim", "Kasım")
    # kullanıcı eksik dosyada ısrar ederse yeniden sorulmaz, uyarıyla plan gösterilir
    o.vazgec()
    t = o.mesaj("kayitlar.xlsx için yazıda istenenlerin hepsini yap")
    assert t.onay_bekliyor and "bulamadım" in t.yanit


def test_yeniden_deneme_talimati_islem_turunu_degistirmez():
    """Yeniden deneme metnindeki 'bu maddeye taşıma' sözü, isteği satır taşıma işi sandırıyordu."""
    from muhasebe.agent import yonlendirme_hatasi

    m = "PLAN ADIMI 1/5 (yazıdaki madde 1): Tablo birim bazında hazırlanacak.\nDeğerleri bu maddeye taşıma."
    assert yonlendirme_hatasi(m, "rapor_olustur") is None


def test_yeni_sutun_konum_olarak_kendisi_yazilirsa_hata_vermez():
    o = _oturum("giderler_2026.xlsx")
    calistir(o.c, "hesaplanan_sutun", {"sayfa": "Giderler", "sutun": "Deneme", "konum": "Deneme",
                                       "formul": "`Matrah` * 2"}, onayli=True)
    assert "Deneme" in o.c.sayfalar["Giderler"].columns


def test_yaziya_uygun_revize_et_istegi_is_listesi_cikarir(monkeypatch):
    """Kullanıcı bildirimi: 'X.xlsx dosyasını Y.pdf dosyasına uygun şekilde revize et' → iş listesi yerine 'bu
    sütunları ekleyelim mi?' cevabı geldi."""
    _modelsiz(monkeypatch)
    o = Oturum()
    o.klasor_sec(_icmal_klasoru())
    t = o.mesaj("harcama.xlsx dosyasını ust_yazi.pdf dosyasına uygun şekilde revize et")
    assert t.onay_bekliyor and "5 istek var" in t.yanit


def test_yaziya_uydurma_istegi_tek_isle_karistirilmaz():
    from muhasebe.planlayici import onerilen_arac, yaziya_uydurma_istegi_mi

    for m in ("Excel'i yazıya göre düzenle", "talimat.docx dosyasında yazanları uygula",
              "Listeyi yazıya uygun hale getir", "a.xlsx dosyasını harcama_icmali.pdf dosyasına göre güncelle"):
        assert yaziya_uydurma_istegi_mi(m), m
    for m in ("Yazıya göre tevkifat hesapla", "Yazıdaki 3. maddeyi uygula", "Yazıya göre son tarih ne?",
              "Mükerrer kayıtları sil", "Yazıyı özetle", "Tarihe göre düzenle"):
        assert not yaziya_uydurma_istegi_mi(m), m
    assert onerilen_arac("harcama_icmali.pdf dosyasını aç") is None
    assert onerilen_arac("icmal hazırla") == "icmal_olustur"


def test_icmal_03_ile_baslayan_kodlarda_cokmez():
    """'03.2.1' gibi ekonomik kodlarda icmal 'beklenmeyen bir durum' hatası veriyordu."""
    o = Oturum()
    o.klasor_sec(_icmal_klasoru())
    o._klasoru_esitle("harcama.xlsx")
    calistir(o.c, "icmal_olustur", {"sayfa": "Ekim", "kirilimlar": ["Birim Kodu", "Ekonomik Kod"]}, onayli=True)
    assert [k for k in o.c.sayfalar["İcmal"]["Ekonomik Kod"] if k] == ["03.2", "03.2", "03.5"]


# ----------------------------------------------------------------------------- İcmal: uydurma süzme ve sayfa ezme
def _tevkifatli_oturum():
    o = _oturum("giderler_2026.xlsx")
    o._klasoru_esitle("giderler_2026.xlsx")
    c = o.c
    c.madde = "Madde 3"
    c.son_istek = "Hizmet ve Danışmanlık alımlarında KDV'nin 9/10'u tevkifat hesaplanacaktır."
    c.kullanici_metinleri.append(c.son_istek)
    calistir(c, "tevkifat_hesapla", {"sayfa": "Giderler", "oran": "9/10",
                                     "kosul": "`Gider Türü` in ['Hizmet', 'Danışmanlık']"}, onayli=True)
    c.madde = "Madde 5"
    c.son_istek = ("PLAN ADIMI 5/5 (yazıdaki madde 5): Proje bazında KDV hariç tutarlar üzerinden icmal tablosu "
                   "hazırlanacaktır.\nÖnceki maddeler:\n- Madde 3: Hizmet, Danışmanlık tevkifatı, 9/10")
    return o


@pytest.mark.parametrize("kosul", ["Tevkifat != 0", "`Tevkifat` > 0", "`Gider Türü` in ['Hizmet', 'Danışmanlık']"])
def test_onceki_maddenin_suzmesi_icmale_tasinmaz(kosul):
    """Gerçek modelle denemede görüldü: icmal 1.463.000,50 yerine yalnız tevkifatlı satırlarla 395.000,00 çıktı."""
    c = _tevkifatli_oturum().c
    with pytest.raises(AracHatasi, match="böyle bir süzme istemedi"):
        calistir(c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "kosul": kosul}, onayli=True)


def test_istekteki_yil_uydurma_suzmeye_izin_vermez():
    c = _tevkifatli_oturum().c
    c.son_istek = "2026 yılı giderlerinin proje bazında icmali hazırlanacaktır."
    with pytest.raises(AracHatasi, match="böyle bir süzme istemedi"):
        calistir(c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "kosul": "`Tevkifat` > 0"},
                 onayli=True)


def test_istenen_sayisal_suzme_engellenmez():
    c = _tevkifatli_oturum().c
    for istek, kosul in [("100.000 TL üzeri faturaların proje bazında icmali", "`Matrah` > 100000"),
                         ("Yüz bin liranın üzerindeki faturaların proje bazında icmali", "`Matrah` > 100000"),
                         ("Tevkifatlı faturaların proje bazında icmali", "`Tevkifat` > 0")]:
        c.son_istek = istek
        calistir(c, "icmal_olustur", {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "kosul": kosul}, onayli=True)


def test_yeni_tablo_dosyadaki_sayfanin_ya_da_onceki_maddenin_tablosunun_uzerine_yazmaz():
    o = _tevkifatli_oturum()
    c = o.c
    c.sayfalar["Özet"] = c.sayfalar["Giderler"].head(3).copy()
    c.kaynaklar.setdefault("Özet", c.kaynaklar["Giderler"])
    ozet = c.sayfalar["Özet"].copy()
    prm = {"sayfa": "Giderler", "kirilimlar": ["Proje Kodu"], "hedef_sayfa": "Özet"}
    calistir(c, "icmal_olustur", prm, onayli=True)
    assert c.sayfalar["Özet"].equals(ozet) and "İcmal" in c.sayfalar
    c.madde = "Madde 6"
    calistir(c, "icmal_olustur", {**prm, "hedef_sayfa": "İcmal", "kirilimlar": ["Gider Türü"]}, onayli=True)
    assert "Proje Kodu" in c.sayfalar["İcmal"] and "Gider Türü" in c.sayfalar["İcmal 2"]
    c.son_istek = "Özet sayfası proje bazında yeniden hazırlanacaktır."  # açıkça istenirse üzerine yazılır
    calistir(c, "icmal_olustur", prm, onayli=True)
    assert not c.sayfalar["Özet"].equals(ozet)


def test_gerekceye_maddenin_tamami_yazilmaz():
    c = _tevkifatli_oturum().c
    calistir(c, "satirlari_tasi", {"sayfa": "Giderler", "kosul": "`Gider Türü` == 'Temsil Ağırlama'",
             "hedef_sayfa": "Kabul Edilmeyen", "gerekce": "Temsil-ağırlama giderleri gerekçesiyle birlikte 'Kabul "
             "Edilmeyen' sayfasına taşınacaktır."}, onayli=True)
    assert set(c.sayfalar["Kabul Edilmeyen"]["Gerekçe"]) == {"Temsil-ağırlama giderleri"}
