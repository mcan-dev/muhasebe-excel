"""İki Excel dosyası: birindeki çok satırlı kişiler diğerinde tek satır; kaynak değişince özet de güncellenir."""
from __future__ import annotations

import subprocess
import sys
import time
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from muhasebe import config, klasor
from muhasebe.agent import Tur
from muhasebe.excel_okuyucu import excel_oku
from muhasebe.oturum import Oturum
from muhasebe.planlayici import dosyalar_arasi_ozet_mi, onerilen_arac
from muhasebe.tools import SoruGerekli, calistir
from muhasebe.yardimci import AracHatasi

A = [("Ahmet Yılmaz", "Yolluk" if i < 6 else "Avans", 100.25 + i) for i in range(10)]
B = [("Ayşe Demir", "Avans", 200.10 + i) for i in range(7)]
ISTEK = "islemler.xlsx dosyasındaki kişileri teke indir, işlemlerini toplayıp ozet.xlsx dosyasına yaz"


@pytest.fixture(autouse=True)
def _kayit(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "KAYIT_KLASORU", tmp_path / "kayit")


def _kaynak(yol: Path, satirlar, sayfa="İşlemler", basliklar=("Tarih", "Ad Soyad", "İşlem Türü", "Tutar")):
    wb = Workbook()
    ws = wb.active
    ws.title = sayfa
    ws.append(list(basliklar))
    for i, s in enumerate(satirlar):
        ws.append([date(2026, 10, 1 + i % 28), *s])
    wb.save(yol)


@pytest.fixture
def k(tmp_path):
    yol = tmp_path / "klasor"
    yol.mkdir()
    _kaynak(yol / "islemler.xlsx", A + B)
    Workbook().save(yol / "ozet.xlsx")
    return yol


def _ac(k, mesaj=ISTEK) -> Oturum:
    o = Oturum()
    o.klasor_sec(k)
    assert o._klasoru_esitle(mesaj) is None
    return o


def _uygula(o, arac, **prm) -> Tur:
    o.c.yeni_tur()
    sonuc = calistir(o.c, arac, prm, onayli=True)
    return o._kaydet(Tur(kullanici="istek", yanit=sonuc))


def _bagla(k, **prm) -> tuple[Oturum, Tur]:
    o = _ac(k)
    return o, _uygula(o, "dosyaya_ozetle", **{"grup_sutunu": "Ad Soyad", "hedef_dosya": "ozet.xlsx", **prm})


def _oku(yol: Path) -> list[dict]:
    return excel_oku(yol.read_bytes(), yol.name)[0][0][1].to_dict("records")


def _hucre_yaz(yol: Path, islem) -> None:
    """Muhasebecinin dosyayı Excel'de değiştirip kaydetmesi."""
    wb = load_workbook(yol)
    islem(wb.worksheets[0])
    time.sleep(0.02)
    wb.save(yol)


def _beklenen(satirlar) -> dict:
    sonuc = {}
    for ad, _, t in satirlar:
        n, toplam = sonuc.get(ad, (0, 0))
        sonuc[ad] = (n + 1, round(toplam + t, 2))
    return sonuc


def _ozet(k) -> dict:
    return {r["Ad Soyad"]: (r["İşlem Sayısı"], round(r["Toplam Tutar"], 2)) for r in _oku(k / "ozet.xlsx")}


# --------------------------------------------------------------------------- Özet
def test_on_ve_yedi_islem_bos_dosyada_iki_satira_iner(k):
    kaynak = (k / "islemler.xlsx").read_bytes()
    o, tur = _bagla(k)
    assert _ozet(k) == _beklenen(A + B) and [v[0] for v in _ozet(k).values()] == [10, 7]
    assert _oku(k / "ozet.xlsx")[0]["Yapılan İşlemler"] == "Yolluk (6), Avans (4)"
    wb = load_workbook(k / "ozet.xlsx")
    assert wb.sheetnames == ["Kişi Özeti", "İşlem Kaydı"]  # boş 'Sheet' kalmaz
    ws = wb["Kişi Özeti"]
    assert [ws.cell(4, c).value for c in (1, 2, 4)] == ["GENEL TOPLAM", "=SUM(B2:B3)", "=SUM(D2:D3)"]
    assert (k / "islemler.xlsx").read_bytes() == kaynak  # kaynak dosyaya dokunulmaz
    assert "ozet.xlsx kaydedildi" in tur.dosya_notu and o.acilacak_dosya() == "ozet.xlsx"


def test_yalniz_baslikli_dosyada_kendi_basliklari_doldurulur(k):
    wb = Workbook()
    ws = wb.active
    ws.append(["PERSONEL LİSTESİ"])
    ws.append(["Personel Adı", "İşlem Adedi", "Toplam", "Onaylayan"])
    wb.save(k / "ozet.xlsx")
    _, tur = _bagla(k)
    ws = load_workbook(k / "ozet.xlsx").worksheets[0]
    satirlar = [[h.value for h in s] for s in ws.iter_rows(min_row=1, max_row=5)]
    assert satirlar[0][0] == "PERSONEL LİSTESİ" and satirlar[1][:4] == ["Personel Adı", "İşlem Adedi", "Toplam", "Onaylayan"]
    b = _beklenen(A + B)
    assert satirlar[2][:3] == ["Ahmet Yılmaz", *b["Ahmet Yılmaz"]] and satirlar[3][:3] == ["Ayşe Demir", *b["Ayşe Demir"]]
    assert satirlar[4][0] == "GENEL TOPLAM" and "Onaylayan" in tur.yanit


def test_iki_dosyada_ayni_sayfa_adi_dosyadaki_adi_degistirmez(k):
    _kaynak(k / "islemler.xlsx", A + B, sayfa="Sayfa1")
    wb = Workbook()
    wb.active.title = "Sayfa1"
    wb.active.append(["Ad Soyad", "İşlem Sayısı", "Toplam Tutar"])
    wb.save(k / "ozet.xlsx")
    o, _ = _bagla(k)
    assert load_workbook(k / "ozet.xlsx").sheetnames[0] == "Sayfa1" and _ozet(k) == _beklenen(A + B)
    _uygula(o, "satir_sil", sayfa="Sayfa1", kosul="`Tutar` < 101")
    assert load_workbook(k / "islemler.xlsx").sheetnames[0] == load_workbook(k / "ozet.xlsx").sheetnames[0] == "Sayfa1"
    assert _ozet(k)["Ahmet Yılmaz"][0] == 9


def test_yazim_farki_ayni_kisi_ama_sicili_farkli_ayni_ad_ayri_kisidir(k):
    _kaynak(k / "islemler.xlsx", [("Ahmet Yılmaz", 11, 10.0), ("AHMET  YILMAZ ", 11, 5.0), ("Ahmet Yılmaz", 22, 7.0),
                                  ("Işıl İnce", 33, 1.0), ("IŞIL İNCE", None, 2.0), (None, None, 4.0)],
            basliklar=("Tarih", "Ad Soyad", "Sicil No", "Tutar"))
    _, tur = _bagla(k)
    assert sorted(r["Toplam Tutar"] for r in _oku(k / "ozet.xlsx")) == [3.0, 4.0, 7.0, 15.0]
    assert "aynı kişi sayıldı" in tur.yanit and "1 satırda ad boş" in tur.yanit


def test_ad_ve_soyad_ayri_sutunlardaysa_yalniz_ada_gore_toplanmaz(k):
    _kaynak(k / "islemler.xlsx", [("Ahmet", "Yılmaz", 10.0), ("Ahmet", "Kaya", 5.0), ("Ahmet", "Kaya", 1.0)],
            basliklar=("Tarih", "Adı", "Soyadı", "Tutar"))
    _bagla(k)
    assert {r["Ad Soyad"]: r["Toplam Tutar"] for r in _oku(k / "ozet.xlsx")} == {"Ahmet Yılmaz": 10.0, "Ahmet Kaya": 6.0}


def test_hedef_belli_degilse_sorulur_olmayan_dosya_uydurulmaz(k):
    Workbook().save(k / "baska.xlsx")
    o = _ac(k, ISTEK + " baska.xlsx")
    with pytest.raises(SoruGerekli):
        calistir(o.c, "dosyaya_ozetle", {"grup_sutunu": "Ad Soyad"}, onayli=True)
    with pytest.raises(SoruGerekli, match="bulamadım"):
        calistir(o.c, "dosyaya_ozetle", {"grup_sutunu": "Ad Soyad", "hedef_dosya": "yok.xlsx"}, onayli=True)


def test_dosya_adi_verilmeden_iki_excel_denince_ikisi_de_acilir(k):
    o = _ac(k, "birinci excelde kişilerin işlemleri ayrı satırlarda, kişileri teke indirip toplamlarını diğer excele yaz")
    calistir(o.c, "dosyaya_ozetle", {"grup_sutunu": "Ad Soyad"}, onayli=True)
    assert o.c.baglantilar[0]["hedef"] == "ozet.xlsx"


@pytest.mark.parametrize("istek, evet", [
    (ISTEK, True), ("kişileri teke indirip toplamlarını diğer excele yaz", True),
    ("islemler.xlsx dosyasını kişi bazında ozet.xlsx dosyasına özetle", True),
    ("islemler dosyasındaki işlemleri kişi bazında toplayıp ozet dosyasına aktar", True),
    ("Kişi bazında icmal hazırla", False), ("giderler dosyasına kişi bazında icmal ekle", False),
    ("Temsil giderlerini Kabul Edilmeyen sayfasına aktar", False), ("İki exceli fatura no bazında karşılaştır", False),
    ("giderler_2026.xlsx dosyasındaki mükerrer kayıtları sil", False)])
def test_istek_dogru_araca_yonlenir(istek, evet):
    assert dosyalar_arasi_ozet_mi(istek) is evet and (onerilen_arac(istek) == "dosyaya_ozetle") is evet


# --------------------------------------------------------------------------- Eşitleme
def test_kaynak_excelde_degisince_ozet_kendiliginden_guncellenir(k):
    o, _ = _bagla(k)
    assert o.baglantilari_yokla() == []  # değişiklik yokken iş yapılmaz
    _hucre_yaz(k / "islemler.xlsx", lambda ws: [ws.append([date(2026, 11, 1), "Can Er", "Avans", 50.0]),
                                                ws.append([date(2026, 11, 1), "Ayşe Demir", "Avans", 1000.0])])
    notlar = " ".join(o.baglantilari_yokla())
    assert _ozet(k) == _beklenen(A + B + [("Can Er", "", 50.0), ("Ayşe Demir", "", 1000.0)])
    assert "yeniden hesaplandı" in notlar and "ozet.xlsx kaydedildi" in notlar and o.baglantilari_yokla() == []


def test_asistanin_kaynakta_yaptigi_degisiklik_ve_geri_alma_iki_dosyaya_da_yansir(k):
    bos = (k / "ozet.xlsx").read_bytes()
    o, _ = _bagla(k)
    ilk = _ozet(k)
    tur = _uygula(o, "satir_sil", sayfa="İşlemler", kosul="`Ad Soyad` == 'Ayşe Demir'")
    assert list(_ozet(k)) == ["Ahmet Yılmaz"] and "🔗" in tur.dosya_notu
    o.geri_al_turu()
    assert _ozet(k) == ilk and len(_oku(k / "islemler.xlsx")) == 17
    o.geri_al_turu()
    assert (k / "ozet.xlsx").read_bytes() == bos and not o.c.baglantilar


def test_baglanti_yeni_iste_ve_uygulama_kapaliyken_de_surer(k):
    _bagla(k)
    _hucre_yaz(k / "islemler.xlsx", lambda ws: ws.append([date(2026, 11, 1), "Can Er", "Avans", 50.0]))
    o = Oturum()  # uygulama yeniden açıldı / 'Yeni iş başlat'
    o.klasor_sec(k)
    assert o.c.baglantilar and o.baglantilari_yokla()
    assert _ozet(k)["Can Er"] == (1, 50.0)
    assert not o.acik and not o.c.sayfalar  # eşitleme için açılan dosyalar sohbete karışmaz
    assert o.baglantilari_yokla() == []
    kayit = load_workbook(k / "ozet.xlsx")["İşlem Kaydı"]
    assert kayit.max_row == 2  # önceki kayıt korunur


def test_ozete_elle_eklenen_not_sutunu_kisiyle_birlikte_korunur(k):
    o, _ = _bagla(k)
    def not_ekle(ws):
        ws.cell(1, 5).value = "Not"
        ws.cell(3, 5).value = "izinli"  # Ayşe Demir
    _hucre_yaz(k / "ozet.xlsx", not_ekle)
    _hucre_yaz(k / "islemler.xlsx", lambda ws: ws.append([date(2026, 11, 1), "Ali Ak", "Avans", 50.0]))
    o.baglantilari_yokla()
    satirlar = {r["Ad Soyad"]: r for r in _oku(k / "ozet.xlsx")}
    assert satirlar["Ayşe Demir"]["Not"] == "izinli" and satirlar["Ali Ak"]["İşlem Sayısı"] == 1 and len(satirlar) == 3
    ws = load_workbook(k / "ozet.xlsx")["Kişi Özeti"]
    assert [ws.cell(5, c).value for c in (1, 2, 4)] == ["GENEL TOPLAM", "=SUM(B2:B4)", "=SUM(D2:D4)"]


def test_ozet_excelde_acikken_beklenir_kapaninca_yazilir(k, monkeypatch):
    o, _ = _bagla(k)
    gercek_yaz, gercek_kilit = klasor.guvenli_yaz, klasor.kilitli_mi
    def yaz(yol, veri):
        if Path(yol).name == "ozet.xlsx":
            raise klasor.DosyaKilitli(str(yol))
        gercek_yaz(yol, veri)
    monkeypatch.setattr(klasor, "guvenli_yaz", yaz)
    monkeypatch.setattr(klasor, "kilitli_mi", lambda yol: Path(yol).name == "ozet.xlsx")
    _hucre_yaz(k / "islemler.xlsx", lambda ws: ws.append([date(2026, 11, 1), "Can Er", "Avans", 50.0]))
    assert "kaydedilemedi" in " ".join(o.baglantilari_yokla()) and "Can Er" not in _ozet(k)
    assert o.baglantilari_yokla() == []  # uyarı yinelenmez
    monkeypatch.setattr(klasor, "guvenli_yaz", gercek_yaz)
    monkeypatch.setattr(klasor, "kilitli_mi", gercek_kilit)
    assert "kaydedildi" in " ".join(o.baglantilari_yokla()) and _ozet(k)["Can Er"] == (1, 50.0)


@pytest.mark.skipif(sys.platform != "win32", reason="Windows dosya kilidi")
def test_gercek_dosya_kilidi_taninir(k):
    kod = ("import ctypes,sys,time\nh=ctypes.windll.kernel32.CreateFileW(sys.argv[1],0xC0000000,1,None,3,0,None)\n"
           "print('hazir',flush=True)\nsys.stdin.readline()\n")
    p = subprocess.Popen([sys.executable, "-c", kod, str(k / "ozet.xlsx")], stdin=subprocess.PIPE,
                         stdout=subprocess.PIPE, text=True)
    try:
        p.stdout.readline()
        assert klasor.kilitli_mi(k / "ozet.xlsx") and not klasor.kilitli_mi(k / "islemler.xlsx")
    finally:
        p.communicate("\n")
    assert not klasor.kilitli_mi(k / "ozet.xlsx")


def test_kaynakta_sutun_silinirse_ozet_bozulmaz_uyarilir(k):
    o, _ = _bagla(k)
    ilk = _ozet(k)
    _hucre_yaz(k / "islemler.xlsx", lambda ws: setattr(ws.cell(1, 4), "value", "Bedel"))
    assert "güncellenemedi" in " ".join(o.baglantilari_yokla()) and _ozet(k) == ilk


def test_yarim_yazilmis_dosya_okunmaz(k):
    o, _ = _bagla(k)
    tam = (k / "islemler.xlsx").read_bytes()
    (k / "islemler.xlsx").write_bytes(tam[: len(tam) // 2])
    o.baglantilari_yokla()
    assert len(o.c.sayfalar["İşlemler"]) == 17 and len(_ozet(k)) == 2


def test_baglanti_kaldirilinca_ozet_artik_degismez(k):
    o, _ = _bagla(k)
    ilk = _ozet(k)
    tur = o.mesaj("dosyalar arasındaki bağlantıyı kaldır")
    assert "kaldırıldı" in tur.yanit and not o.c.baglantilar
    _hucre_yaz(k / "islemler.xlsx", lambda ws: ws.append([date(2026, 11, 1), "Can Er", "Avans", 50.0]))
    assert o.baglantilari_yokla() == [] and _ozet(k) == ilk
    yeni = Oturum()
    yeni.klasor_sec(k)
    assert not yeni.c.baglantilar


def test_iki_dosya_birbirinin_ozeti_olamaz(k):
    o, _ = _bagla(k)
    with pytest.raises(AracHatasi, match="birbirinin özeti"):
        calistir(o.c, "dosyaya_ozetle", {"grup_sutunu": "Ad Soyad", "sayfa": "Kişi Özeti",
                                         "hedef_dosya": "islemler.xlsx"}, onayli=True)


def test_ayni_istek_ikinci_kez_ayni_sayfayi_gunceller(k):
    o, _ = _bagla(k)
    _uygula(o, "dosyaya_ozetle", grup_sutunu="Ad Soyad", hedef_dosya="ozet.xlsx")
    assert len(o.c.baglantilar) == 1 and _ozet(k) == _beklenen(A + B)
    assert load_workbook(k / "ozet.xlsx").sheetnames == ["Kişi Özeti", "İşlem Kaydı"]


def test_sonradan_acilan_dosya_onceki_islem_geri_alininca_kaybolmaz(k):
    _kaynak(k / "digerleri.xlsx", B, sayfa="Diğerleri")
    o = Oturum()
    o.klasor_sec(k)
    o._klasoru_esitle("islemler.xlsx")
    _uygula(o, "sirala", sayfa="İşlemler", sutunlar=["Tutar"], azalan=True)
    o._klasoru_esitle("digerleri.xlsx")
    ilk = (k / "digerleri.xlsx").read_bytes()
    o.geri_al_turu()
    assert "Diğerleri" in o.c.sayfalar and (k / "digerleri.xlsx").read_bytes() == ilk


def test_eski_kayitli_calisma_acilir():
    import pickle
    o = Oturum()
    del o.c.__dict__["baglantilar"], o.c.__dict__["sayfa_dosyasi"]
    assert pickle.loads(pickle.dumps(o)).c.baglantilar == []


# --------------------------------------------------------------------------- Örnek klasörler
def _ornekler(hedef):
    sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "scripts"))
    import iki_dosya_ornekleri_olustur as orn
    return orn, orn.olustur(hedef)


@pytest.mark.parametrize("no, grup", [(0, "Firma"), (1, "Ad Soyad"), (2, "Adı"), (4, "Ad Soyad"), (5, "Ad Soyad"),
                                      (6, "Ad Soyad")])
def test_ornek_klasorlerin_beklenen_sonuclari(tmp_path, no, grup):
    orn, beklenen = _ornekler(tmp_path)
    ad, _, istek, *_ = orn.ORNEKLER[no]
    o = _ac(tmp_path / ad, istek)
    assert onerilen_arac(istek) == "dosyaya_ozetle"
    _uygula(o, "dosyaya_ozetle", grup_sutunu=grup)
    satirlar = _oku(tmp_path / ad / o.c.baglantilar[0]["hedef"])
    bulunan = sorted([float(v) for s, v in r.items() if isinstance(v, (int, float)) and "Sicil" not in s] for r in satirlar)
    assert bulunan == sorted([float(x) for x in v] for v in beklenen[ad].values())


def test_yazida_anilan_ikinci_excel_de_acilir(tmp_path):
    orn, _ = _ornekler(tmp_path)
    o = Oturum()
    o.klasor_sec(tmp_path / "4_yaziyla")
    tur = o.mesaj(orn.ORNEKLER[3][2])
    assert o.bekleyen and {"gorevler.xlsx", "bakanliga_gidecek.xlsx"} <= set(o.acik) and o.ana_dosya == "gorevler.xlsx"
    assert [onerilen_arac(a.istek) for a in o.plan.adimlar] == ["mukerrer_sil", "dosyaya_ozetle"], tur.yanit


def test_ayni_istek_tekrarlaninca_kaynak_dosyaya_yazilmaz(k):
    kaynak = (k / "islemler.xlsx").read_bytes()
    o, _ = _bagla(k)
    _uygula(o, "dosyaya_ozetle", grup_sutunu="Ad Soyad", hedef_dosya="ozet.xlsx")
    assert (k / "islemler.xlsx").read_bytes() == kaynak


@pytest.mark.parametrize("ek, cagri", [("", 1), (", ayrıca islemler.xlsx dosyasını tutara göre sırala", 2)])
def test_sonuc_modele_yeniden_yazdirilmaz_ama_ikinci_is_varsa_surer(k, monkeypatch, ek, cagri):
    from types import SimpleNamespace as N
    import ollama
    sayac = []

    def chat(self, **_):
        sayac.append(1)
        f = N(name="dosyaya_ozetle", arguments={"grup_sutunu": "Ad Soyad", "hedef_dosya": "ozet.xlsx"})
        m = {"role": "assistant", "content": "" if len(sayac) == 1 else "Tamam."}
        return N(message=type("M", (dict,), {"tool_calls": [N(function=f)] if len(sayac) == 1 else None,
                                             "content": m["content"]})(m),
                 prompt_eval_count=1, eval_count=1, total_duration=1)
    monkeypatch.setattr(ollama.Client, "chat", chat)
    o = Oturum()
    o.klasor_sec(k)
    tur = o.mesaj(ISTEK + ek)
    assert len(sayac) == cagri
    if not ek:
        assert "Ahmet Yılmaz: 10 işlem, Toplam Tutar 1.047,50" in tur.yanit
