"""Sayfa yenilenince çalışmanın geri gelmesi: oturum diske kaydedilip aynen geri yüklenir."""
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent / "kabul"))

from conftest import dosya  # noqa: E402

from muhasebe import kayit  # noqa: E402
from muhasebe.oturum import Oturum  # noqa: E402
from muhasebe.tools import calistir  # noqa: E402


def test_oturum_kaydedilip_aynen_geri_yuklenir(tmp_path):
    o = Oturum()
    o.dosya_ekle("giderler_2026.xlsx", dosya("giderler_2026.xlsx"))
    o.dosya_ekle("talimat_yazisi.docx", dosya("talimat_yazisi.docx"))
    o.mesaj("Yazıyı özetle")  # deterministik plan
    o.c.yeni_tur()
    calistir(o.c, "mukerrer_sil", {"sayfa": "Giderler"})
    o.onayla()
    assert kayit.kaydet(o, {"secili_sayfa": "Giderler"}, klasor=tmp_path)

    geri, ek, zaman = kayit.yukle(klasor=tmp_path)
    assert ek["secili_sayfa"] == "Giderler" and zaman is not None
    pd.testing.assert_frame_equal(geri.c.sayfalar["Giderler"], o.c.sayfalar["Giderler"])
    assert len(geri.turlar) == len(o.turlar) and geri.c.plan is not None and len(geri.c.plan.adimlar) == 6
    assert geri.c.islem_kaydi == o.c.islem_kaydi and set(geri.c.belgeler) == set(o.c.belgeler)
    assert geri.geri_al() and len(geri.c.sayfalar["Giderler"]) == 14, "geri alma geçmişi de geri gelmeli"
    assert geri.excel()[:2] == b"PK", "orijinal dosya da kayıtta: Excel çıktısı üretilebilmeli"


def test_kayit_yoksa_veya_bozuksa_bos_baslar(tmp_path):
    assert kayit.yukle(klasor=tmp_path) is None
    (tmp_path / "son_calisma.pkl").write_bytes(b"bozuk")
    assert kayit.yukle(klasor=tmp_path) is None
    kayit.sil(klasor=tmp_path)
    assert not (tmp_path / "son_calisma.pkl").exists()
