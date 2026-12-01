"""Mutabakat denemesi için sahte bir "karşı taraf cari ekstresi" üretir (gerçek veri içermez).

ornek_muhasebe.xlsx içindeki Anadolu Bilişim A.Ş. kayıtlarından türetilir ve bilerek farklar eklenir:
- 1 faturanın tutarı farklı, 1 faturanın tarihi 10 gün kaymış,
- 1 fatura karşı tarafta yok, karşı tarafta bizde olmayan 1 fatura var,
- Sütun adları, tarih ve tutar yazımı farklı (Türkçe "1.234,56" biçimi).

Kullanım:  python scripts/ornek_ekstre_olustur.py
"""
from pathlib import Path

import pandas as pd

klasor = Path(__file__).resolve().parent.parent / "ornek_veriler"
kayitlar = pd.read_excel(klasor / "ornek_muhasebe.xlsx").dropna(how="all").drop_duplicates()
cari = kayitlar[kayitlar["Cari Ünvan"] == "Anadolu Bilişim A.Ş."].reset_index(drop=True)

ekstre = pd.DataFrame({
    "Belge No": cari["Fiş No"].str.lower(),          # büyük/küçük harf farkı
    "Belge Tarihi": pd.to_datetime(cari["Tarih"]),
    "Açıklama": "Satış faturası",
    "Borç": cari["Tutar"].astype(float),
})
ekstre.loc[1, "Borç"] += 150.00                         # tutar farkı
ekstre.loc[2, "Belge Tarihi"] += pd.Timedelta(days=10)  # tarih farkı
ekstre = ekstre.drop(index=3)                           # karşı tarafta yok
ekstre.loc[len(ekstre) + 10] = ["F20269999", pd.Timestamp("2026-11-28"), "Satış faturası", 4321.00]  # bizde yok

ekstre["Belge Tarihi"] = ekstre["Belge Tarihi"].dt.strftime("%d.%m.%Y")
ekstre["Borç"] = ekstre["Borç"].map(lambda v: f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))

hedef = klasor / "ornek_cari_ekstre_anadolu.xlsx"
ekstre.to_excel(hedef, index=False, sheet_name="Ekstre")
print(f"Oluşturuldu: {hedef} ({len(ekstre)} satır)")
