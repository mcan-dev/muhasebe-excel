"""Test için sahte bir muhasebe Excel'i üretir (gerçek veri içermez).

Kullanım:  python scripts/ornek_veri_olustur.py
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)
CARILER = ["Yıldız Kırtasiye Ltd.", "Anadolu Bilişim A.Ş.", "Konya Temizlik Hizm.",
           "Selçuklu Gıda", "Mevlana Ofis Malz.", "Ege Enerji A.Ş."]
HESAPLAR = {"153": "Ticari Mallar", "255": "Demirbaşlar", "770": "Genel Yönetim Gid.", "740": "Hizmet Üretim Mal."}

satirlar = []
for i in range(1, 61):
    kod = random.choice(list(HESAPLAR))
    tutar = round(random.uniform(250, 25000), 2)
    oran = random.choice([0.01, 0.10, 0.20])
    satirlar.append({
        "Fiş No": f"F{2026}{i:04d}",
        "Tarih": date(2026, 10, 1) + timedelta(days=random.randint(0, 60)),
        "Cari Ünvan": random.choice(CARILER),
        "Hesap Kodu": kod,
        "Hesap Adı": HESAPLAR[kod],
        "Açıklama": random.choice(["Fatura", "Hizmet bedeli", "Malzeme alımı", "Bakım onarım"]),
        "Tutar": tutar,
        "KDV Oranı": oran,
        "Belge Türü": random.choice(["e-Fatura", "e-Arşiv", "Kağıt"]),
        "Kaydeden": random.choice(["ahmet", "ayse", "mehmet"]),
    })
df = pd.DataFrame(satirlar)
df.loc[len(df)] = [None] * len(df.columns)          # boş satır
df = pd.concat([df, df.iloc[[3]]], ignore_index=True)  # tekrar eden satır

hedef = Path(__file__).resolve().parent.parent / "ornek_veriler" / "ornek_muhasebe.xlsx"
hedef.parent.mkdir(exist_ok=True)
df.to_excel(hedef, index=False, sheet_name="Kayıtlar")
print(f"Oluşturuldu: {hedef} ({len(df)} satır)")
