"""Tek adımda rapor tablosu: birleştir → tanım sayfalarından ad getir → süz → özetle/listele → şablona uydur.

Bakanlık/üst birim yazılarında istenen tabloların çoğu bu kalıptadır. Küçük yerel modellerin uzun
araç zincirlerinde hata yapma ihtimali yüksek olduğu için hepsi tek, deterministik bir araçta toplanmıştır.
Model bir sütunu tanım sayfasından getirmeyi unutursa, ortak anahtar sütunu üzerinden otomatik getirilir.
"""
from __future__ import annotations

from typing import Any

import pandas as pd

from . import ifade
from .calisma import Calisma
from .tools import _ISLEMLER, _STR, _STR_LISTE, _dogal_sira, _sonuc, arac
from .yardimci import (
    AY_ADLARI,
    AracHatasi,
    ascii_anahtar,
    birlesik_anahtar,
    kelimeler,
    kod_sutunu_mu,
    sayiya_cevir,
    sutun_bul,
    tr_sayi,
    tr_sira_anahtari,
)


def _bul(df: pd.DataFrame, ad: str) -> str | None:
    try:
        return sutun_bul(df, ad, es_anlamli=False)
    except AracHatasi:
        return None


def _kapsayan(df: pd.DataFrame, sablon_adi: str, kullanilan: list[str]) -> str | None:
    """Şablon adı bir veri sütununun kelimelerini kapsıyorsa (ör. 'Firma Ünvanı' ⊇ 'Firma') tek adayı döner."""
    hedef = kelimeler(sablon_adi)
    adaylar = [s for s in df.columns if s not in kullanilan and kelimeler(s) and
               (kelimeler(s) <= hedef or hedef <= kelimeler(s))]
    return adaylar[0] if len(adaylar) == 1 else None


def _yakin(df: pd.DataFrame, sablon_adi: str, kullanilan: list[str]) -> str | None:
    """Küçük yazım farkları için (ör. 'KDV Oryani' → 'KDV Oranı') tek yakın sütunu döner."""
    import difflib
    adlar = {ascii_anahtar(s): s for s in df.columns if s not in kullanilan}
    yakin = difflib.get_close_matches(ascii_anahtar(sablon_adi), list(adlar), n=2, cutoff=0.85)
    return adlar[yakin[0]] if len(yakin) == 1 else None


def _ad_getir(df: pd.DataFrame, tanim: pd.DataFrame, anahtar: dict[str, str], getir: list[str],
              tanim_adi: str) -> tuple[pd.DataFrame, str]:
    sol = [sutun_bul(df, k) for k in anahtar]
    sag = [sutun_bul(tanim, v, tanim_adi) for v in anahtar.values()]
    getir = [sutun_bul(tanim, g, tanim_adi) for g in getir] or [s for s in tanim.columns if s not in sag]
    getir = [g for g in getir if g not in sag and _bul(df, g) is None]
    if not getir:
        return df, ""
    t = tanim[sag + getir].copy()
    t["__k"] = birlesik_anahtar(t, sag)
    t = t.drop_duplicates("__k")[["__k"] + getir]
    sonuc = df.copy()
    sonuc["__k"] = birlesik_anahtar(df, sol)
    sonuc = sonuc.merge(t, on="__k", how="left").drop(columns="__k")
    eksik = int(sonuc[getir[0]].isna().sum())
    not_ = f"'{tanim_adi}' sayfasından {', '.join(getir)} getirildi ({', '.join(sol)} ile eşleştirerek)"
    if eksik:
        not_ += f"; UYARI: {eksik} satırın karşılığı bulunamadı (boş kaldı)"
    return sonuc, not_


def _kodun_adi(kod: str, df: pd.DataFrame, c: Calisma) -> str | None:
    """'Birim Kodu' → 'Birim Adı' (veride ya da bir tanım sayfasında varsa)."""
    if not kelimeler(kod) & {"kod", "kodu"}:
        return None
    hedef = (kelimeler(kod) - {"kod", "kodu"}) | {"adi"}
    if len(hedef) < 2:
        return None
    return next((s for t in (df, *c.sayfalar.values()) for s in t.columns if kelimeler(s) == hedef), None)


def _otomatik_getir(df: pd.DataFrame, gerekli: list[str], c: Calisma, kaynaklar: list[str]) -> tuple[pd.DataFrame, list[str]]:
    """Veride olmayan sütunları, ortak anahtar sütunu olan başka bir sayfadan getirir."""
    notlar = []
    for ad in gerekli:
        if not ad or _bul(df, ad) is not None:
            continue
        for sayfa, tanim in c.sayfalar.items():
            if sayfa in kaynaklar or _bul(tanim, ad) is None:
                continue
            ortak = [s for s in tanim.columns if s != _bul(tanim, ad) and _bul(df, s) is not None]
            # Kod/no içeren ortak sütunları tercih et
            ortak.sort(key=lambda s: not any(k in ascii_anahtar(s) for k in ("kod", "no", "numara", "vkn")))
            if not ortak:
                continue
            anahtar = ortak[0]
            if tanim[anahtar].duplicated().any():
                continue
            df, not_ = _ad_getir(df, tanim, {_bul(df, anahtar): anahtar}, [ad], sayfa)
            if not_:
                notlar.append(not_ + " [otomatik]")
            break
    return df, notlar


@arac(
    "rapor_olustur",
    "ANA RAPOR ARACI. Bakanlık/üst yazılarında istenen tabloları TEK ADIMDA yeni sayfaya hazırlar: "
    "kaynak sayfaları alt alta birleştirir → tanım sayfalarından ad getirir (ör. Birim Kodu → Birim Adı) → "
    "koşulla süzer → gruplayıp özetler (satirlar verilirse) veya satır satır listeler (satirlar verilmezse) → "
    "sıralar → sütunları yeniden adlandırır → sıra no ekler → şablondaki sütun sırasına dizer → toplam satırı ekler. "
    "Örnek icmal: kaynak_sayfalar=['Ekim','Kasım'], satirlar=['Birim Adı','Ekonomik Kod','Ekonomik Kod Adı'], "
    "degerler=['Tutar'], sutunlara_ac='Ay' (her kaynak sayfa bir sütun olur), toplam_sutunu=true, "
    "sutun_adlari={'Birim Adı':'Harcama Birimi'}, sira_no=true, toplam_satiri=true. "
    "Örnek liste: satirlar verme, kosul='`Tutar` >= 10000', sutun_sirasi=['Fiş No','Tarih','Birim Adı','Tutar'], "
    "siralama=['Tarih'].",
    {
        "hedef_sayfa": {"type": "string", "description": "Yeni sayfanın adı (en fazla 31 karakter)"},
        "kaynak_sayfalar": {**_STR_LISTE, "description": "Veri sayfaları; birden fazlaysa alt alta birleşir"},
        "ad_getir": {"type": "array", "description": "Tanım sayfalarından sütun getirme. Örn. [{\"sayfa\": "
                     "\"Birimler\", \"anahtar\": {\"Birim Kodu\": \"Birim Kodu\"}, \"sutunlar\": [\"Birim Adı\"]}]. "
                     "Verilmezse eksik sütunlar ortak kod sütunu üzerinden otomatik getirilir.",
                     "items": {"type": "object"}},
        "kosul": {"type": "string", "description": "Süzme koşulu (formül dili)"},
        "satirlar": {**_STR_LISTE, "description": "Gruplama sütunları. Verilmezse ayrıntılı liste üretilir."},
        "degerler": {**_STR_LISTE, "description": "Toplanacak/hesaplanacak sütunlar"},
        "islem": {"type": "string", "enum": list(_ISLEMLER), "description": "Varsayılan topla"},
        "sutunlara_ac": {"type": "string", "description": "Değerleri yan yana sütunlara açılacak sütun (ör. 'Ay'). "
                         "Veride yoksa ve birden fazla kaynak sayfa varsa sayfa adları kullanılır."},
        "toplam_sutunu": {"type": "string", "description": "Yan yana sütunların toplamı için sütun adı, ör. 'Toplam'"},
        "siralama": {**_STR_LISTE, "description": "Sıralama sütunları (varsayılan: gruplama sütunları)"},
        "azalan": {"type": "boolean"},
        "sutun_adlari": {"type": "object", "description": "Yeniden adlandırma: {eski ad: şablondaki ad}"},
        "sira_no": {"type": "boolean", "description": "Başa 'Sıra No' sütunu ekler"},
        "sutun_sirasi": {**_STR_LISTE, "description": "Son sütun listesi ve sırası (şablondaki başlıklar)"},
        "toplam_satiri": {"type": "boolean", "description": "En alta genel toplam satırı"},
        "kaynak_sutunu_adi": {"type": "string", "description": "Her satırın hangi sayfadan geldiğini yazar (ör. 'Ay')"},
        "bos_sutunlar": {**_STR_LISTE, "description": "Şablonda olup veride karşılığı olmadığı için bilerek boş "
                         "bırakılacak sütunlar"},
    },
    ["hedef_sayfa", "kaynak_sayfalar"],
)
def rapor_olustur(
    c: Calisma, hedef_sayfa: str, kaynak_sayfalar: list[str], ad_getir: list[dict] | None = None,
    kosul: str | None = None, satirlar: list[str] | None = None, degerler: list[str] | None = None,
    islem: str = "topla", sutunlara_ac: str | None = None, toplam_sutunu: Any = None,
    siralama: list[str] | None = None, azalan: bool = False, sutun_adlari: dict[str, str] | None = None,
    sira_no: bool = False, sutun_sirasi: list[str] | None = None, toplam_satiri: bool = False,
    kaynak_sutunu_adi: str | None = None, bos_sutunlar: list[str] | None = None,
) -> str:
    if isinstance(kaynak_sayfalar, str):
        kaynak_sayfalar = [kaynak_sayfalar]
    adlar = [c.sayfa_adi(s) for s in kaynak_sayfalar]
    notlar: list[str] = []
    satirlar = [s for s in (satirlar or []) if s]
    degerler = [s for s in (degerler or []) if s]
    sutun_adlari = dict(sutun_adlari or {})
    sablon = [s for s in (sutun_sirasi or []) if s]
    bos_izinli = {ascii_anahtar(s) for s in (bos_sutunlar or [])}
    ters_adlar = {v: k for k, v in sutun_adlari.items()}
    sira_adi = next((s for s in sablon if ascii_anahtar(s) in ("sirano", "sira", "sirasayisi", "no")), None)
    if sira_no and not sira_adi:
        sira_adi = "Sıra No"
    if toplam_sutunu is True:
        toplam_sutunu = "Toplam"

    # 1) Kaynakları birleştir. Şablonda kaynak sayfa adları (Ekim, Kasım...) sütun olarak isteniyorsa
    #    her sayfa yan yana bir sütun olur.
    ilk = c.sayfalar[adlar[0]]
    kaynak_adi = kaynak_sutunu_adi
    sablon_anahtar = {ascii_anahtar(s) for s in sablon}
    if not sutunlara_ac and len(adlar) > 1 and all(ascii_anahtar(a) in sablon_anahtar for a in adlar):
        sutunlara_ac = kaynak_adi or "Dönem"
        notlar.append(f"şablondaki {', '.join(adlar)} sütunları için her sayfa ayrı sütun yapıldı")
    if sutunlara_ac and len(adlar) > 1 and _bul(ilk, sutunlara_ac) is None and not kaynak_adi:
        kaynak_adi = sutunlara_ac
    parcalar = []
    for ad in adlar:
        df = c.sayfalar[ad].copy()
        if kaynak_adi:
            df.insert(0, kaynak_adi, ad)
        parcalar.append(df)
    df = pd.concat(parcalar, ignore_index=True) if len(parcalar) > 1 else parcalar[0].copy()
    if len(adlar) > 1:
        notlar.append(f"{', '.join(adlar)} birleştirildi ({len(df)} satır)")

    # Şablonda ay adları varsa ve veride yoksa tarih sütunundan ay çıkar
    aylar_sablonda = [s for s in sablon if s in AY_ADLARI and _bul(df, s) is None]
    if not sutunlara_ac and len(aylar_sablonda) >= 2:
        tarih_s = next((s for s in df.columns if pd.api.types.is_datetime64_any_dtype(df[s])), None)
        if tarih_s is not None:
            df["Ay"] = df[tarih_s].dt.month.map(lambda m: AY_ADLARI[int(m) - 1] if pd.notna(m) else None)
            sutunlara_ac = "Ay"
            notlar.append(f"aylar '{tarih_s}' sütunundan çıkarıldı")

    # 2) Tanım sayfalarından ad getir
    for istek in ad_getir or []:
        tanim_adi = c.sayfa_adi(istek.get("sayfa"))
        anahtar = istek.get("anahtar") or {}
        if not anahtar:
            raise AracHatasi("ad_getir içinde 'anahtar' verin: {\"Birim Kodu\": \"Birim Kodu\"}")
        if all(_bul(df, k) is None for k in anahtar) and all(_bul(df, v) is not None for v in anahtar.values()):
            anahtar = {v: k for k, v in anahtar.items()}
        getir = istek.get("sutunlar") or []
        if isinstance(getir, str):
            getir = [getir]
        df, not_ = _ad_getir(df, c.sayfalar[tanim_adi], anahtar, getir, tanim_adi)
        if not_:
            notlar.append(not_)
    # 'Birim Kodu' → 'Harcama Birimi' gibi, kod olmayan bir başlığa kod sütunu verilmişse adı olan sütunu kullan
    for kod, baslik in list(sutun_adlari.items()):
        ad_s = _kodun_adi(kod, df, c) if "kod" not in ascii_anahtar(baslik) else None
        if ad_s is None or ad_s in sutun_adlari:
            continue
        sutun_adlari = {(ad_s if k == kod else k): v for k, v in sutun_adlari.items()}
        ters_adlar[baslik] = ad_s
        satirlar = list(dict.fromkeys(ad_s if ascii_anahtar(s) == ascii_anahtar(kod) else s for s in satirlar))
        siralama = [ad_s if ascii_anahtar(s) == ascii_anahtar(kod) else s for s in siralama] if siralama else siralama
        notlar.append(f"'{baslik}' için '{kod}' yerine '{ad_s}' kullanıldı")
    gerekli = satirlar + degerler + (siralama or []) + [ters_adlar.get(s, s) for s in sablon
                                                        if s not in (sira_adi, toplam_sutunu)]
    df, oto = _otomatik_getir(df, gerekli, c, adlar)
    notlar += oto

    # 3) Süz
    if kosul:
        m = ifade.maske(df, kosul, hedef_sayfa)
        notlar.append(f"koşula uyan {int(m.sum())} / {len(df)} satır alındı")
        df = df[m]

    # 4) Özetle veya listele
    deger_s = [sutun_bul(df, d, "kaynak") for d in degerler]
    para = list(deger_s)
    if sutunlara_ac and sablon and deger_s:
        ac = _bul(df, sutunlara_ac)
        if ac is not None:
            ac_degerleri = {ascii_anahtar(str(v)) for v in df[ac].dropna().unique()}
            deger_sablonda = any(ascii_anahtar(sutun_adlari.get(d, d)) in sablon_anahtar for d in deger_s)
            if deger_sablonda and not (ac_degerleri & sablon_anahtar):
                notlar.append(f"şablonda '{ac}' değerleri ayrı sütun olarak istenmediği için sutunlara_ac yok sayıldı")
                sutunlara_ac = None
    if satirlar and not degerler and not sutunlara_ac:
        # Değer verilmeden gruplama istenmiş: aslında sütun listesi isteniyor → ayrıntılı liste
        if not sablon:
            sablon = list(satirlar)
        notlar.append("değer sütunu verilmediği için gruplama yapılmadı, ayrıntılı liste hazırlandı")
        satirlar = []
    gruplu = bool(satirlar) or bool(sutunlara_ac)
    if gruplu:
        if not deger_s:
            raise AracHatasi("Gruplama/özet için 'degerler' verin (ör. ['Tutar (KDV Hariç)']).")
        deger_s = list(dict.fromkeys(deger_s))
        grup = list(dict.fromkeys(g for g in (sutun_bul(df, s, "kaynak") for s in satirlar) if g not in deger_s))
        acilan = sutun_bul(df, sutunlara_ac, "kaynak") if sutunlara_ac else None
        acilan_degerler = {ascii_anahtar(str(v)) for v in df[acilan].dropna().unique()} if acilan else set()
        if not toplam_sutunu and acilan:
            toplam_sutunu = next((s for s in sablon if "toplam" in ascii_anahtar(s) and _bul(df, ters_adlar.get(s, s))
                                  is None and ascii_anahtar(s) not in acilan_degerler), None)
        # Şablonda olup gruplamada unutulan sütunları (ör. Ekonomik Kod) gruba kat
        for s in sablon:
            kaynak_ad = _bul(df, ters_adlar.get(s, s))
            if (kaynak_ad is None or kaynak_ad in grup or kaynak_ad in deger_s or kaynak_ad == acilan
                    or s in (sira_adi, toplam_sutunu) or ascii_anahtar(s) in acilan_degerler):
                continue
            grup.append(kaynak_ad)
            notlar.append(f"'{kaynak_ad}' gruplamaya eklendi (şablonda var)")
        if not grup:
            raise AracHatasi("Gruplama sütunu yok: 'satirlar' verin (ör. ['Birim Adı']).")
        # Grup sütunlarını şablon sırasına diz
        sablon_sira = {_bul(df, ters_adlar.get(s, s)): i for i, s in enumerate(sablon)}
        ilk_sira = {g: i for i, g in enumerate(grup)}
        grup = sorted(grup, key=lambda g: sablon_sira.get(g, len(sablon) + ilk_sira[g]))
        if islem not in _ISLEMLER:
            raise AracHatasi(f"Bilinmeyen işlem '{islem}'. Geçerli: {', '.join(_ISLEMLER)}")
        fonk = _ISLEMLER[islem]
        if fonk in ("sum", "mean", "max", "min"):
            for d in deger_s:
                df[d] = sayiya_cevir(df[d])
        df = df[~df[grup].isna().all(axis=1)]
        if acilan:
            if len(deger_s) > 1:
                notlar.append(f"NOT: yan yana sütunlarda tek değer gösterilebildiği için sadece '{deger_s[0]}' "
                              f"kullanıldı ({', '.join(deger_s[1:])} dahil edilmedi)")
                deger_s = deger_s[:1]
            tablo = pd.pivot_table(df, index=grup, columns=acilan, values=deger_s[0], aggfunc=fonk, fill_value=0)
            tablo = tablo[_dogal_sira(df[acilan], list(tablo.columns))]
            tablo.columns = [str(s) for s in tablo.columns]
            para = list(tablo.columns)
            if toplam_sutunu:
                tablo[toplam_sutunu] = tablo[para].sum(axis=1)
                para.append(toplam_sutunu)
            df = tablo.reset_index()
        else:
            df = df.groupby(grup, dropna=False)[deger_s].agg(fonk).reset_index()
            if islem in ("say", "farkli_say"):
                para = []
        sirala = [_bul(df, s) for s in (siralama or grup)]
        if None in sirala:
            notlar.append("özet tabloda olmayan sıralama sütunları yok sayıldı")
            sirala = [s for s in sirala if s is not None] or list(grup)
    else:
        sirala = [sutun_bul(df, s, "rapor") for s in (siralama or [])]
    if sirala:
        df = df.sort_values(sirala, ascending=not azalan, kind="stable", key=tr_sira_anahtari)
    df = df.reset_index(drop=True)

    # 5) Adlandır, sıra no, sütun sırası
    if sutun_adlari:
        eslesme = {}
        for k, v in sutun_adlari.items():
            gercek = _bul(df, k)
            if gercek is not None and gercek != v:
                if v in df.columns:
                    raise AracHatasi(f"'{gercek}' sütununun adı '{v}' yapılamaz: '{v}' adlı bir sütun zaten var. "
                                     "sutun_adlari'nda sadece adı gerçekten değişecek sütunları yaz.")
                eslesme[gercek] = v
        df = df.rename(columns=eslesme)
        para = [eslesme.get(p, p) for p in para]
    if sira_adi:
        df.insert(0, sira_adi, range(1, len(df) + 1))
    if sablon:
        son, bos, eksik = [], [], []
        for s in sablon:
            yeni_ad = sutun_adlari.get(s) or next((v for k, v in sutun_adlari.items() if ascii_anahtar(k) ==
                                                    ascii_anahtar(s)), None)
            if _bul(df, s) is None and yeni_ad and _bul(df, yeni_ad) is not None:
                # Şablonda eski adla anılan sütun yeniden adlandırılmış: yeni adıyla kullan
                son.append(_bul(df, yeni_ad))
                continue
            gercek = _bul(df, s) or _bul(df, ters_adlar.get(s, s)) or _kapsayan(df, s, son)
            if gercek is None and (gercek := _yakin(df, s, son)) is not None:
                notlar.append(f"şablondaki '{s}' için '{gercek}' sütunu kullanıldı")
                son.append(gercek)
                continue
            if gercek is None:
                if ascii_anahtar(s) in bos_izinli:
                    df[s] = None
                    bos.append(s)
                    gercek = s
                else:
                    eksik.append(s)
                    continue
            elif gercek != s:
                df = df.rename(columns={gercek: s})
                para = [s if p == gercek else p for p in para]
                gercek = s
            son.append(gercek)
        if eksik:
            raise AracHatasi(
                f"Şablondaki şu sütunlar için veri bulunamadı: {', '.join(eksik)}. Rapordaki sütunlar: "
                f"{', '.join(map(str, df.columns))}. Bunları sutun_adlari ile eşle (ör. {{'Birim Adı': "
                f"'Harcama Birimi'}}), aylar için sutunlara_ac kullan, ya da bilerek boş kalacaksa bos_sutunlar'a yaz."
            )
        df = df[son]
        if bos:
            notlar.append(f"boş bırakılan sütunlar: {', '.join(bos)}")

    # 6) Yaz, biçimle, toplam
    if c.madde:  # yazıdaki madde onaydan sonra ayrıca sorulmadan uygulanır: var olan sayfanın üzerine yazma
        hedef_sayfa = c.yeni_tablo_adi(hedef_sayfa, "Rapor")
    hedef = c.yaz(hedef_sayfa, df)
    para = [p for p in para if p in df.columns and pd.api.types.is_numeric_dtype(df[p])]
    c.bicimler[hedef] = {p: "para" for p in para}
    for s in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[s]):
            c.bicimler[hedef][s] = "tarih"
    if toplam_satiri and not para:
        para = [s for s in df.columns if pd.api.types.is_numeric_dtype(df[s]) and s != sira_adi
                and not kod_sutunu_mu(s) and "oran" not in ascii_anahtar(s)]
    if toplam_satiri and para:
        c.toplamlar[hedef] = {"sutunlar": para, "etiket": "GENEL TOPLAM"}
        toplamlar = c.toplam_satiri(hedef) or {}
        notlar.append("genel toplam: " + ", ".join(f"{k} = {tr_sayi(toplamlar[k])}" for k in para))
    else:
        c.toplamlar.pop(hedef, None)
    return _sonuc(c, hedef, "Rapor hazırlandı. " + "; ".join(notlar) + ".", onizleme=3)


@arac(
    "sorgula",
    "SORU CEVAPLAMAK İÇİN: hiçbir sayfayı değiştirmeden hesap yapar ve sonucu metin olarak döner. Örn. 'Kasım'da "
    "en çok harcayan birim?' → kaynak_sayfalar=['Kasım'], satirlar=['Birim Adı'], degerler=['Tutar'], "
    "siralama=['Tutar'], azalan=true. satirlar verilmezse koşula uyan satırları ve toplamları gösterir.",
    {"kaynak_sayfalar": _STR_LISTE, "kosul": _STR, "satirlar": _STR_LISTE, "degerler": _STR_LISTE,
     "islem": {"type": "string", "enum": list(_ISLEMLER)}, "siralama": _STR_LISTE, "azalan": {"type": "boolean"},
     "ilk_n": {"type": "integer", "description": "Gösterilecek satır sayısı (varsayılan 15)"}},
    ["kaynak_sayfalar"],
    degistirir=False,
)
def sorgula(c: Calisma, kaynak_sayfalar: list[str], kosul: str | None = None, satirlar: list[str] | None = None,
            degerler: list[str] | None = None, islem: str = "topla", siralama: list[str] | None = None,
            azalan: bool = False, ilk_n: int = 15) -> str:
    gecici = c.kopya()
    rapor_olustur(gecici, "Sorgu Sonucu", kaynak_sayfalar, kosul=kosul, satirlar=satirlar, degerler=degerler,
                  islem=islem, siralama=siralama, azalan=azalan)
    df = gecici.sayfalar["Sorgu Sonucu"]
    n = max(1, min(int(ilk_n), 50))
    with pd.option_context("display.max_columns", 20, "display.width", 250, "display.max_colwidth", 40,
                           "display.float_format", tr_sayi):
        govde = df.head(n).to_string(index=False)
    satirlar_metni = [f"Sonuç: {len(df)} satır (ilk {min(n, len(df))} gösteriliyor)", govde]
    for d in degerler or []:
        try:
            s = sutun_bul(df, d)
        except AracHatasi:
            continue
        satirlar_metni.append(f"{s} toplamı: {tr_sayi(sayiya_cevir(df[s]).sum())}")
    return "\n".join(satirlar_metni)
