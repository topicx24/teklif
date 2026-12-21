from __future__ import annotations

from decimal import Decimal, InvalidOperation
import io
from pathlib import Path
import re
import zipfile

import pandas as pd

from formatters import sayi_oku
from models import KatalogUrunu

KM_FIYATINI_METREYE_CEVIR = True
_GECERSIZ_XML_KARAKTERLERI = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def _xlsx_xml_onar(dosya_yolu: str | Path) -> io.BytesIO:
    tampon = io.BytesIO()
    with zipfile.ZipFile(dosya_yolu, "r") as kaynak_zip, zipfile.ZipFile(
        tampon, "w", zipfile.ZIP_DEFLATED
    ) as hedef_zip:
        for oge in kaynak_zip.infolist():
            veri = kaynak_zip.read(oge.filename)
            if oge.filename.endswith((".xml", ".rels")):
                metin = veri.decode("utf-8", errors="ignore")
                metin = _GECERSIZ_XML_KARAKTERLERI.sub("", metin)
                veri = metin.encode("utf-8")
            hedef_zip.writestr(oge, veri)
    tampon.seek(0)
    return tampon


def _kod_metni(deger: object) -> str:
    if pd.isna(deger):
        return ""
    if isinstance(deger, float) and deger.is_integer():
        return str(int(deger))
    kod = str(deger).strip()
    if kod.endswith(".0"):
        kod = kod[:-2]
    return kod


def _metin_temizle(deger: object) -> str:
    if pd.isna(deger):
        return ""
    return " ".join(str(deger).replace(";", " ").split())


def _doviz_algila(metin: str, varsayilan: str = "TL") -> str:
    m = metin.strip().upper()
    if not m or m == "NAN":
        return varsayilan
    if "€" in m or "EUR" in m:
        return "EUR"
    if "$" in m or "USD" in m:
        return "USD"
    if "₺" in m or "TL" in m or "TRY" in m:
        return "TL"
    return varsayilan


def _fiyat_oku(deger: object) -> Decimal | None:
    if deger is None or pd.isna(deger):
        return None
    if isinstance(deger, (int, float, Decimal)):
        try:
            sonuc = Decimal(str(deger))
            return sonuc if sonuc.is_finite() else None
        except InvalidOperation:
            return None

    metin = str(deger).strip()
    if not metin:
        return None

    try:
        return sayi_oku(metin)
    except (ValueError, TypeError, InvalidOperation):
        pass

    temiz = re.sub(r"[^\d,.\-]", "", metin).strip()
    if not temiz or temiz in {"-", ".", ","}:
        return None
    try:
        return sayi_oku(temiz)
    except (ValueError, TypeError, InvalidOperation):
        return None


def _sutun_bul(sutunlar: list[str], oncelikli_kelimeler: list[str], varsayilan_indeks: int) -> str:
    for kelime in oncelikli_kelimeler:
        for sutun in sutunlar:
            if kelime in sutun.lower():
                return sutun
    if not sutunlar:
        return ""
    return sutunlar[varsayilan_indeks] if len(sutunlar) > varsayilan_indeks else sutunlar[-1]


def _opsiyonel_sutun_bul(sutunlar: list[str], anahtar_kelimeler: list[str]) -> str | None:
    for kelime in anahtar_kelimeler:
        for sutun in sutunlar:
            s_low = sutun.lower()
            if kelime == "ip":
                if re.search(r"\bip\b", s_low):
                    return sutun
            elif kelime in s_low:
                return sutun
    return None


def _prysmian_listesi_mi(df: pd.DataFrame) -> bool:
    if len(df.columns) < 14:
        return False
    ornek_metin = df.head(100).to_string().lower()
    return "prysmian" in ornek_metin or ("tip/kesit" in ornek_metin and "tl / km" in ornek_metin)


def _prysmian_ayristir(df: pd.DataFrame, marka: str, zorunlu_doviz: str | None = None) -> dict[str, KatalogUrunu]:
    ust_satir = pd.DataFrame([list(df.columns)], columns=df.columns)
    df = pd.concat([ust_satir, df], ignore_index=True)

    urunler: dict[str, KatalogUrunu] = {}
    aktif_kablo_tipi = ""
    doviz = zorunlu_doviz or "TL"

    for _, satir in df.iterrows():
        satir_metni = " ".join(str(x) for x in satir if not pd.isna(x)).strip()
        if not satir_metni:
            continue

        if "ÜRÜN NO VE RENK KODU ÇİZELGESİ" in satir_metni.upper():
            break

        tip_kesit = _kod_metni(satir.iloc[4]) if len(satir) > 4 else ""
        damar_renk = _kod_metni(satir.iloc[5]) if len(satir) > 5 else ""
        kilif_renk = _kod_metni(satir.iloc[6]) if len(satir) > 6 else ""
        urun_no = _kod_metni(satir.iloc[7]) if len(satir) > 7 else ""
        fiyat_ham = satir.iloc[13] if len(satir) > 13 else None

        if tip_kesit.lower() in {"tip/kesit", "renk"} or not tip_kesit:
            continue

        if not urun_no and (
            "kv" in tip_kesit.lower()
            or "eca" in tip_kesit.lower()
            or "cca" in tip_kesit.lower()
            or "(" in tip_kesit
        ):
            temiz_tip = re.sub(r"\s+(Eca|Cca.*)$", "", tip_kesit).strip()
            aktif_kablo_tipi = re.sub(r"\s+", " ", temiz_tip)
            continue

        if urun_no.isdigit() and len(urun_no) >= 6 and not pd.isna(fiyat_ham):
            okunan_fiyat = _fiyat_oku(fiyat_ham)
            if okunan_fiyat is None:
                continue
            fiyat = okunan_fiyat
            if KM_FIYATINI_METREYE_CEVIR:
                fiyat = (fiyat / Decimal("1000")).quantize(Decimal("0.01"))

            detaylar = [p for p in (tip_kesit, damar_renk, kilif_renk) if p and p != "-"]
            detay_metni = " ".join(detaylar)
            birim_etiketi = f"{doviz}/m" if KM_FIYATINI_METREYE_CEVIR else f"{doviz}/km"
            aciklama = _metin_temizle(f"{aktif_kablo_tipi} - {detay_metni} [{birim_etiketi}]".strip(" -"))

            urunler[urun_no] = KatalogUrunu(
                marka=marka,
                urun_kodu=urun_no,
                aciklama=aciklama,
                fiyat=fiyat,
                para_birimi=doviz,
            )

    return urunler


def _basliksiz_kablo_listesi_mi(df: pd.DataFrame) -> bool:
    if len(df.columns) < 3:
        return False
    baslik_kelimeleri = (
        "kod",
        "açıkl",
        "acik",
        "fiyat",
        "ürün",
        "urun",
        "marka",
        "kesit",
        "birim",
        "döviz",
        "doviz",
    )
    sutun_adlari = " ".join(str(s).lower() for s in df.columns)
    if any(k in sutun_adlari for k in baslik_kelimeleri):
        return False
    return _fiyat_oku(df.columns[-1]) is not None


def df_katalog_ayristir(df: pd.DataFrame, marka: str, zorunlu_doviz: str | None = None) -> dict[str, KatalogUrunu]:
    df = df.dropna(how="all").copy()
    if df.empty or not len(df.columns):
        return {}

    if _prysmian_listesi_mi(df):
        return _prysmian_ayristir(df, marka, zorunlu_doviz)

    if _basliksiz_kablo_listesi_mi(df):
        ust_satir = pd.DataFrame([list(df.columns)], columns=df.columns)
        df = pd.concat([ust_satir, df], ignore_index=True)

        urunler: dict[str, KatalogUrunu] = {}
        for _, satir in df.iterrows():
            tip = _kod_metni(satir.iloc[0])
            if not tip:
                continue

            if len(df.columns) >= 4:
                teknik = _metin_temizle(satir.iloc[1])
                kesit = _kod_metni(satir.iloc[2])
                fiyat_ham = satir.iloc[3]
                urun_kodu = f"{tip} {kesit}".strip()
                aciklama = f"{urun_kodu} ({teknik})" if teknik else urun_kodu
            else:
                aciklama = _metin_temizle(satir.iloc[1])
                fiyat_ham = satir.iloc[2]
                urun_kodu = tip

            doviz = zorunlu_doviz or _doviz_algila(str(fiyat_ham), "TL")
            okunan_fiyat = _fiyat_oku(fiyat_ham)
            if okunan_fiyat is None:
                fiyat = Decimal("0.00")
            else:
                fiyat = max(Decimal("0.00"), okunan_fiyat)
                if KM_FIYATINI_METREYE_CEVIR and doviz == "TL" and fiyat >= Decimal("5000"):
                    fiyat = (fiyat / Decimal("1000")).quantize(Decimal("0.01"))

            anahtar = urun_kodu.upper()
            sayac = 2
            while anahtar in urunler:
                anahtar = f"{urun_kodu.upper()}_{sayac}"
                sayac += 1

            urunler[anahtar] = KatalogUrunu(
                marka=marka,
                urun_kodu=urun_kodu,
                aciklama=aciklama,
                fiyat=fiyat,
                para_birimi=doviz,
            )
        return urunler

    df.columns = [str(sutun).strip() for sutun in df.columns]
    sutunlar = list(df.columns)
    kod_col = _sutun_bul(sutunlar, ["ürün kodu", "urun kodu", "malzeme", "kod"], 0)
    aciklama_col = _sutun_bul(sutunlar, ["açıklama", "aciklama", "ürün tanımı", "urun tanimi", "tanım", "tanim", "ürün adı"], 1)
    fiyat_col = _sutun_bul(sutunlar, ["liste fiyatı", "fiyat", "₺", "tl", "€", "eur", "$", "usd"], 2)
    ip_col = _opsiyonel_sutun_bul(sutunlar, ["ip değeri", "ip degeri", "ip"])
    baglanti_col = _opsiyonel_sutun_bul(sutunlar, ["bağlantı şekli", "baglanti sekli", "bağlantı", "baglanti"])
    doviz_col = next(
        (
            s
            for s in sutunlar
            if "para birimi" in s.lower() or "döviz" in s.lower() or "doviz" in s.lower() or "kur" in s.lower()
        ),
        None,
    )

    varsayilan_doviz = zorunlu_doviz or _doviz_algila(fiyat_col, "TL")

    urunler = {}
    for _, satir in df.iterrows():
        kod = _kod_metni(satir.get(kod_col))
        if not kod:
            continue

        aciklama = _metin_temizle(satir.get(aciklama_col))
        ek_parcalar: list[str] = []
        for ek_col in (ip_col, baglanti_col):
            if ek_col:
                ek_deger = _metin_temizle(satir.get(ek_col))
                if ek_deger and ek_deger.lower() not in aciklama.lower():
                    ek_parcalar.append(ek_deger)
        if ek_parcalar:
            aciklama = _metin_temizle(f"{aciklama} {' '.join(ek_parcalar)}".strip())

        ham_fiyat = satir.get(fiyat_col, 0)

        if doviz_col and not pd.isna(satir.get(doviz_col)) and str(satir.get(doviz_col)).strip():
            doviz = _doviz_algila(str(satir.get(doviz_col)), varsayilan_doviz)
        else:
            doviz = _doviz_algila(str(ham_fiyat), varsayilan_doviz)

        okunan_fiyat = _fiyat_oku(ham_fiyat)
        if okunan_fiyat is None:
            fiyat = Decimal("0.00")
        else:
            fiyat = max(Decimal("0.00"), okunan_fiyat)
            if "km" in fiyat_col.lower() and KM_FIYATINI_METREYE_CEVIR:
                fiyat = (fiyat / Decimal("1000")).quantize(Decimal("0.01"))

        urunler[kod.upper()] = KatalogUrunu(
            marka=marka,
            urun_kodu=kod,
            aciklama=aciklama,
            fiyat=fiyat,
            para_birimi=doviz,
        )
    return urunler


def excel_katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    sayfa_adi: str | None = None,
    zorunlu_doviz: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    kaynak: str | Path | io.BytesIO = dosya_yolu
    try:
        xls = pd.ExcelFile(kaynak)
    except Exception:
        kaynak = _xlsx_xml_onar(dosya_yolu)
        xls = pd.ExcelFile(kaynak)

    hedef_sayfa = sayfa_adi if sayfa_adi in xls.sheet_names else None
    if hedef_sayfa is None:
        adaylar: list[tuple[int, str]] = []
        for sayfa in xls.sheet_names:
            try:
                if isinstance(kaynak, io.BytesIO):
                    kaynak.seek(0)
                deneme = pd.read_excel(kaynak, sheet_name=sayfa, nrows=5, dtype=object)
                adlar = [str(sutun).lower() for sutun in deneme.columns]
                puan = sum(
                    1
                    for ad in adlar
                    if "kod" in ad or "açıkl" in ad or "acik" in ad or "fiyat" in ad
                )
                adaylar.append((puan, sayfa))
            except Exception:
                continue
        hedef_sayfa = max(adaylar, key=lambda oge: oge[0])[1] if adaylar else xls.sheet_names[0]

    if isinstance(kaynak, io.BytesIO):
        kaynak.seek(0)
    df = pd.read_excel(kaynak, sheet_name=hedef_sayfa, dtype=object)
    return df_katalog_ayristir(df, marka, zorunlu_doviz), hedef_sayfa


def csv_katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    zorunlu_doviz: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    son_hata: Exception | None = None
    for encoding in ("utf-8-sig", "cp1254", "latin1"):
        try:
            df = pd.read_csv(
                dosya_yolu,
                encoding=encoding,
                sep=None,
                engine="python",
                dtype=object,
            )
            return df_katalog_ayristir(df, marka, zorunlu_doviz), "CSV"
        except Exception as hata:
            son_hata = hata
    raise ValueError(f"CSV dosyası okunamadı: {son_hata}")


def katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    sayfa_adi: str | None = None,
    zorunlu_doviz: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    yol = Path(dosya_yolu)
    uzanti = yol.suffix.lower()
    if uzanti == ".csv":
        return csv_katalog_yukle(yol, marka, zorunlu_doviz)
    if uzanti in {".xlsx", ".xls"}:
        return excel_katalog_yukle(yol, marka, sayfa_adi, zorunlu_doviz)
    raise ValueError(f"Desteklenmeyen dosya formatı: '{uzanti}'")
    

