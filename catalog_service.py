from __future__ import annotations

from decimal import Decimal, InvalidOperation
import io
from pathlib import Path
import re
import zipfile

import pandas as pd

from formatters import sayi_oku
from models import KatalogUrunu

# TL/km kablo fiyatlarını otomatik 1000'e bölerek metre fiyatına çevirir
KM_FIYATINI_METREYE_CEVIR = True

# XML 1.0 için geçersiz kontrol karakterlerini temizleyen ifade
_GECERSIZ_XML_KARAKTERLERI = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")

_BASLIK_KELIMELERI = (
    "kod",
    "açıkl",
    "acik",
    "fiyat",
    "ürün",
    "urun",
    "marka",
    "kesit",
    "birim",
)


def _xlsx_xml_onar(dosya_yolu: str | Path) -> io.BytesIO:
    """Bozuk XML karakterleri içeren .xlsx dosyalarını bellekte onarır."""
    tampon = io.BytesIO()
    with (
        zipfile.ZipFile(dosya_yolu, "r") as kaynak_zip,
        zipfile.ZipFile(tampon, "w", zipfile.ZIP_DEFLATED) as hedef_zip,
    ):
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
    return kod.strip()


def _fiyat_guvenli_oku(
    ham_deger: object,
    *,
    metreye_cevir: bool = False,
    varsayilan: Decimal = Decimal("0.00"),
) -> Decimal:
    if ham_deger is None or pd.isna(ham_deger):
        return varsayilan
    try:
        fiyat = sayi_oku(ham_deger)
        if not isinstance(fiyat, Decimal):
            fiyat = Decimal(str(fiyat))
        if metreye_cevir and KM_FIYATINI_METREYE_CEVIR:
            fiyat = (fiyat / Decimal("1000")).quantize(Decimal("0.01"))
        return max(Decimal("0.00"), fiyat)
    except (ValueError, TypeError, InvalidOperation):
        return varsayilan


def _sutun_bul(
    sutunlar: list[str],
    oncelikli_kelimeler: list[str],
    varsayilan_indeks: int,
) -> str:
    for kelime in oncelikli_kelimeler:
        for sutun in sutunlar:
            if kelime in sutun.lower():
                return sutun
    if len(sutunlar) > varsayilan_indeks:
        return sutunlar[varsayilan_indeks]
    return sutunlar[-1]


def _prysmian_listesi_mi(df: pd.DataFrame) -> bool:
    """Dosyanın içinde Prysmian / Tip/Kesit / TL / km yapısı olup olmadığını kontrol eder."""
    if len(df.columns) < 14:
        return False
    ornek_metin = df.head(100).to_string().lower()
    return "prysmian" in ornek_metin or (
        "tip/kesit" in ornek_metin and "tl / km" in ornek_metin
    )


def _prysmian_ayristir(df: pd.DataFrame, marka: str) -> dict[str, KatalogUrunu]:
    ust_satir = pd.DataFrame([list(df.columns)], columns=df.columns)
    birlesik_df = pd.concat([ust_satir, df], ignore_index=True)

    urunler: dict[str, KatalogUrunu] = {}
    aktif_kablo_tipi = ""
    birim_etiketi = "TL/m" if KM_FIYATINI_METREYE_CEVIR else "TL/km"

    for satir in birlesik_df.itertuples(index=False):
        satir_metni = " ".join(str(x) for x in satir if not pd.isna(x)).strip()
        if not satir_metni:
            continue

        if "ÜRÜN NO VE RENK KODU ÇİZELGESİ" in satir_metni.upper():
            break

        tip_kesit = _kod_metni(satir[4]) if len(satir) > 4 else ""
        damar_renk = _kod_metni(satir[5]) if len(satir) > 5 else ""
        kilif_renk = _kod_metni(satir[6]) if len(satir) > 6 else ""
        urun_no = _kod_metni(satir[7]) if len(satir) > 7 else ""
        fiyat_ham = satir[13] if len(satir) > 13 else None

        if not tip_kesit or tip_kesit.lower() in {"tip/kesit", "renk"}:
            continue

        # Grup başlığı yakalama
        tip_kesit_kucuk = tip_kesit.lower()
        if not urun_no and (
            "kv" in tip_kesit_kucuk
            or "eca" in tip_kesit_kucuk
            or "cca" in tip_kesit_kucuk
            or "(" in tip_kesit
        ):
            temiz_tip = re.sub(r"\s+(Eca|Cca.*)$", "", tip_kesit, flags=re.IGNORECASE).strip()
            aktif_kablo_tipi = re.sub(r"\s+", " ", temiz_tip)
            continue

        # Geçerli ürün satırı
        if urun_no.isdigit() and len(urun_no) >= 6 and not pd.isna(fiyat_ham):
            fiyat = _fiyat_guvenli_oku(
                fiyat_ham,
                metreye_cevir=KM_FIYATINI_METREYE_CEVIR,
                varsayilan=Decimal("-1"),
            )
            if fiyat < Decimal("0"):
                continue

            detaylar = [p for p in (tip_kesit, damar_renk, kilif_renk) if p and p != "-"]
            detay_metni = " ".join(detaylar)
            aciklama = f"{aktif_kablo_tipi} - {detay_metni} [{birim_etiketi}]".strip(" -")

            urunler[urun_no] = KatalogUrunu(
                marka=marka,
                urun_kodu=urun_no,
                aciklama=aciklama,
                fiyat=fiyat,
            )

    return urunler


def _basliksiz_kablo_listesi_mi(df: pd.DataFrame) -> bool:
    if len(df.columns) < 3:
        return False
    sutun_adlari = " ".join(str(s).lower() for s in df.columns)
    if any(k in sutun_adlari for k in _BASLIK_KELIMELERI):
        return False
    try:
        sayi_oku(df.columns[-1])
        return True
    except (ValueError, TypeError, InvalidOperation):
        return False


def df_katalog_ayristir(df: pd.DataFrame, marka: str) -> dict[str, KatalogUrunu]:
    temiz_df = df.dropna(how="all").copy()
    if temiz_df.empty or len(temiz_df.columns) == 0:
        return {}

    # 1. Türk Prysmian özel katalog yapısı
    if _prysmian_listesi_mi(temiz_df):
        return _prysmian_ayristir(temiz_df, marka)

    # 2. Başlıksız kablo/kesit listesi formatı (Tip, Teknik Bilgi, Kesit, Fiyat)
    if _basliksiz_kablo_listesi_mi(temiz_df):
        ust_satir = pd.DataFrame([list(temiz_df.columns)], columns=temiz_df.columns)
        birlesik_df = pd.concat([ust_satir, temiz_df], ignore_index=True)

        urunler: dict[str, KatalogUrunu] = {}
        kolon_sayisi = len(birlesik_df.columns)

        for satir in birlesik_df.itertuples(index=False):
            tip = _kod_metni(satir[0])
            if not tip:
                continue

            if kolon_sayisi >= 4:
                teknik = "" if pd.isna(satir[1]) else str(satir[1]).strip()
                kesit = _kod_metni(satir[2])
                fiyat_ham = satir[3]
                urun_kodu = f"{tip} {kesit}".strip()
                aciklama = f"{urun_kodu} ({teknik})" if teknik else urun_kodu
            else:
                aciklama = "" if pd.isna(satir[1]) else str(satir[1]).strip()
                fiyat_ham = satir[2]
                urun_kodu = tip

            fiyat = _fiyat_guvenli_oku(fiyat_ham, metreye_cevir=False)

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
            )
        return urunler

    # 3. Standart başlıklı Excel / CSV formatı
    temiz_df.columns = [str(sutun).strip() for sutun in temiz_df.columns]
    sutunlar = list(temiz_df.columns)
    kod_col = _sutun_bul(sutunlar, ["ürün kodu", "urun kodu", "malzeme", "kod"], 0)
    aciklama_col = _sutun_bul(
        sutunlar, ["açıklama", "aciklama", "tanım", "tanim", "ürün adı"], 1
    )
    fiyat_col = _sutun_bul(sutunlar, ["₺", "tl", "liste fiyatı", "fiyat"], 2)
    metreye_cevir = "km" in fiyat_col.lower()

    urunler = {}
    for _, satir in temiz_df.iterrows():
        kod = _kod_metni(satir.get(kod_col))
        if not kod:
            continue

        aciklama_degeri = satir.get(aciklama_col)
        aciklama = "" if pd.isna(aciklama_degeri) else str(aciklama_degeri).strip()
        fiyat = _fiyat_guvenli_oku(satir.get(fiyat_col, 0), metreye_cevir=metreye_cevir)

        urunler[kod.upper()] = KatalogUrunu(
            marka=marka,
            urun_kodu=kod,
            aciklama=aciklama,
            fiyat=fiyat,
        )
    return urunler


def _excel_ac(dosya_yolu: str | Path) -> tuple[pd.ExcelFile, str | Path | io.BytesIO]:
    try:
        return pd.ExcelFile(dosya_yolu), dosya_yolu
    except Exception:
        onarilmis = _xlsx_xml_onar(dosya_yolu)
        return pd.ExcelFile(onarilmis), onarilmis


def excel_katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    sayfa_adi: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    xls, kaynak = _excel_ac(dosya_yolu)
    with xls:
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
                        if any(k in ad for k in ("kod", "açıkl", "acik", "fiyat"))
                    )
                    adaylar.append((puan, sayfa))
                except Exception:
                    continue
            hedef_sayfa = (
                max(adaylar, key=lambda oge: oge[0])[1] if adaylar else xls.sheet_names[0]
            )

        if isinstance(kaynak, io.BytesIO):
            kaynak.seek(0)
        df = pd.read_excel(kaynak, sheet_name=hedef_sayfa, dtype=object)

    return df_katalog_ayristir(df, marka), hedef_sayfa


def csv_katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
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
            return df_katalog_ayristir(df, marka), "CSV"
        except Exception as hata:
            son_hata = hata
    raise ValueError(f"CSV dosyası okunamadı: {son_hata}")


def katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    sayfa_adi: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    yol = Path(dosya_yolu)
    uzanti = yol.suffix.lower()
    if uzanti == ".csv":
        return csv_katalog_yukle(yol, marka)
    if uzanti in {".xlsx", ".xls"}:
        return excel_katalog_yukle(yol, marka, sayfa_adi)
    raise ValueError(f"Desteklenmeyen dosya formatı: '{uzanti}'")
