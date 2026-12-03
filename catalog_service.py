from __future__ import annotations

from pathlib import Path

import pandas as pd

from formatters import sayi_oku
from models import KatalogUrunu


def _kod_metni(deger: object) -> str:
    if pd.isna(deger):
        return ""
    if isinstance(deger, float) and deger.is_integer():
        return str(int(deger))
    kod = str(deger).strip()
    if kod.endswith(".0"):
        kod = kod[:-2]
    return kod


def df_katalog_ayristir(df: pd.DataFrame, marka: str) -> dict[str, KatalogUrunu]:
    df = df.dropna(how="all").copy()
    df.columns = [str(sutun).strip() for sutun in df.columns]
    if df.empty or not len(df.columns):
        return {}

    kod_col = next((s for s in df.columns if "kod" in s.lower()), df.columns[0])
    aciklama_col = next(
        (s for s in df.columns if "açıklama" in s.lower() or "aciklama" in s.lower()),
        df.columns[1] if len(df.columns) > 1 else df.columns[0],
    )
    fiyat_col = next(
        (s for s in df.columns if "fiyat" in s.lower() or "₺" in s.lower() or "tl" in s.lower()),
        df.columns[2] if len(df.columns) > 2 else df.columns[-1],
    )

    urunler: dict[str, KatalogUrunu] = {}
    for _, satir in df.iterrows():
        kod = _kod_metni(satir.get(kod_col))
        if not kod:
            continue

        aciklama_degeri = satir.get(aciklama_col)
        aciklama = "" if pd.isna(aciklama_degeri) else str(aciklama_degeri).strip()
        try:
            fiyat = max(0.0, float(sayi_oku(satir.get(fiyat_col, 0))))
        except (ValueError, TypeError):
            fiyat = 0.0

        urunler[kod.upper()] = KatalogUrunu(
            marka=marka,
            urun_kodu=kod,
            aciklama=aciklama,
            fiyat=fiyat,
        )
    return urunler


def excel_katalog_yukle(
    dosya_yolu: str | Path,
    marka: str,
    sayfa_adi: str | None = None,
) -> tuple[dict[str, KatalogUrunu], str]:
    xls = pd.ExcelFile(dosya_yolu)

    hedef_sayfa = sayfa_adi if sayfa_adi in xls.sheet_names else None
    if hedef_sayfa is None:
        adaylar: list[tuple[int, str]] = []
        for sayfa in xls.sheet_names:
            try:
                deneme = pd.read_excel(dosya_yolu, sheet_name=sayfa, nrows=2, dtype=object)
                adlar = [str(sutun).lower() for sutun in deneme.columns]
                puan = sum(
                    1 for ad in adlar
                    if "kod" in ad or "açıkl" in ad or "acik" in ad or "fiyat" in ad
                )
                adaylar.append((puan, sayfa))
            except Exception:
                continue
        hedef_sayfa = max(adaylar, key=lambda oge: oge[0])[1] if adaylar else xls.sheet_names[0]

    df = pd.read_excel(dosya_yolu, sheet_name=hedef_sayfa, dtype=object)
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
