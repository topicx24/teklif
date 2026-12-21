from __future__ import annotations

from decimal import Decimal, InvalidOperation


PARA_BIRIMI = Decimal("0.01")


def sayi_oku(deger: object) -> Decimal:
    if isinstance(deger, Decimal):
        return deger
    if deger is None:
        raise ValueError("Boş değer")

    temiz = str(deger).strip()
    for sembol in ("\u00a0", "₺", "TL", "tl", "€", "EUR", "eur", "$", "USD", "usd"):
        temiz = temiz.replace(sembol, "")
    temiz = temiz.replace(" ", "").replace("_", "")
    if not temiz:
        raise ValueError("Boş değer")

    if "," in temiz and "." in temiz:
        if temiz.rfind(",") > temiz.rfind("."):
            temiz = temiz.replace(".", "").replace(",", ".")
        else:
            temiz = temiz.replace(",", "")
    elif "," in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    else:
        parcalar = temiz.split(".")
        if len(parcalar) == 2 and len(parcalar[1]) == 3:
            temiz = "".join(parcalar)

    try:
        return Decimal(temiz)
    except InvalidOperation as hata:
        raise ValueError("Geçerli bir sayı değil") from hata


def para_format(tutar: Decimal | float | int, birim: str = "TL") -> str:
    if not isinstance(tutar, Decimal):
        tutar = Decimal(str(tutar))
    tutar = tutar.quantize(PARA_BIRIMI)
    metin = f"{tutar:,.2f}"
    bicimli = metin.replace(",", "X").replace(".", ",").replace("X", ".")
    etiket = birim.strip().upper() if birim else "TL"
    return f"{bicimli} {etiket}"


def tl_format(tutar: Decimal | float | int) -> str:
    return para_format(tutar, "TL")


def ondalik_goster(deger: Decimal | float | int, sifirlari_gizle: bool = False) -> str:
    if not isinstance(deger, Decimal):
        deger = Decimal(str(deger))
    metin = f"{deger.quantize(PARA_BIRIMI):.2f}".replace(".", ",")
    if sifirlari_gizle and metin.endswith(",00"):
        return metin[:-3]
    return metin
