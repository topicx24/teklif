from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal


@dataclass
class KatalogUrunu:
    marka: str
    urun_kodu: str
    aciklama: str
    fiyat: Decimal
    para_birimi: str = "TL"


@dataclass
class MarkaKatalogu:
    marka: str
    dosya_adi: str = ""
    sayfa_adi: str = ""
    urunler: dict[str, KatalogUrunu] | None = None

    def __post_init__(self) -> None:
        if self.urunler is None:
            self.urunler = {}
