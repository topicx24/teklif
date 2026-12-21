from __future__ import annotations

from decimal import Decimal
from pathlib import Path
import sqlite3

from models import KatalogUrunu

DB_DOSYASI = Path("katalog.db")


class KatalogVeritabani:
    def __init__(self, db_yolu: Path = DB_DOSYASI) -> None:
        self.db_yolu = db_yolu
        self._tablo_olustur()

    def _baglan(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_yolu)
        conn.row_factory = sqlite3.Row
        return conn

    def _tablo_olustur(self) -> None:
        with self._baglan() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS urunler (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    marka TEXT NOT NULL,
                    urun_kodu TEXT NOT NULL,
                    aciklama TEXT NOT NULL,
                    fiyat TEXT NOT NULL,
                    para_birimi TEXT NOT NULL DEFAULT 'TL',
                    birim TEXT DEFAULT 'Adet',
                    arama_metni TEXT NOT NULL,
                    UNIQUE(marka, urun_kodu)
                )
            """)
            sutunlar = [s["name"] for s in conn.execute("PRAGMA table_info(urunler)").fetchall()]
            if "para_birimi" not in sutunlar:
                conn.execute("ALTER TABLE urunler ADD COLUMN para_birimi TEXT NOT NULL DEFAULT 'TL'")

            conn.execute("CREATE INDEX IF NOT EXISTS idx_marka ON urunler(marka)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_arama ON urunler(arama_metni)")

    def tekil_urun_ekle(
        self,
        marka: str,
        urun_kodu: str,
        aciklama: str,
        fiyat: Decimal,
        para_birimi: str = "TL",
        birim: str = "Adet",
    ) -> None:
        marka = marka.strip().upper()
        urun_kodu = urun_kodu.strip()
        aciklama = aciklama.strip()
        para_birimi = para_birimi.strip().upper() or "TL"
        arama_metni = f"{marka} {urun_kodu} {aciklama}".lower()

        with self._baglan() as conn:
            conn.execute(
                "DELETE FROM urunler WHERE marka = ? AND UPPER(urun_kodu) = ?",
                (marka, urun_kodu.upper()),
            )
            conn.execute(
                """
                INSERT INTO urunler (marka, urun_kodu, aciklama, fiyat, para_birimi, birim, arama_metni)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (marka, urun_kodu, aciklama, str(fiyat), para_birimi, birim, arama_metni),
            )

    def marka_urun_sayisi(self, marka: str) -> int:
        with self._baglan() as conn:
            satir = conn.execute(
                "SELECT COUNT(*) as adet FROM urunler WHERE marka = ?",
                (marka.strip().upper(),),
            ).fetchone()
        return int(satir["adet"]) if satir else 0

    def marka_urunlerini_kaydet(self, marka: str, urunler: dict[str, KatalogUrunu]) -> int:
        """
        Güncellenen listedeki ürün kodlarıyla eşleşen eski kayıtları siler
        ve güncel kayıtları veri tabanına ekler.
        """
        marka = marka.strip().upper()
        silinecek_kodlar = [(marka, u.urun_kodu.strip().upper()) for u in urunler.values()]

        kayitlar = []
        for u in urunler.values():
            kod_temiz = u.urun_kodu.strip()
            birim = "Metre" if "/m]" in u.aciklama else "Adet"
            arama_metni = f"{marka} {kod_temiz} {u.aciklama}".lower()
            kayitlar.append((
                marka,
                kod_temiz,
                u.aciklama,
                str(u.fiyat),
                u.para_birimi or "TL",
                birim,
                arama_metni,
            ))

        with self._baglan() as conn:
            # Aynı ürün koduna sahip eski kayıtları temizle
            conn.executemany(
                "DELETE FROM urunler WHERE marka = ? AND UPPER(urun_kodu) = ?",
                silinecek_kodlar,
            )
            # Güncel kayıtları ekle
            conn.executemany(
                """
                INSERT INTO urunler (marka, urun_kodu, aciklama, fiyat, para_birimi, birim, arama_metni)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                kayitlar,
            )
        return len(kayitlar)

    def marka_tumunu_sil(self, marka: str) -> None:
        """İlgili markaya ait tüm kayıtları veri tabanından tamamen siler."""
        with self._baglan() as conn:
            conn.execute("DELETE FROM urunler WHERE marka = ?", (marka.strip().upper(),))

    def kayitli_markalar(self) -> list[tuple[str, int]]:
        with self._baglan() as conn:
            satirlar = conn.execute(
                "SELECT marka, COUNT(*) as adet FROM urunler GROUP BY marka ORDER BY marka"
            ).fetchall()
        return [(s["marka"], s["adet"]) for s in satirlar]

    def urun_ara(self, sorgu: str = "", marka: str = "TÜMÜ", limit: int = 300) -> list[KatalogUrunu]:
        kosullar = []
        parametreler: list[object] = []

        if marka and marka.upper() != "TÜMÜ":
            kosullar.append("marka = ?")
            parametreler.append(marka.strip().upper())

        kelimeler = [k.strip().lower() for k in sorgu.split() if k.strip()]
        for kelime in kelimeler:
            kosullar.append("arama_metni LIKE ?")
            parametreler.append(f"%{kelime}%")

        where_blogu = f"WHERE {' AND '.join(kosullar)}" if kosullar else ""
        sql = f"""
            SELECT marka, urun_kodu, aciklama, fiyat, para_birimi
            FROM urunler
            {where_blogu}
            ORDER BY marka, urun_kodu
            LIMIT ?
        """
        parametreler.append(limit)

        with self._baglan() as conn:
            satirlar = conn.execute(sql, parametreler).fetchall()

        return [
            KatalogUrunu(
                marka=s["marka"],
                urun_kodu=s["urun_kodu"],
                aciklama=s["aciklama"],
                fiyat=Decimal(s["fiyat"]),
                para_birimi=s["para_birimi"] or "TL",
            )
            for s in satirlar
        ]

    def tam_kod_bul(self, urun_kodu: str, marka: str | None = None) -> KatalogUrunu | None:
        kod = urun_kodu.strip().upper()
        with self._baglan() as conn:
            if marka and marka.upper() != "TÜMÜ":
                satir = conn.execute(
                    "SELECT marka, urun_kodu, aciklama, fiyat, para_birimi FROM urunler WHERE UPPER(urun_kodu) = ? AND marka = ?",
                    (kod, marka.strip().upper()),
                ).fetchone()
            else:
                satir = conn.execute(
                    "SELECT marka, urun_kodu, aciklama, fiyat, para_birimi FROM urunler WHERE UPPER(urun_kodu) = ? LIMIT 1",
                    (kod,),
                ).fetchone()

        if not satir:
            return None
        return KatalogUrunu(
            marka=satir["marka"],
            urun_kodu=satir["urun_kodu"],
            aciklama=satir["aciklama"],
            fiyat=Decimal(satir["fiyat"]),
            para_birimi=satir["para_birimi"] or "TL",
        )
