from __future__ import annotations

from datetime import date
from decimal import Decimal
import json
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from catalog_service import katalog_yukle
from database_service import KatalogVeritabani
from formatters import PARA_BIRIMI, ondalik_goster, para_format, sayi_oku
from models import KatalogUrunu

FIRMA_AYAR_DOSYASI = Path("firma_ayarlari.json")
TEKLIF_SAYAC_DOSYASI = Path("teklif_sayaci.json")
VARSAYILAN_SUNUS_METNI = (
    "Firmamızdan talep etmiş olduğunuz ürünlere ait fiyat bilgisi aşağıda sunulmuştur. "
    "Teklifimizi olumlu karşılayacağınızı umar, iyi çalışmalar dileriz."
)


class TeklifUygulamasi:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Fiyat Teklifi Hesaplayıcı")
        self.root.geometry("1120x740")
        self.root.minsize(960, 640)

        self.db = KatalogVeritabani()
        self.kalemler: list[dict] = []
        self.marka_listesi: list[str] = []
        self._arama_zamanlayici: str | None = None
        self.firma_bilgileri = self._firma_ayarlarini_yukle()

        self._arayuz_olustur()
        self._veritabanindan_markalari_yukle()

    @staticmethod
    def _siradaki_teklif_no_getir() -> str:
        yil = date.today().year
        son_no = 0
        if TEKLIF_SAYAC_DOSYASI.exists():
            try:
                veri = json.loads(TEKLIF_SAYAC_DOSYASI.read_text(encoding="utf-8"))
                if int(veri.get("yil", yil)) == yil:
                    son_no = int(veri.get("son_no", 0))
            except Exception:
                pass
        return f"TKL-{yil}-{son_no + 1:03d}"

    def teklif_numarasini_ilerlet(self) -> None:
        """Mevcut teklif kaydedildiğinde/çıktı alındığında sayacı 1 artırır."""
        yil = date.today().year
        mevcut_metin = self.teklif_no_var.get().strip()
        sayac = 1

        if TEKLIF_SAYAC_DOSYASI.exists():
            try:
                veri = json.loads(TEKLIF_SAYAC_DOSYASI.read_text(encoding="utf-8"))
                if int(veri.get("yil", yil)) == yil:
                    sayac = int(veri.get("son_no", 0)) + 1
            except Exception:
                pass

        # Eğer kullanıcı kutudaki son rakamı elle artırdıysa onu esas al
        parcalar = mevcut_metin.split("-")
        if len(parcalar) == 3 and parcalar[2].isdigit():
            kutu_no = int(parcalar[2])
            if kutu_no >= sayac:
                sayac = kutu_no

        TEKLIF_SAYAC_DOSYASI.write_text(
            json.dumps({"yil": yil, "son_no": sayac}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def yeni_teklif_baslat(self) -> None:
        if self.kalemler:
            if not messagebox.askyesno(
                "Yeni Teklif",
                "Mevcut kalemler temizlenip yeni teklif numarasına geçilecek. Devam edilsin mi?",
            ):
                return
        self.kalemler.clear()
        for item in self.tablo.get_children():
            self.tablo.delete(item)
        self.musteri_var.set("")
        self.sunus_metni_var.set(VARSAYILAN_SUNUS_METNI)
        self.teklif_tarihi_var.set(date.today().strftime("%d.%m.%Y"))
        self.teklif_no_var.set(self._siradaki_teklif_no_getir())
        self.toplamlari_guncelle()

    @staticmethod
    def _firma_ayarlarini_yukle() -> dict:
        varsayilan = {
            "unvan": "FİRMA UNVANI A.Ş.",
            "adres": "Adres Bilgisi / İstanbul",
            "iletisim": "Tel: 0212 000 00 00 | info@firma.com",
            "logo_yolu": "logo.png",
        }
        if FIRMA_AYAR_DOSYASI.exists():
            try:
                veri = json.loads(FIRMA_AYAR_DOSYASI.read_text(encoding="utf-8"))
                varsayilan.update(veri)
            except Exception:
                pass
        return varsayilan

    def _firma_ayarlarini_kaydet(self) -> None:
        FIRMA_AYAR_DOSYASI.write_text(
            json.dumps(self.firma_bilgileri, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _arayuz_olustur(self) -> None:
        self.ana_cerceve = ttk.Frame(self.root, padding=14)
        self.ana_cerceve.pack(fill="both", expand=True)
        ana = self.ana_cerceve

        # Tek Satır Katalog Yönetim Çubuğu
        marka_kutu = ttk.LabelFrame(ana, text="Katalog ve Ayar Yönetimi", padding=8)
        marka_kutu.pack(fill="x", pady=(0, 8))

        ttk.Label(marka_kutu, text="Marka:").pack(side="left", padx=(0, 6))
        self.aktif_marka_var = tk.StringVar()
        self.marka_secim_combo = ttk.Combobox(
            marka_kutu,
            textvariable=self.aktif_marka_var,
            width=18,
            state="readonly",
        )
        self.marka_secim_combo.pack(side="left", padx=(0, 8))
        self.marka_secim_combo.bind("<<ComboboxSelected>>", lambda _e: self._marka_durumunu_guncelle())

        self.marka_durum_lbl = ttk.Label(marka_kutu, text="", foreground="#444")
        self.marka_durum_lbl.pack(side="left", padx=(4, 12))

        ttk.Button(marka_kutu, text="Firma Antet / Logo", command=self.firma_antet_penceresi).pack(side="right")
        ttk.Button(marka_kutu, text="+ Tekil Ürün", command=self.manuel_urun_ekleme_penceresi).pack(side="right", padx=(0, 6))
        ttk.Button(marka_kutu, text="+ Yeni Marka", command=self.yeni_marka_ekle).pack(side="right", padx=(0, 6))
        ttk.Button(marka_kutu, text="Listeyi Temizle", command=self.marka_listesini_temizle).pack(side="right", padx=(0, 6))
        ttk.Button(marka_kutu, text="Liste Yükle / Güncelle", command=self.marka_dosya_sec_ve_yukle).pack(side="right", padx=(0, 6))

        # Müşteri, Teklif, Tarih ve Şart Bilgileri
        musteri = ttk.LabelFrame(ana, text="Müşteri, Teklif ve Şart Bilgileri", padding=10)
        musteri.pack(fill="x", pady=(0, 8))

        ttk.Label(musteri, text="Teklif No:").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=(0, 6))
        self.teklif_no_var = tk.StringVar(value=self._siradaki_teklif_no_getir())
        ttk.Entry(musteri, textvariable=self.teklif_no_var, width=16).grid(row=0, column=1, padx=(0, 14), pady=(0, 6))

        ttk.Label(musteri, text="Teklif Tarihi:").grid(row=0, column=2, sticky="w", padx=(0, 6), pady=(0, 6))
        self.teklif_tarihi_var = tk.StringVar(value=date.today().strftime("%d.%m.%Y"))
        ttk.Entry(musteri, textvariable=self.teklif_tarihi_var, width=13).grid(row=0, column=3, padx=(0, 14), pady=(0, 6))

        ttk.Label(musteri, text="Müşteri / Firma:").grid(row=0, column=4, sticky="w", padx=(0, 6), pady=(0, 6))
        self.musteri_var = tk.StringVar()
        ttk.Entry(musteri, textvariable=self.musteri_var, width=36).grid(row=0, column=5, sticky="ew", pady=(0, 6))

        ttk.Label(musteri, text="Sunuş Metni:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=(0, 6))
        self.sunus_metni_var = tk.StringVar(value=VARSAYILAN_SUNUS_METNI)
        ttk.Entry(musteri, textvariable=self.sunus_metni_var).grid(row=1, column=1, columnspan=5, sticky="ew", pady=(0, 6))

        ttk.Label(musteri, text="Geçerlilik Süresi:").grid(row=2, column=0, sticky="w", padx=(0, 6))
        self.gecerlilik_var = tk.StringVar(value="15 Gün")
        ttk.Entry(musteri, textvariable=self.gecerlilik_var, width=16).grid(row=2, column=1, padx=(0, 14))

        ttk.Label(musteri, text="Teslim Şartları:").grid(row=2, column=2, sticky="w", padx=(0, 6))
        self.teslim_sarti_var = tk.StringVar(value="Sipariş onayına müteakip 3-5 iş günü / Depo teslim")
        ttk.Entry(musteri, textvariable=self.teslim_sarti_var, width=48).grid(row=2, column=3, columnspan=3, sticky="ew")

        musteri.columnconfigure(5, weight=1)

        # Yeni Kalem Ekle
        kalem = ttk.LabelFrame(ana, text="Yeni Kalem Ekle", padding=10)
        kalem.pack(fill="x", pady=(0, 8))

        ttk.Label(kalem, text="Ürün Kodu / Anahtar Kelime:").grid(row=0, column=0, sticky="w")
        kod_cerceve = ttk.Frame(kalem)
        kod_cerceve.grid(row=1, column=0, padx=(0, 8), sticky="ew")
        self.kod_var = tk.StringVar()
        self.kod_entry = ttk.Entry(kod_cerceve, textvariable=self.kod_var, width=18)
        self.kod_entry.pack(side="left", fill="x", expand=True)
        self.kod_entry.bind("<Return>", lambda _e: self.urun_kodu_ara())
        ttk.Button(kod_cerceve, text="Bul", width=5, command=self.urun_kodu_ara).pack(side="left", padx=(4, 0))
        ttk.Button(kod_cerceve, text="Katalogda Ara", width=13, command=self.katalog_arama_penceresi).pack(side="left", padx=(4, 0))

        ttk.Label(kalem, text="Ürün / Hizmet Açıklaması:").grid(row=0, column=1, sticky="w")
        self.ad_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.ad_var, width=28).grid(row=1, column=1, padx=(0, 8), sticky="ew")

        ttk.Label(kalem, text="Birim:").grid(row=0, column=2, sticky="w")
        self.birim_var = tk.StringVar(value="Adet")
        ttk.Combobox(
            kalem,
            textvariable=self.birim_var,
            values=["Adet", "Metre", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=7,
            state="readonly",
        ).grid(row=1, column=2, padx=(0, 8))

        ttk.Label(kalem, text="Miktar:").grid(row=0, column=3, sticky="w")
        self.miktar_var = tk.StringVar(value="1")
        ttk.Entry(kalem, textvariable=self.miktar_var, width=6).grid(row=1, column=3, padx=(0, 8))

        ttk.Label(kalem, text="Liste Fiyatı:").grid(row=0, column=4, sticky="w")
        self.fiyat_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.fiyat_var, width=11).grid(row=1, column=4, padx=(0, 6))

        ttk.Label(kalem, text="Döviz:").grid(row=0, column=5, sticky="w")
        self.doviz_var = tk.StringVar(value="TL")
        ttk.Combobox(
            kalem,
            textvariable=self.doviz_var,
            values=["TL", "EUR", "USD"],
            width=5,
            state="readonly",
        ).grid(row=1, column=5, padx=(0, 8))

        ttk.Label(kalem, text="İskonto (%):").grid(row=0, column=6, sticky="w")
        self.kalem_iskonto_var = tk.StringVar(value="0")
        ttk.Entry(kalem, textvariable=self.kalem_iskonto_var, width=7).grid(row=1, column=6, padx=(0, 8))

        ttk.Button(kalem, text="Kalem Ekle", command=self.kalem_ekle).grid(row=1, column=7, padx=(4, 0))
        kalem.columnconfigure(0, weight=2)
        kalem.columnconfigure(1, weight=3)

        # Teklif Kalemleri Tablosu
        liste = ttk.LabelFrame(
            ana,
            text="Teklif Kalemleri — Her Kalem Kendi Döviz Cinsinde Hesaplanır (Düzenlemek için çift tıklayın)",
            padding=10,
        )
        liste.pack(fill="both", expand=True, pady=(0, 8))

        kolonlar = ("marka", "kod", "ad", "birim", "miktar", "birim_fiyat", "iskonto", "net_tutar")
        basliklar = ("Marka", "Ürün Kodu", "Ürün / Hizmet", "Birim", "Miktar", "Birim Fiyat", "İskonto (%)", "Net Tutar")
        genislikler = (95, 130, 295, 65, 65, 120, 85, 130)

        self.tablo = ttk.Treeview(liste, columns=kolonlar, show="headings", height=9)
        for kolon, baslik, genislik in zip(kolonlar, basliklar, genislikler):
            self.tablo.heading(kolon, text=baslik)
            anchor = "e" if kolon in ("miktar", "birim_fiyat", "iskonto", "net_tutar") else ("center" if kolon in ("marka", "birim") else "w")
            self.tablo.column(kolon, width=genislik, anchor=anchor)

        self.tablo.bind("<Double-1>", self.secili_kalemi_duzenle)

        kaydirma = ttk.Scrollbar(liste, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=kaydirma.set)
        self.tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        # Tablo Altı Butonlar
        butonlar = ttk.Frame(ana)
        butonlar.pack(fill="x", pady=(0, 8))
        ttk.Button(butonlar, text="Seçili Kalemi Düzenle", command=self.secili_kalemi_duzenle).pack(side="left")
        ttk.Button(butonlar, text="Seçili Kalemi Sil", command=self.secili_kalemi_sil).pack(side="left", padx=(8, 0))
        ttk.Button(butonlar, text="Tümünü Temizle", command=self.tumunu_temizle).pack(side="left", padx=(8, 0))
        ttk.Button(butonlar, text="Yeni Teklif (Sıradaki No)", command=self.yeni_teklif_baslat).pack(side="right")

        # Alt Kısım: KDV ve Tutar Özeti
        alt = ttk.Frame(ana)
        alt.pack(fill="x")

        vergi = ttk.LabelFrame(alt, text="KDV Oranı", padding=10)
        vergi.pack(side="left", fill="y", padx=(0, 12))
        ttk.Label(vergi, text="KDV (%):").grid(row=0, column=0, sticky="w")
        self.kdv_var = tk.StringVar(value="20")
        self.kdv_var.trace_add("write", lambda *_: self.toplamlari_guncelle())
        ttk.Entry(vergi, textvariable=self.kdv_var, width=10).grid(row=0, column=1, padx=(6, 0))

        ozet = ttk.LabelFrame(alt, text="Tutar Özeti (Döviz Bazlı)", padding=10)
        ozet.pack(side="right", fill="x", expand=True)
        self.ozet_metin_lbl = ttk.Label(ozet, text="Henüz kalem eklenmedi.", justify="right", font=("Segoe UI", 10))
        self.ozet_metin_lbl.pack(anchor="e")
        self.genel_toplam_lbl = ttk.Label(ozet, text="GENEL TOPLAM: 0,00 TL", justify="right", font=("Segoe UI", 11, "bold"))
        self.genel_toplam_lbl.pack(anchor="e", pady=(4, 0))

    def _veritabanindan_markalari_yukle(self) -> None:
        kayitli = dict(self.db.kayitli_markalar())
        varsayilanlar = ["SIEMENS", "ABB", "PRYSMIAN", "METOP"]
        tum_markalar = sorted(set(kayitli.keys()) | set(varsayilanlar))
        self.marka_listesi = tum_markalar
        self.marka_secim_combo["values"] = self.marka_listesi
        if self.marka_listesi and self.aktif_marka_var.get() not in self.marka_listesi:
            self.aktif_marka_var.set(self.marka_listesi[0])
        self._marka_durumunu_guncelle()

    def _marka_durumunu_guncelle(self) -> None:
        marka = self.aktif_marka_adi()
        adet = self.db.marka_urun_sayisi(marka)
        if adet > 0:
            self.marka_durum_lbl.config(text=f"({adet} ürün kayıtlı)")
        else:
            self.marka_durum_lbl.config(text="(Liste yüklenmedi)")

    def aktif_marka_adi(self) -> str:
        secili = self.aktif_marka_var.get().strip().upper()
        return secili if secili else "GENEL"

    def yeni_marka_ekle(self) -> None:
        ad = simpledialog.askstring("Yeni Marka", "Marka adı girin (ör. ÖZNUR, SCHNEIDER, JÜPİTER):", parent=self.root)
        if not ad:
            return
        marka_adi = ad.strip().upper()
        if not marka_adi:
            return
        if marka_adi in self.marka_listesi:
            messagebox.showinfo("Zaten Var", f"'{marka_adi}' zaten listede mevcut.")
            self.aktif_marka_var.set(marka_adi)
            self._marka_durumunu_guncelle()
            return
        self.marka_listesi.append(marka_adi)
        self.marka_listesi.sort()
        self.marka_secim_combo["values"] = self.marka_listesi
        self.aktif_marka_var.set(marka_adi)
        self._marka_durumunu_guncelle()

    def marka_listesini_temizle(self) -> None:
        marka_adi = self.aktif_marka_adi()
        mevcut = self.db.marka_urun_sayisi(marka_adi)
        if mevcut == 0:
            messagebox.showinfo("Bilgi", f"{marka_adi} için veri tabanında kayıtlı ürün bulunmuyor.")
            return
        if not messagebox.askyesno(
            "Katalog Silme Onayı",
            f"{marka_adi} markasına ait veri tabanındaki tüm ürünler ({mevcut} kalem) kalıcı olarak silinecek.\n\nDevam etmek istiyor musunuz?",
        ):
            return
        self.db.marka_tumunu_sil(marka_adi)
        self._marka_durumunu_guncelle()
        messagebox.showinfo("Temizlendi", f"{marka_adi} kataloğu veri tabanından tamamen silindi.")

    def firma_antet_penceresi(self) -> None:
        pencere = tk.Toplevel(self.root)
        pencere.title("Firma Antet ve Logo Ayarları")
        pencere.geometry("520x250")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()

        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)

        ttk.Label(cerceve, text="Firma Unvanı:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        unvan_var = tk.StringVar(value=self.firma_bilgileri.get("unvan", ""))
        ttk.Entry(cerceve, textvariable=unvan_var, width=46).grid(row=0, column=1, columnspan=2, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="Adres:").grid(row=1, column=0, sticky="w", pady=(0, 8))
        adres_var = tk.StringVar(value=self.firma_bilgileri.get("adres", ""))
        ttk.Entry(cerceve, textvariable=adres_var, width=46).grid(row=1, column=1, columnspan=2, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="İletişim (Tel / E-posta):").grid(row=2, column=0, sticky="w", pady=(0, 8))
        iletisim_var = tk.StringVar(value=self.firma_bilgileri.get("iletisim", ""))
        ttk.Entry(cerceve, textvariable=iletisim_var, width=46).grid(row=2, column=1, columnspan=2, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="Logo Dosyası (PNG/JPG):").grid(row=3, column=0, sticky="w", pady=(0, 12))
        logo_var = tk.StringVar(value=self.firma_bilgileri.get("logo_yolu", ""))
        ttk.Entry(cerceve, textvariable=logo_var, width=34).grid(row=3, column=1, sticky="ew", pady=(0, 12))

        def logo_sec() -> None:
            yol = filedialog.askopenfilename(
                parent=pencere,
                title="Firma Logosu Seç",
                filetypes=[("Resim Dosyaları", "*.png *.jpg *.jpeg")],
            )
            if yol:
                logo_var.set(yol)

        ttk.Button(cerceve, text="Gözat", width=8, command=logo_sec).grid(row=3, column=2, padx=(6, 0), pady=(0, 12))

        def kaydet() -> None:
            self.firma_bilgileri = {
                "unvan": unvan_var.get().strip(),
                "adres": adres_var.get().strip(),
                "iletisim": iletisim_var.get().strip(),
                "logo_yolu": logo_var.get().strip(),
            }
            self._firma_ayarlarini_kaydet()
            messagebox.showinfo("Kaydedildi", "Firma antet ve logo bilgileri kaydedildi.", parent=pencere)
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.grid(row=4, column=0, columnspan=3, sticky="e")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Kaydet", command=kaydet).pack(side="right")

    @staticmethod
    def _kalem_tutarlarini_hesapla(kalem: dict) -> None:
        brut = (kalem["miktar"] * kalem["birim_fiyat"]).quantize(PARA_BIRIMI)
        iskonto = (brut * (kalem["iskonto_orani"] / Decimal("100"))).quantize(PARA_BIRIMI)
        kalem["brut_tutar"] = brut
        kalem["iskonto_tutari"] = iskonto
        kalem["net_tutar"] = brut - iskonto

    def _tablo_satirini_yenile(self, item_id: str, kalem: dict) -> None:
        doviz = kalem.get("para_birimi", "TL")
        self.tablo.item(
            item_id,
            values=(
                kalem["marka"],
                kalem["kod"] or "-",
                kalem["ad"],
                kalem["birim"],
                ondalik_goster(kalem["miktar"], sifirlari_gizle=True),
                para_format(kalem["birim_fiyat"], doviz),
                f"%{ondalik_goster(kalem['iskonto_orani'], sifirlari_gizle=True)}",
                para_format(kalem["net_tutar"], doviz),
            ),
        )

    def secili_kalemi_duzenle(self, _event=None) -> None:
        secilenler = self.tablo.selection()
        if not secilenler:
            if _event is None:
                messagebox.showinfo("Seçim Yok", "Düzenlemek için listeden bir kalem seçin.")
            return
        item_id = secilenler[0]
        index = self.tablo.index(item_id)
        if not 0 <= index < len(self.kalemler):
            return
        kalem = self.kalemler[index]

        pencere = tk.Toplevel(self.root)
        pencere.title("Kalem Düzenle")
        pencere.geometry("460x330")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()

        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)

        ttk.Label(cerceve, text="Marka:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        marka_var = tk.StringVar(value=kalem.get("marka", ""))
        marka_degerleri = sorted(set(self.marka_listesi) | {kalem.get("marka", "")})
        if "" in marka_degerleri:
            marka_degerleri.remove("")
        ttk.Combobox(
            cerceve,
            textvariable=marka_var,
            values=marka_degerleri,
            width=22,
        ).grid(row=0, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Açıklama:").grid(row=1, column=0, sticky="w", pady=(0, 8))
        ad_var = tk.StringVar(value=kalem["ad"])
        ttk.Entry(cerceve, textvariable=ad_var, width=38).grid(row=1, column=1, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="Birim:").grid(row=2, column=0, sticky="w", pady=(0, 8))
        birim_var = tk.StringVar(value=kalem["birim"])
        ttk.Combobox(
            cerceve,
            textvariable=birim_var,
            values=["Adet", "Metre", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=14,
            state="readonly",
        ).grid(row=2, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Miktar:").grid(row=3, column=0, sticky="w", pady=(0, 8))
        miktar_var = tk.StringVar(value=ondalik_goster(kalem["miktar"], sifirlari_gizle=True))
        ttk.Entry(cerceve, textvariable=miktar_var, width=16).grid(row=3, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Birim Fiyat:").grid(row=4, column=0, sticky="w", pady=(0, 8))
        fiyat_var = tk.StringVar(value=ondalik_goster(kalem["birim_fiyat"]))
        ttk.Entry(cerceve, textvariable=fiyat_var, width=16).grid(row=4, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Para Birimi:").grid(row=5, column=0, sticky="w", pady=(0, 8))
        doviz_var = tk.StringVar(value=kalem.get("para_birimi", "TL"))
        ttk.Combobox(
            cerceve,
            textvariable=doviz_var,
            values=["TL", "EUR", "USD"],
            width=10,
            state="readonly",
        ).grid(row=5, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="İskonto (%):").grid(row=6, column=0, sticky="w", pady=(0, 12))
        iskonto_var = tk.StringVar(value=ondalik_goster(kalem["iskonto_orani"], sifirlari_gizle=True))
        ttk.Entry(cerceve, textvariable=iskonto_var, width=16).grid(row=6, column=1, sticky="w", pady=(0, 12))

        def kaydet(_event=None) -> None:
            yeni_marka = marka_var.get().strip().upper()
            if not yeni_marka:
                messagebox.showwarning("Eksik Bilgi", "Marka boş bırakılamaz.", parent=pencere)
                return
            yeni_ad = ad_var.get().strip()
            if not yeni_ad:
                messagebox.showwarning("Eksik Bilgi", "Açıklama boş bırakılamaz.", parent=pencere)
                return
            try:
                yeni_miktar = sayi_oku(miktar_var.get())
                yeni_fiyat = sayi_oku(fiyat_var.get())
                yeni_iskonto = sayi_oku(iskonto_var.get())
            except ValueError:
                messagebox.showerror("Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.", parent=pencere)
                return
            if yeni_miktar <= Decimal("0") or yeni_fiyat < Decimal("0"):
                messagebox.showwarning("Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.", parent=pencere)
                return
            if not Decimal("0") <= yeni_iskonto <= Decimal("100"):
                messagebox.showwarning("Geçersiz İskonto", "İskonto oranı %0 ile %100 arasında olmalıdır.", parent=pencere)
                return

            kalem.update(
                marka=yeni_marka,
                ad=yeni_ad,
                birim=birim_var.get(),
                miktar=yeni_miktar,
                birim_fiyat=yeni_fiyat,
                para_birimi=doviz_var.get(),
                iskonto_orani=yeni_iskonto,
            )
            if yeni_marka not in self.marka_listesi:
                self.marka_listesi.append(yeni_marka)
                self.marka_listesi.sort()
                self.marka_secim_combo["values"] = self.marka_listesi
            self._kalem_tutarlarini_hesapla(kalem)
            self._tablo_satirini_yenile(item_id, kalem)
            self.toplamlari_guncelle()
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.grid(row=7, column=0, columnspan=2, sticky="e")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Kaydet", command=kaydet).pack(side="right")
        pencere.bind("<Return>", kaydet)

    def _doviz_secim_penceresi(self, marka_adi: str) -> str | None:
        pencere = tk.Toplevel(self.root)
        pencere.title(f"{marka_adi} - Para Birimi Seçimi")
        pencere.geometry("360x185")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()

        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)

        ttk.Label(
            cerceve,
            text=f"{marka_adi} fiyat listesinin para birimini seçin:\n(Excel hücre biçimindeki €/$ sembolleri okunamıyorsa\nburadan doğrudan para birimini seçebilirsiniz)",
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        secim_var = tk.StringVar(value="OTOMATIK")
        secenekler = ttk.Frame(cerceve)
        secenekler.pack(fill="x", pady=(0, 14))
        ttk.Radiobutton(secenekler, text="Otomatik", variable=secim_var, value="OTOMATIK").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(secenekler, text="TL (₺)", variable=secim_var, value="TL").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(secenekler, text="EUR (€)", variable=secim_var, value="EUR").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(secenekler, text="USD ($)", variable=secim_var, value="USD").pack(side="left")

        sonuc: dict[str, str | None] = {"deger": None}

        def onayla() -> None:
            sonuc["deger"] = secim_var.get()
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.pack(fill="x")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Devam Et", command=onayla).pack(side="right")

        self.root.wait_window(pencere)
        return sonuc["deger"]

    def marka_dosya_sec_ve_yukle(self) -> None:
        marka_adi = self.aktif_marka_adi()
        yol = filedialog.askopenfilename(
            title=f"{marka_adi} Fiyat Listesi Dosyası Seç",
            filetypes=[
                ("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv"),
                ("Excel Dosyaları", "*.xlsx *.xls"),
                ("CSV Dosyaları", "*.csv"),
            ],
        )
        if not yol:
            return
        secim = self._doviz_secim_penceresi(marka_adi)
        if not secim:
            return
        zorunlu_doviz = None if secim == "OTOMATIK" else secim
        try:
            urunler, kaynak = katalog_yukle(Path(yol), marka=marka_adi, zorunlu_doviz=zorunlu_doviz)
            if not urunler:
                messagebox.showwarning("Boş Liste", f"Dosyadan geçerli ürün okunamadı:\n{Path(yol).name}")
                return
            eklenen = self.db.marka_urunlerini_kaydet(marka_adi, urunler)
            self._marka_durumunu_guncelle()
            doviz_notu = secim if secim != "OTOMATIK" else "Otomatik"
            messagebox.showinfo(
                "Katalog Kaydedildi",
                f"{marka_adi} için {eklenen} ürün ({doviz_notu} - {kaynak}) veri tabanına kaydedildi.",
            )
        except Exception as hata:
            messagebox.showerror("Katalog Hatası", f"{marka_adi} dosyası okunamadı:\n{hata}")

    def manuel_urun_ekleme_penceresi(self) -> None:
        pencere = tk.Toplevel(self.root)
        pencere.title("Veri Tabanına Tekil Ürün Ekle / Güncelle")
        pencere.geometry("480x310")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()

        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)

        ttk.Label(cerceve, text="Marka:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        marka_var = tk.StringVar(value=self.aktif_marka_adi())
        marka_combo = ttk.Combobox(cerceve, textvariable=marka_var, values=self.marka_listesi, width=22)
        marka_combo.grid(row=0, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Ürün Kodu:").grid(row=1, column=0, sticky="w", pady=(0, 8))
        kod_var = tk.StringVar()
        ttk.Entry(cerceve, textvariable=kod_var, width=26).grid(row=1, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Ürün Açıklaması:").grid(row=2, column=0, sticky="w", pady=(0, 8))
        aciklama_var = tk.StringVar()
        ttk.Entry(cerceve, textvariable=aciklama_var, width=40).grid(row=2, column=1, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="Birim:").grid(row=3, column=0, sticky="w", pady=(0, 8))
        birim_var = tk.StringVar(value="Adet")
        ttk.Combobox(
            cerceve,
            textvariable=birim_var,
            values=["Adet", "Metre", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=14,
            state="readonly",
        ).grid(row=3, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Liste Fiyatı:").grid(row=4, column=0, sticky="w", pady=(0, 8))
        fiyat_var = tk.StringVar()
        ttk.Entry(cerceve, textvariable=fiyat_var, width=18).grid(row=4, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Para Birimi:").grid(row=5, column=0, sticky="w", pady=(0, 12))
        doviz_var = tk.StringVar(value="TL")
        ttk.Combobox(
            cerceve,
            textvariable=doviz_var,
            values=["TL", "EUR", "USD"],
            width=10,
            state="readonly",
        ).grid(row=5, column=1, sticky="w", pady=(0, 12))

        def kaydet(_event=None) -> None:
            marka = marka_var.get().strip().upper()
            kod = kod_var.get().strip()
            aciklama = aciklama_var.get().strip()
            if not marka or not kod or not aciklama:
                messagebox.showwarning("Eksik Bilgi", "Marka, ürün kodu ve açıklama alanları zorunludur.", parent=pencere)
                return
            try:
                fiyat = sayi_oku(fiyat_var.get())
            except ValueError:
                messagebox.showerror("Hatalı Fiyat", "Lütfen geçerli bir sayısal fiyat girin.", parent=pencere)
                return
            if fiyat < Decimal("0"):
                messagebox.showwarning("Geçersiz Fiyat", "Fiyat negatif olamaz.", parent=pencere)
                return

            self.db.tekil_urun_ekle(
                marka=marka,
                urun_kodu=kod,
                aciklama=aciklama,
                fiyat=fiyat,
                para_birimi=doviz_var.get(),
                birim=birim_var.get(),
            )
            if marka not in self.marka_listesi:
                self.marka_listesi.append(marka)
                self.marka_listesi.sort()
                self.marka_secim_combo["values"] = self.marka_listesi
            self.aktif_marka_var.set(marka)
            self._marka_durumunu_guncelle()
            messagebox.showinfo("Kaydedildi", f"[{marka}] {kod} veri tabanına kaydedildi.", parent=pencere)
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.grid(row=6, column=0, columnspan=2, sticky="e")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Veri Tabanına Kaydet", command=kaydet).pack(side="right")
        pencere.bind("<Return>", kaydet)

    def _urun_bilgisini_doldur(self, urun: KatalogUrunu) -> None:
        self.kod_var.set(urun.urun_kodu)
        self.ad_var.set(urun.aciklama)
        self.fiyat_var.set(ondalik_goster(urun.fiyat))
        self.doviz_var.set(urun.para_birimi if urun.para_birimi in {"TL", "EUR", "USD"} else "TL")
        if "/m]" in urun.aciklama:
            self.birim_var.set("Metre")
        else:
            self.birim_var.set("Adet")
        if urun.marka in self.marka_listesi:
            self.aktif_marka_var.set(urun.marka)
            self._marka_durumunu_guncelle()

    def urun_kodu_ara(self) -> None:
        aranan = self.kod_var.get().strip()
        if not aranan:
            self.katalog_arama_penceresi("")
            return
        aktif_marka = self.aktif_marka_adi()
        tam_eslesme = self.db.tam_kod_bul(aranan, aktif_marka) or self.db.tam_kod_bul(aranan, "TÜMÜ")
        if tam_eslesme:
            self._urun_bilgisini_doldur(tam_eslesme)
            return
        sonuclar = self.db.urun_ara(aranan, aktif_marka, limit=10)
        if not sonuclar:
            sonuclar = self.db.urun_ara(aranan, "TÜMÜ", limit=10)
            baslangic_marka = "TÜMÜ"
        else:
            baslangic_marka = aktif_marka

        if len(sonuclar) == 1:
            self._urun_bilgisini_doldur(sonuclar[0])
        elif sonuclar:
            self.katalog_arama_penceresi(aranan, baslangic_marka)
        else:
            messagebox.showinfo("Bulunamadı", f"Veri tabanında '{aranan}' ile eşleşen ürün bulunamadı.")

    def katalog_arama_penceresi(self, baslangic_arama: str = "", baslangic_marka: str | None = None) -> None:
        kayitli_markalar = [m for m, _ in self.db.kayitli_markalar()]
        if not kayitli_markalar:
            messagebox.showwarning("Veri Tabanı Boş", "Henüz veri tabanına hiçbir marka kataloğu yüklenmemiş.")
            return

        pencere = tk.Toplevel(self.root)
        pencere.title("Veri Tabanında Ürün Ara")
        pencere.geometry("960x480")
        pencere.transient(self.root)
        pencere.grab_set()

        ust = ttk.Frame(pencere, padding=10)
        ust.pack(fill="x")

        ttk.Label(ust, text="Marka Filtresi:").pack(side="left", padx=(0, 6))
        secili_marka = baslangic_marka if baslangic_marka in kayitli_markalar else "TÜMÜ"
        marka_filtre_var = tk.StringVar(value=secili_marka)
        marka_combo = ttk.Combobox(
            ust,
            textvariable=marka_filtre_var,
            values=["TÜMÜ"] + kayitli_markalar,
            width=16,
            state="readonly",
        )
        marka_combo.pack(side="left", padx=(0, 14))

        ttk.Label(ust, text="Kod veya Açıklama (örn: NYA 1,5 / 36W bant):").pack(side="left", padx=(0, 6))
        arama_var = tk.StringVar(value=baslangic_arama)
        arama_entry = ttk.Entry(ust, textvariable=arama_var)
        arama_entry.pack(side="left", fill="x", expand=True)
        arama_entry.focus_set()

        bilgi_lbl = ttk.Label(pencere, text="", foreground="#555")
        bilgi_lbl.pack(anchor="w", padx=12, pady=(0, 4))

        tablo_cerceve = ttk.Frame(pencere, padding=(10, 0, 10, 10))
        tablo_cerceve.pack(fill="both", expand=True)

        tablo = ttk.Treeview(tablo_cerceve, columns=("marka", "kod", "aciklama", "fiyat"), show="headings", height=15)
        tablo.heading("marka", text="Marka")
        tablo.heading("kod", text="Ürün Kodu")
        tablo.heading("aciklama", text="Açıklama")
        tablo.heading("fiyat", text="Liste Fiyatı")
        tablo.column("marka", width=110, anchor="center")
        tablo.column("kod", width=150, anchor="w")
        tablo.column("aciklama", width=510, anchor="w")
        tablo.column("fiyat", width=140, anchor="e")

        kaydirma = ttk.Scrollbar(tablo_cerceve, orient="vertical", command=tablo.yview)
        tablo.configure(yscrollcommand=kaydirma.set)
        tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        eslesmeler: dict[str, KatalogUrunu] = {}

        def listeyi_guncelle(*_args) -> None:
            for oge in tablo.get_children():
                tablo.delete(oge)
            eslesmeler.clear()
            sorgu = arama_var.get().strip()
            secilen_m = marka_filtre_var.get()
            sonuclar = self.db.urun_ara(sorgu, secilen_m, limit=300)
            for urun in sonuclar:
                iid = tablo.insert(
                    "",
                    "end",
                    values=(urun.marka, urun.urun_kodu, urun.aciklama, para_format(urun.fiyat, urun.para_birimi)),
                )
                eslesmeler[iid] = urun
            bilgi_lbl.config(text=f"{len(sonuclar)} sonuç listelendi (Aktarmak için satıra çift tıklayın).")

        def gecikmeli_guncelle(*_args) -> None:
            if self._arama_zamanlayici is not None:
                pencere.after_cancel(self._arama_zamanlayici)
            self._arama_zamanlayici = pencere.after(150, listeyi_guncelle)

        def secili_aktar(_event=None) -> None:
            secili = tablo.selection()
            if secili:
                urun = eslesmeler.get(secili[0])
                if urun:
                    self._urun_bilgisini_doldur(urun)
                    pencere.destroy()

        arama_var.trace_add("write", gecikmeli_guncelle)
        marka_combo.bind("<<ComboboxSelected>>", listeyi_guncelle)
        tablo.bind("<Double-1>", secili_aktar)
        tablo.bind("<Return>", secili_aktar)
        listeyi_guncelle()

    def kalem_ekle(self) -> None:
        marka = self.aktif_marka_adi()
        kod = self.kod_var.get().strip()
        ad = self.ad_var.get().strip()
        doviz = self.doviz_var.get().strip().upper() or "TL"
        if not ad:
            messagebox.showwarning("Eksik Bilgi", "Lütfen bir ürün veya hizmet açıklaması girin.")
            return
        try:
            miktar = sayi_oku(self.miktar_var.get())
            birim_fiyat = sayi_oku(self.fiyat_var.get())
            iskonto = sayi_oku(self.kalem_iskonto_var.get())
        except ValueError:
            messagebox.showerror("Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.")
            return
        if miktar <= Decimal("0") or birim_fiyat < Decimal("0"):
            messagebox.showwarning("Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.")
            return
        if not Decimal("0") <= iskonto <= Decimal("100"):
            messagebox.showwarning("Geçersiz İskonto", "Kalem iskontosu %0 ile %100 arasında olmalıdır.")
            return

        kalem = {
            "marka": marka,
            "kod": kod,
            "ad": ad,
            "birim": self.birim_var.get(),
            "miktar": miktar,
            "birim_fiyat": birim_fiyat,
            "para_birimi": doviz,
            "iskonto_orani": iskonto,
            "brut_tutar": Decimal("0.00"),
            "iskonto_tutari": Decimal("0.00"),
            "net_tutar": Decimal("0.00"),
        }
        self._kalem_tutarlarini_hesapla(kalem)
        self.kalemler.append(kalem)

        item_id = self.tablo.insert("", "end", values=("",) * 8)
        self._tablo_satirini_yenile(item_id, kalem)

        self.kod_var.set("")
        self.ad_var.set("")
        self.miktar_var.set("1")
        self.fiyat_var.set("")
        self.doviz_var.set("TL")
        self.kalem_iskonto_var.set("0")
        self.kod_entry.focus_set()
        self.toplamlari_guncelle()

    def secili_kalemi_sil(self) -> None:
        secilenler = self.tablo.selection()
        if not secilenler:
            messagebox.showinfo("Seçim Yok", "Silmek için listeden bir kalem seçin.")
            return
        indeksler = sorted((self.tablo.index(item) for item in secilenler), reverse=True)
        for item in secilenler:
            self.tablo.delete(item)
        for index in indeksler:
            if 0 <= index < len(self.kalemler):
                self.kalemler.pop(index)
        self.toplamlari_guncelle()

    def tumunu_temizle(self) -> None:
        if not self.kalemler:
            return
        if not messagebox.askyesno("Onay", "Listede yer alan tüm kalemler silinecek. Emin misiniz?"):
            return
        self.kalemler.clear()
        for item in self.tablo.get_children():
            self.tablo.delete(item)
        self.toplamlari_guncelle()

    def doviz_bazli_ozet(self) -> dict[str, dict[str, Decimal]]:
        try:
            kdv = max(Decimal("0"), min(Decimal("100"), sayi_oku(self.kdv_var.get())))
        except ValueError:
            kdv = Decimal("0")

        ozetler: dict[str, dict[str, Decimal]] = {}
        for k in self.kalemler:
            dvz = k.get("para_birimi", "TL")
            if dvz not in ozetler:
                ozetler[dvz] = {
                    "brut": Decimal("0.00"),
                    "iskonto": Decimal("0.00"),
                    "ara": Decimal("0.00"),
                    "kdv_orani": kdv,
                    "kdv_tutari": Decimal("0.00"),
                    "genel": Decimal("0.00"),
                }
            ozetler[dvz]["brut"] += k["brut_tutar"]
            ozetler[dvz]["iskonto"] += k["iskonto_tutari"]
            ozetler[dvz]["ara"] += k["net_tutar"]

        for dvz, veri in ozetler.items():
            veri["kdv_tutari"] = (veri["ara"] * (kdv / Decimal("100"))).quantize(PARA_BIRIMI)
            veri["genel"] = veri["ara"] + veri["kdv_tutari"]
        return ozetler

    def toplamlari_guncelle(self) -> None:
        ozetler = self.doviz_bazli_ozet()
        if not ozetler:
            self.ozet_metin_lbl.config(text="Henüz kalem eklenmedi.")
            self.genel_toplam_lbl.config(text="GENEL TOPLAM: 0,00 TL")
            return

        ara_satirlar = []
        genel_satirlar = []
        for dvz in ("TL", "EUR", "USD"):
            if dvz in ozetler:
                v = ozetler[dvz]
                ara_satirlar.append(
                    f"[{dvz}] Brüt: {para_format(v['brut'], dvz)} | İskonto: -{para_format(v['iskonto'], dvz)} | Ara Toplam: {para_format(v['ara'], dvz)} | KDV: +{para_format(v['kdv_tutari'], dvz)}"
                )
                genel_satirlar.append(f"{para_format(v['genel'], dvz)}")

        self.ozet_metin_lbl.config(text="\n".join(ara_satirlar))
        self.genel_toplam_lbl.config(text="GENEL TOPLAM:  " + "   +   ".join(genel_satirlar))
