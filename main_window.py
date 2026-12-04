from __future__ import annotations

from decimal import Decimal
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from catalog_service import katalog_yukle
from formatters import PARA_BIRIMI, ondalik_goster, sayi_oku, tl_format
from models import KatalogUrunu, MarkaKatalogu

PARA_BIRIMLERI: tuple[str, ...] = ("TL", "EUR", "USD")
PARA_SEMBOL_HARITASI: dict[str, str] = {
    "TL": "TL",
    "EUR": "EUR",
    "USD": "USD",
}


def para_format(tutar: Decimal, para_birimi: str = "TL") -> str:
    birim = para_birimi if para_birimi in PARA_SEMBOL_HARITASI else "TL"
    if birim == "TL":
        return tl_format(tutar)
    # tl_format çıktısındaki son para birimi ifadesini seçilen para birimine uyarlar
    baz = tl_format(tutar).rsplit(" ", 1)[0]
    return f"{baz} {PARA_SEMBOL_HARITASI[birim]}"


class TeklifUygulamasi:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Fiyat Teklifi Hesaplayıcı")
        self.root.geometry("1120x700")
        self.root.minsize(920, 600)

        self.kalemler: list[dict] = []
        self.markalar: dict[str, MarkaKatalogu] = {
            "SIEMENS": MarkaKatalogu(marka="SIEMENS"),
            "METOP": MarkaKatalogu(marka="METOP"),
        }
        self.sekme_durum_varlar: dict[str, tk.StringVar] = {}
        self._arama_zamanlayici: str | None = None

        self._arayuz_olustur()
        self._varsayilan_katalog_yukle()

    def _arayuz_olustur(self) -> None:
        self.ana_cerceve = ttk.Frame(self.root, padding=14)
        self.ana_cerceve.pack(fill="both", expand=True)
        ana = self.ana_cerceve

        marka_kutu = ttk.LabelFrame(ana, text="Marka Katalogları", padding=8)
        marka_kutu.pack(fill="x", pady=(0, 10))
        ust = ttk.Frame(marka_kutu)
        ust.pack(fill="x", pady=(0, 6))
        ttk.Label(ust, text="Aktif markayı seçin veya yeni marka sekmesi ekleyin:").pack(side="left")
        ttk.Button(ust, text="+ Marka Sekmesi Ekle", command=self.yeni_marka_sekmesi_ekle).pack(side="right")

        self.marka_notebook = ttk.Notebook(marka_kutu)
        self.marka_notebook.pack(fill="x")
        for marka_adi in list(self.markalar):
            self._marka_sekmesi_olustur(marka_adi)

        musteri = ttk.LabelFrame(ana, text="Müşteri ve Teklif Bilgileri", padding=10)
        musteri.pack(fill="x", pady=(0, 10))
        ttk.Label(musteri, text="Teklif No:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.teklif_no_var = tk.StringVar(value="TKL-2026-001")
        ttk.Entry(musteri, textvariable=self.teklif_no_var, width=18).grid(row=0, column=1, padx=(0, 16))
        ttk.Label(musteri, text="Müşteri / Firma:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.musteri_var = tk.StringVar()
        ttk.Entry(musteri, textvariable=self.musteri_var, width=42).grid(row=0, column=3, sticky="ew")
        musteri.columnconfigure(3, weight=1)

        kalem = ttk.LabelFrame(ana, text="Yeni Kalem Ekle", padding=10)
        kalem.pack(fill="x", pady=(0, 10))

        ttk.Label(kalem, text="Ürün Kodu:").grid(row=0, column=0, sticky="w")
        kod_cerceve = ttk.Frame(kalem)
        kod_cerceve.grid(row=1, column=0, padx=(0, 8), sticky="ew")
        self.kod_var = tk.StringVar()
        self.kod_entry = ttk.Entry(kod_cerceve, textvariable=self.kod_var, width=16)
        self.kod_entry.pack(side="left", fill="x", expand=True)
        self.kod_entry.bind("<Return>", lambda _e: self.urun_kodu_ara())
        ttk.Button(kod_cerceve, text="Bul", width=5, command=self.urun_kodu_ara).pack(side="left", padx=(4, 0))
        ttk.Button(kod_cerceve, text="Ara", width=5, command=self.katalog_arama_penceresi).pack(side="left", padx=(4, 0))

        ttk.Label(kalem, text="Ürün / Hizmet Açıklaması:").grid(row=0, column=1, sticky="w")
        self.ad_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.ad_var, width=28).grid(row=1, column=1, padx=(0, 8), sticky="ew")

        ttk.Label(kalem, text="Birim:").grid(row=0, column=2, sticky="w")
        self.birim_var = tk.StringVar(value="Adet")
        ttk.Combobox(
            kalem,
            textvariable=self.birim_var,
            values=["Adet", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=7,
            state="readonly",
        ).grid(row=1, column=2, padx=(0, 8))

        ttk.Label(kalem, text="Miktar:").grid(row=0, column=3, sticky="w")
        self.miktar_var = tk.StringVar(value="1")
        ttk.Entry(kalem, textvariable=self.miktar_var, width=7).grid(row=1, column=3, padx=(0, 8))

        ttk.Label(kalem, text="Liste Fiyatı:").grid(row=0, column=4, sticky="w")
        self.fiyat_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.fiyat_var, width=11).grid(row=1, column=4, padx=(0, 8))

        ttk.Label(kalem, text="Para Birimi:").grid(row=0, column=5, sticky="w")
        self.para_birimi_var = tk.StringVar(value="TL")
        ttk.Combobox(
            kalem,
            textvariable=self.para_birimi_var,
            values=list(PARA_BIRIMLERI),
            width=7,
            state="readonly",
        ).grid(row=1, column=5, padx=(0, 8))

        ttk.Label(kalem, text="İskonto (%):").grid(row=0, column=6, sticky="w")
        self.kalem_iskonto_var = tk.StringVar(value="0")
        ttk.Entry(kalem, textvariable=self.kalem_iskonto_var, width=8).grid(row=1, column=6, padx=(0, 8))

        ttk.Button(kalem, text="Kalem Ekle", command=self.kalem_ekle).grid(row=1, column=7, padx=(4, 0))
        kalem.columnconfigure(0, weight=2)
        kalem.columnconfigure(1, weight=3)

        liste = ttk.LabelFrame(ana, text="Teklif Kalemleri (Düzenlemek için satıra çift tıklayın)", padding=10)
        liste.pack(fill="both", expand=True, pady=(0, 10))
        kolonlar = ("marka", "kod", "ad", "birim", "miktar", "birim_fiyat", "para_birimi", "iskonto", "net_tutar")
        basliklar = ("Marka", "Ürün Kodu", "Ürün / Hizmet", "Birim", "Miktar", "Birim Fiyat", "Para Birimi", "İskonto (%)", "Net Tutar")
        genislikler = (90, 140, 260, 65, 65, 110, 85, 80, 125)
        self.tablo = ttk.Treeview(liste, columns=kolonlar, show="headings", height=8)
        for kolon, baslik, genislik in zip(kolonlar, basliklar, genislikler):
            self.tablo.heading(kolon, text=baslik)
            anchor = (
                "e"
                if kolon in ("miktar", "birim_fiyat", "iskonto", "net_tutar")
                else ("center" if kolon in ("marka", "birim", "para_birimi") else "w")
            )
            self.tablo.column(kolon, width=genislik, anchor=anchor)
        self.tablo.bind("<Double-1>", self.secili_kalemi_duzenle)

        kaydirma = ttk.Scrollbar(liste, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=kaydirma.set)
        self.tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        butonlar = ttk.Frame(ana)
        butonlar.pack(fill="x", pady=(0, 10))
        ttk.Button(butonlar, text="Seçili Kalemi Düzenle", command=self.secili_kalemi_duzenle).pack(side="left")
        ttk.Button(butonlar, text="Seçili Kalemi Sil", command=self.secili_kalemi_sil).pack(side="left", padx=(8, 0))
        ttk.Button(butonlar, text="Tümünü Temizle", command=self.tumunu_temizle).pack(side="left", padx=(8, 0))

        alt = ttk.Frame(ana)
        alt.pack(fill="x")
        vergi = ttk.LabelFrame(alt, text="KDV Oranı", padding=10)
        vergi.pack(side="left", fill="y", padx=(0, 12))
        ttk.Label(vergi, text="KDV (%):").grid(row=0, column=0, sticky="w")
        self.kdv_var = tk.StringVar(value="20")
        self.kdv_var.trace_add("write", lambda *_: self.toplamlari_guncelle())
        ttk.Entry(vergi, textvariable=self.kdv_var, width=10).grid(row=0, column=1, padx=(6, 0))

        ozet = ttk.LabelFrame(alt, text="Tutar Özeti", padding=10)
        ozet.pack(side="right", fill="x", expand=True)
        self.ozet_icerik = ttk.Frame(ozet)
        self.ozet_icerik.pack(fill="x", anchor="e")
        self.toplamlari_guncelle()

    @staticmethod
    def _kalem_tutarlarini_hesapla(kalem: dict) -> None:
        brut = (kalem["miktar"] * kalem["birim_fiyat"]).quantize(PARA_BIRIMI)
        iskonto = (brut * (kalem["iskonto_orani"] / Decimal("100"))).quantize(PARA_BIRIMI)
        kalem["brut_tutar"] = brut
        kalem["iskonto_tutari"] = iskonto
        kalem["net_tutar"] = brut - iskonto

    def _tablo_satirini_yenile(self, item_id: str, kalem: dict) -> None:
        pb = kalem.get("para_birimi", "TL")
        self.tablo.item(
            item_id,
            values=(
                kalem["marka"],
                kalem["kod"] or "-",
                kalem["ad"],
                kalem["birim"],
                ondalik_goster(kalem["miktar"], sifirlari_gizle=True),
                para_format(kalem["birim_fiyat"], pb),
                pb,
                f"%{ondalik_goster(kalem['iskonto_orani'], sifirlari_gizle=True)}",
                para_format(kalem["net_tutar"], pb),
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
        pencere.geometry("460x295")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()

        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)
        ttk.Label(cerceve, text="Açıklama:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        ad_var = tk.StringVar(value=kalem["ad"])
        ttk.Entry(cerceve, textvariable=ad_var, width=38).grid(row=0, column=1, sticky="ew", pady=(0, 8))

        ttk.Label(cerceve, text="Birim:").grid(row=1, column=0, sticky="w", pady=(0, 8))
        birim_var = tk.StringVar(value=kalem["birim"])
        ttk.Combobox(
            cerceve,
            textvariable=birim_var,
            values=["Adet", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=14,
            state="readonly",
        ).grid(row=1, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Miktar:").grid(row=2, column=0, sticky="w", pady=(0, 8))
        miktar_var = tk.StringVar(value=ondalik_goster(kalem["miktar"], sifirlari_gizle=True))
        ttk.Entry(cerceve, textvariable=miktar_var, width=16).grid(row=2, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Birim Fiyat:").grid(row=3, column=0, sticky="w", pady=(0, 8))
        fiyat_var = tk.StringVar(value=ondalik_goster(kalem["birim_fiyat"]))
        ttk.Entry(cerceve, textvariable=fiyat_var, width=16).grid(row=3, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Para Birimi:").grid(row=4, column=0, sticky="w", pady=(0, 8))
        pb_var = tk.StringVar(value=kalem.get("para_birimi", "TL"))
        ttk.Combobox(
            cerceve,
            textvariable=pb_var,
            values=list(PARA_BIRIMLERI),
            width=14,
            state="readonly",
        ).grid(row=4, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="İskonto (%):").grid(row=5, column=0, sticky="w", pady=(0, 12))
        iskonto_var = tk.StringVar(value=ondalik_goster(kalem["iskonto_orani"], sifirlari_gizle=True))
        ttk.Entry(cerceve, textvariable=iskonto_var, width=16).grid(row=5, column=1, sticky="w", pady=(0, 12))

        def kaydet(_event=None) -> None:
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
                ad=yeni_ad,
                birim=birim_var.get(),
                miktar=yeni_miktar,
                birim_fiyat=yeni_fiyat,
                para_birimi=pb_var.get(),
                iskonto_orani=yeni_iskonto,
            )
            self._kalem_tutarlarini_hesapla(kalem)
            self._tablo_satirini_yenile(item_id, kalem)
            self.toplamlari_guncelle()
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.grid(row=6, column=0, columnspan=2, sticky="e")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Kaydet", command=kaydet).pack(side="right")
        pencere.bind("<Return>", kaydet)

    def _marka_sekmesi_olustur(self, marka_adi: str) -> None:
        sekme = ttk.Frame(self.marka_notebook, padding=8)
        self.marka_notebook.add(sekme, text=marka_adi)
        durum_var = tk.StringVar(value="Excel veya CSV listesi yüklenmedi.")
        self.sekme_durum_varlar[marka_adi] = durum_var
        ttk.Label(sekme, textvariable=durum_var).pack(side="left", fill="x", expand=True)
        ttk.Button(
            sekme,
            text=f"{marka_adi} Dosya Seç (Excel/CSV)",
            command=lambda m=marka_adi: self.marka_dosya_sec_ve_yukle(m),
        ).pack(side="right")

    def yeni_marka_sekmesi_ekle(self) -> None:
        ad = simpledialog.askstring("Yeni Marka", "Marka adı girin (ör. SCHNEIDER, ABB):", parent=self.root)
        if not ad:
            return
        marka_adi = ad.strip().upper()
        if not marka_adi:
            return
        if marka_adi in self.markalar:
            messagebox.showinfo("Zaten Var", f"'{marka_adi}' sekmesi zaten mevcut.")
            return
        self.markalar[marka_adi] = MarkaKatalogu(marka=marka_adi)
        self._marka_sekmesi_olustur(marka_adi)
        self.marka_notebook.select(len(self.marka_notebook.tabs()) - 1)

    def aktif_marka_adi(self) -> str:
        secili = self.marka_notebook.select()
        return "GENEL" if not secili else self.marka_notebook.tab(secili, "text")

    def _varsayilan_katalog_yukle(self) -> None:
        for aday in (Path("SIEMENS.xlsx"), Path("SIEMENS.csv")):
            if aday.exists():
                sayfa = "₺ & € Fiyatlı Ürünler" if aday.suffix.lower() in {".xlsx", ".xls"} else None
                self._marka_katalogunu_oku("SIEMENS", aday, sayfa)
                break

    def _marka_katalogunu_oku(self, marka_adi: str, yol: Path, sayfa_adi: str | None = None) -> None:
        try:
            urunler, kaynak = katalog_yukle(yol, marka=marka_adi, sayfa_adi=sayfa_adi)
            self.markalar[marka_adi] = MarkaKatalogu(
                marka=marka_adi,
                dosya_adi=yol.name,
                sayfa_adi=kaynak,
                urunler=urunler,
            )
            self.sekme_durum_varlar[marka_adi].set(f"{yol.name} [{kaynak}] — {len(urunler)} ürün yüklendi")
        except Exception as hata:
            messagebox.showerror("Katalog Hatası", f"{marka_adi} dosyası okunamadı:\n{hata}")

    def marka_dosya_sec_ve_yukle(self, marka_adi: str) -> None:
        yol = filedialog.askopenfilename(
            title=f"{marka_adi} Fiyat Listesi Dosyası Seç",
            filetypes=[
                ("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv"),
                ("Excel Dosyaları", "*.xlsx *.xls"),
                ("CSV Dosyaları", "*.csv"),
            ],
        )
        if yol:
            self._marka_katalogunu_oku(marka_adi, Path(yol))

    def _urun_bilgisini_doldur(self, urun: KatalogUrunu) -> None:
        self.kod_var.set(urun.urun_kodu)
        self.ad_var.set(urun.aciklama)
        self.fiyat_var.set(ondalik_goster(urun.fiyat))
        if "[TL/m]" in urun.aciklama:
            self.birim_var.set("Metre")
        else:
            self.birim_var.set("Adet")

    def urun_kodu_ara(self) -> None:
        aranan = self.kod_var.get().strip().upper()
        if not aranan:
            messagebox.showinfo("Kod Girin", "Lütfen aranacak bir ürün kodu girin.")
            return
        marka = self.aktif_marka_adi()
        katalog = self.markalar.get(marka)
        if not katalog or not katalog.urunler:
            messagebox.showwarning("Katalog Yok", f"Önce '{marka}' sekmesi için Excel veya CSV kataloğu yükleyin.")
            return
        if aranan in katalog.urunler:
            self._urun_bilgisini_doldur(katalog.urunler[aranan])
            return
        eslesenler = [u for k, u in katalog.urunler.items() if aranan in k or aranan in u.aciklama.upper()]
        if len(eslesenler) == 1:
            self._urun_bilgisini_doldur(eslesenler[0])
        elif eslesenler:
            self.katalog_arama_penceresi(self.kod_var.get().strip())
        else:
            messagebox.showinfo("Bulunamadı", f"[{marka}] '{aranan}' ile eşleşen ürün bulunamadı.")

    def katalog_arama_penceresi(self, baslangic_arama: str = "") -> None:
        marka = self.aktif_marka_adi()
        katalog = self.markalar.get(marka)
        if not katalog or not katalog.urunler:
            messagebox.showwarning("Katalog Yok", f"Önce '{marka}' sekmesi için Excel veya CSV kataloğu yükleyin.")
            return
        pencere = tk.Toplevel(self.root)
        pencere.title(f"{marka} Katalogda Ürün Ara")
        pencere.geometry("840x430")
        pencere.transient(self.root)
        pencere.grab_set()

        ust = ttk.Frame(pencere, padding=10)
        ust.pack(fill="x")
        ttk.Label(ust, text=f"{marka} Kod / Açıklama:").pack(side="left", padx=(0, 6))
        arama_var = tk.StringVar(value=baslangic_arama)
        arama_entry = ttk.Entry(ust, textvariable=arama_var)
        arama_entry.pack(side="left", fill="x", expand=True)
        arama_entry.focus_set()

        tablo = ttk.Treeview(pencere, columns=("kod", "aciklama", "fiyat"), show="headings", height=14)
        tablo.heading("kod", text="Ürün Kodu")
        tablo.heading("aciklama", text="Açıklama")
        tablo.heading("fiyat", text="Liste Fiyatı")
        tablo.column("kod", width=180, anchor="w")
        tablo.column("aciklama", width=500, anchor="w")
        tablo.column("fiyat", width=130, anchor="e")

        kaydirma = ttk.Scrollbar(pencere, orient="vertical", command=tablo.yview)
        tablo.configure(yscrollcommand=kaydirma.set)
        tablo.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=(0, 10))
        kaydirma.pack(side="right", fill="y", padx=(0, 10), pady=(0, 10))

        eslesmeler: dict[str, KatalogUrunu] = {}

        def listeyi_guncelle(*_args) -> None:
            for oge in tablo.get_children():
                tablo.delete(oge)
            eslesmeler.clear()
            filtre = arama_var.get().strip().upper()
            sayac = 0
            for kod, urun in katalog.urunler.items():
                if not filtre or filtre in kod or filtre in urun.aciklama.upper():
                    iid = tablo.insert("", "end", values=(urun.urun_kodu, urun.aciklama, tl_format(urun.fiyat)))
                    eslesmeler[iid] = urun
                    sayac += 1
                    if sayac >= 250:
                        break

        def gecikmeli_guncelle(*_args) -> None:
            if self._arama_zamanlayici is not None:
                pencere.after_cancel(self._arama_zamanlayici)
            self._arama_zamanlayici = pencere.after(180, listeyi_guncelle)

        def secili_aktar(_event=None) -> None:
            secili = tablo.selection()
            if secili:
                urun = eslesmeler.get(secili[0])
                if urun:
                    self._urun_bilgisini_doldur(urun)
                    pencere.destroy()

        arama_var.trace_add("write", gecikmeli_guncelle)
        tablo.bind("<Double-1>", secili_aktar)
        listeyi_guncelle()

    def kalem_ekle(self) -> None:
        marka = self.aktif_marka_adi()
        kod = self.kod_var.get().strip()
        ad = self.ad_var.get().strip()
        para_birimi = self.para_birimi_var.get()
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
            "para_birimi": para_birimi,
            "iskonto_orani": iskonto,
            "brut_tutar": Decimal("0.00"),
            "iskonto_tutari": Decimal("0.00"),
            "net_tutar": Decimal("0.00"),
        }
        self._kalem_tutarlarini_hesapla(kalem)
        self.kalemler.append(kalem)
        item_id = self.tablo.insert("", "end", values=("",) * 9)
        self._tablo_satirini_yenile(item_id, kalem)
        self.kod_var.set("")
        self.ad_var.set("")
        self.miktar_var.set("1")
        self.fiyat_var.set("")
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

    def toplamlari_guncelle(self) -> None:
        if not hasattr(self, "ozet_icerik"):
            return
        for widget in self.ozet_icerik.winfo_children():
            widget.destroy()

        try:
            kdv = max(Decimal("0"), min(Decimal("100"), sayi_oku(self.kdv_var.get())))
        except ValueError:
            kdv = Decimal("0")

        aktif_birimler = [pb for pb in PARA_BIRIMLERI if any(k.get("para_birimi", "TL") == pb for k in self.kalemler)]
        if not aktif_birimler:
            aktif_birimler = ["TL"]

        for idx, pb in enumerate(aktif_birimler):
            pb_kalemler = [k for k in self.kalemler if k.get("para_birimi", "TL") == pb]
            brut = sum((k["brut_tutar"] for k in pb_kalemler), Decimal("0.00"))
            iskonto = sum((k["iskonto_tutari"] for k in pb_kalemler), Decimal("0.00"))
            ara = sum((k["net_tutar"] for k in pb_kalemler), Decimal("0.00"))
            kdv_tutari = (ara * (kdv / Decimal("100"))).quantize(PARA_BIRIMI)
            genel = ara + kdv_tutari

            blok = ttk.Frame(self.ozet_icerik)
            blok.pack(side="right", padx=(18 if idx > 0 else 0, 0), anchor="n")

            ttk.Label(blok, text=f"Brüt Toplam: {para_format(brut, pb)}").pack(anchor="e")
            ttk.Label(blok, text=f"Toplam Kalem İskontosu: -{para_format(iskonto, pb)}").pack(anchor="e")
            ttk.Label(blok, text=f"Net Ara Toplam: {para_format(ara, pb)}").pack(anchor="e")
            ttk.Label(
                blok,
                text=f"KDV Tutarı (%{ondalik_goster(kdv, sifirlari_gizle=True)}): +{para_format(kdv_tutari, pb)}",
            ).pack(anchor="e")
            ttk.Label(
                blok,
                text=f"GENEL TOPLAM ({pb}): {para_format(genel, pb)}",
                font=("Segoe UI", 11, "bold"),
            ).pack(anchor="e", pady=(6, 0))
