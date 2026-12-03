from dataclasses import dataclass
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import pandas as pd


@dataclass
class KatalogUrunu:
    marka: str
    urun_kodu: str
    aciklama: str
    fiyat: float


@dataclass
class MarkaKatalogu:
    marka: str
    dosya_adi: str = ""
    sayfa_adi: str = ""
    urunler: dict[str, KatalogUrunu] | None = None

    def __post_init__(self) -> None:
        if self.urunler is None:
            self.urunler = {}


def _sayi_oku(deger) -> float:
    temiz = str(deger).strip().replace("₺", "").replace("TL", "").strip()
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")
    return float(temiz)


def _tl_format(tutar: float) -> str:
    return f"{tutar:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + " TL"


def _df_katalog_ayristir(df: pd.DataFrame, marka: str) -> dict[str, KatalogUrunu]:
    df = df.dropna(how="all")
    df.columns = [str(c).strip() for c in df.columns]
    if len(df.columns) == 0:
        return {}

    kod_col = next((c for c in df.columns if "kod" in c.lower()), df.columns[0])
    acik_col = next(
        (c for c in df.columns if "açıklama" in c.lower() or "aciklama" in c.lower()),
        df.columns[1] if len(df.columns) > 1 else df.columns[0],
    )
    fiyat_col = next(
        (c for c in df.columns if "fiyat" in c.lower() or "₺" in c.lower() or "tl" in c.lower()),
        df.columns[2] if len(df.columns) > 2 else df.columns[-1],
    )

    urunler: dict[str, KatalogUrunu] = {}
    for _, satir in df.iterrows():
        kod_raw = satir.get(kod_col)
        if pd.isna(kod_raw):
            continue
        kod = str(kod_raw).strip()
        if not kod:
            continue

        aciklama = "" if pd.isna(satir.get(acik_col)) else str(satir.get(acik_col)).strip()
        try:
            fiyat = _sayi_oku(satir.get(fiyat_col, 0))
        except (ValueError, TypeError):
            fiyat = 0.0

        urunler[kod.upper()] = KatalogUrunu(
            marka=marka,
            urun_kodu=kod,
            aciklama=aciklama,
            fiyat=max(0.0, fiyat),
        )

    return urunler


def excel_katalog_yukle(
    dosya_yolu: str | Path, marka: str, sayfa_adi: str | None = None
) -> tuple[dict[str, KatalogUrunu], str]:
    xls = pd.ExcelFile(dosya_yolu)
    hedef_sayfa = sayfa_adi if sayfa_adi in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(dosya_yolu, sheet_name=hedef_sayfa)
    return _df_katalog_ayristir(df, marka), hedef_sayfa


def csv_katalog_yukle(dosya_yolu: str | Path, marka: str) -> tuple[dict[str, KatalogUrunu], str]:
    encodings = ["utf-8-sig", "cp1254", "latin1"]
    son_hata: Exception | None = None
    df: pd.DataFrame | None = None

    for enc in encodings:
        try:
            df = pd.read_csv(dosya_yolu, encoding=enc, sep=None, engine="python")
            break
        except Exception as exc:
            son_hata = exc

    if df is None:
        raise ValueError(f"CSV dosyası okunamadı: {son_hata}")

    return _df_katalog_ayristir(df, marka), "CSV"


def katalog_yukle(
    dosya_yolu: str | Path, marka: str, sayfa_adi: str | None = None
) -> tuple[dict[str, KatalogUrunu], str]:
    yol = Path(dosya_yolu)
    uzanti = yol.suffix.lower()
    if uzanti == ".csv":
        return csv_katalog_yukle(yol, marka=marka)
    if uzanti in {".xlsx", ".xls"}:
        return excel_katalog_yukle(yol, marka=marka, sayfa_adi=sayfa_adi)
    raise ValueError(f"Desteklenmeyen dosya formatı: '{uzanti}'. Lütfen .xlsx, .xls veya .csv seçin.")


class TeklifUygulamasi:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Fiyat Teklifi Hesaplayıcı (Marka Sekmeli & Kalem İskontolu)")
        self.root.geometry("1040x680")
        self.root.minsize(880, 580)

        self.kalemler: list[dict] = []
        self.markalar: dict[str, MarkaKatalogu] = {
            "SIEMENS": MarkaKatalogu(marka="SIEMENS"),
            "METOP": MarkaKatalogu(marka="METOP"),
        }
        self.sekme_durum_varlar: dict[str, tk.StringVar] = {}

        self._arayuz_olustur()
        self._varsayilan_katalog_yukle()

    def _arayuz_olustur(self) -> None:
        ana_cerceve = ttk.Frame(self.root, padding=14)
        ana_cerceve.pack(fill="both", expand=True)

        # 0. Marka Sekmeleri ve Excel / CSV Katalog Bağlantısı
        marka_kutu = ttk.LabelFrame(ana_cerceve, text="Marka Katalogları", padding=8)
        marka_kutu.pack(fill="x", pady=(0, 10))

        ust_bar = ttk.Frame(marka_kutu)
        ust_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(ust_bar, text="Aktif markayı seçin veya yeni marka sekmesi ekleyin:").pack(side="left")
        ttk.Button(ust_bar, text="+ Marka Sekmesi Ekle", command=self.yeni_marka_sekmesi_ekle).pack(side="right")

        self.marka_notebook = ttk.Notebook(marka_kutu)
        self.marka_notebook.pack(fill="x")

        for marka_adi in list(self.markalar.keys()):
            self._marka_sekmesi_olustur(marka_adi)

        # 1. Müşteri ve Teklif Bilgileri
        musteri_frame = ttk.LabelFrame(ana_cerceve, text="Müşteri ve Teklif Bilgileri", padding=10)
        musteri_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(musteri_frame, text="Teklif No:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.teklif_no_var = tk.StringVar(value="TKL-2026-001")
        ttk.Entry(musteri_frame, textvariable=self.teklif_no_var, width=18).grid(row=0, column=1, padx=(0, 16))

        ttk.Label(musteri_frame, text="Müşteri / Firma:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.musteri_var = tk.StringVar()
        ttk.Entry(musteri_frame, textvariable=self.musteri_var, width=42).grid(row=0, column=3, sticky="ew")
        musteri_frame.columnconfigure(3, weight=1)

        # 2. Kalem Ekleme Alanı
        kalem_frame = ttk.LabelFrame(ana_cerceve, text="Yeni Kalem Ekle", padding=10)
        kalem_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(kalem_frame, text="Ürün Kodu:").grid(row=0, column=0, sticky="w")
        kod_cerceve = ttk.Frame(kalem_frame)
        kod_cerceve.grid(row=1, column=0, padx=(0, 8), sticky="ew")

        self.kod_var = tk.StringVar()
        self.kod_entry = ttk.Entry(kod_cerceve, textvariable=self.kod_var, width=18)
        self.kod_entry.pack(side="left", fill="x", expand=True)
        self.kod_entry.bind("<Return>", lambda _e: self.urun_kodu_ara())
        ttk.Button(kod_cerceve, text="Bul", width=5, command=self.urun_kodu_ara).pack(side="left", padx=(4, 0))
        ttk.Button(kod_cerceve, text="Ara", width=5, command=self.katalog_arama_penceresi).pack(
            side="left", padx=(4, 0)
        )

        ttk.Label(kalem_frame, text="Ürün / Hizmet Açıklaması:").grid(row=0, column=1, sticky="w")
        self.ad_var = tk.StringVar()
        ttk.Entry(kalem_frame, textvariable=self.ad_var, width=30).grid(row=1, column=1, padx=(0, 8), sticky="ew")

        ttk.Label(kalem_frame, text="Birim:").grid(row=0, column=2, sticky="w")
        self.birim_var = tk.StringVar(value="Adet")
        ttk.Combobox(
            kalem_frame,
            textvariable=self.birim_var,
            values=["Adet", "Saat", "Gün", "Ay", "Proje", "Paket"],
            width=7,
            state="readonly",
        ).grid(row=1, column=2, padx=(0, 8))

        ttk.Label(kalem_frame, text="Miktar:").grid(row=0, column=3, sticky="w")
        self.miktar_var = tk.StringVar(value="1")
        ttk.Entry(kalem_frame, textvariable=self.miktar_var, width=7).grid(row=1, column=3, padx=(0, 8))

        ttk.Label(kalem_frame, text="Liste Fiyatı:").grid(row=0, column=4, sticky="w")
        self.fiyat_var = tk.StringVar()
        ttk.Entry(kalem_frame, textvariable=self.fiyat_var, width=12).grid(row=1, column=4, padx=(0, 8))

        ttk.Label(kalem_frame, text="İskonto (%):").grid(row=0, column=5, sticky="w")
        self.kalem_iskonto_var = tk.StringVar(value="0")
        ttk.Entry(kalem_frame, textvariable=self.kalem_iskonto_var, width=8).grid(row=1, column=5, padx=(0, 8))

        ttk.Button(kalem_frame, text="Kalem Ekle", command=self.kalem_ekle).grid(row=1, column=6, padx=(4, 0))

        kalem_frame.columnconfigure(0, weight=2)
        kalem_frame.columnconfigure(1, weight=3)

        # 3. Kalem Listesi
        liste_frame = ttk.LabelFrame(
            ana_cerceve, text="Teklif Kalemleri (Düzenlemek için satıra çift tıklayın)", padding=10
        )
        liste_frame.pack(fill="both", expand=True, pady=(0, 10))

        kolonlar = ("marka", "kod", "ad", "birim", "miktar", "birim_fiyat", "iskonto", "net_tutar")
        self.tablo = ttk.Treeview(liste_frame, columns=kolonlar, show="headings", height=8)
        self.tablo.heading("marka", text="Marka")
        self.tablo.heading("kod", text="Ürün Kodu")
        self.tablo.heading("ad", text="Ürün / Hizmet")
        self.tablo.heading("birim", text="Birim")
        self.tablo.heading("miktar", text="Miktar")
        self.tablo.heading("birim_fiyat", text="Birim Fiyat")
        self.tablo.heading("iskonto", text="İskonto (%)")
        self.tablo.heading("net_tutar", text="Net Tutar")

        self.tablo.column("marka", width=95, anchor="center")
        self.tablo.column("kod", width=145, anchor="w")
        self.tablo.column("ad", width=280, anchor="w")
        self.tablo.column("birim", width=65, anchor="center")
        self.tablo.column("miktar", width=65, anchor="e")
        self.tablo.column("birim_fiyat", width=110, anchor="e")
        self.tablo.column("iskonto", width=85, anchor="e")
        self.tablo.column("net_tutar", width=125, anchor="e")

        self.tablo.bind("<Double-1>", self.secili_kalemi_duzenle)

        kaydirma = ttk.Scrollbar(liste_frame, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=kaydirma.set)
        self.tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        liste_buton_frame = ttk.Frame(ana_cerceve)
        liste_buton_frame.pack(fill="x", pady=(0, 10))
        ttk.Button(liste_buton_frame, text="Seçili Kalemi Düzenle", command=self.secili_kalemi_duzenle).pack(
            side="left"
        )
        ttk.Button(liste_buton_frame, text="Seçili Kalemi Sil", command=self.secili_kalemi_sil).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(liste_buton_frame, text="Tümünü Temizle", command=self.tumunu_temizle).pack(
            side="left", padx=(8, 0)
        )

        # 4. KDV ve Toplam Özeti
        alt_frame = ttk.Frame(ana_cerceve)
        alt_frame.pack(fill="x")

        vergi_frame = ttk.LabelFrame(alt_frame, text="KDV Oranı", padding=10)
        vergi_frame.pack(side="left", fill="y", padx=(0, 12))

        ttk.Label(vergi_frame, text="KDV (%):").grid(row=0, column=0, sticky="w")
        self.kdv_var = tk.StringVar(value="20")
        self.kdv_var.trace_add("write", lambda *_: self.toplamlari_guncelle())
        ttk.Entry(vergi_frame, textvariable=self.kdv_var, width=10).grid(row=0, column=1, padx=(6, 0))

        ozet_frame = ttk.LabelFrame(alt_frame, text="Tutar Özeti", padding=10)
        ozet_frame.pack(side="right", fill="x", expand=True)

        self.brut_toplam_lbl = ttk.Label(ozet_frame, text="Brüt Toplam: 0,00 TL")
        self.brut_toplam_lbl.pack(anchor="e")

        self.iskonto_tutar_lbl = ttk.Label(ozet_frame, text="Toplam Kalem İskontosu: 0,00 TL")
        self.iskonto_tutar_lbl.pack(anchor="e")

        self.net_ara_toplam_lbl = ttk.Label(ozet_frame, text="Net Ara Toplam: 0,00 TL")
        self.net_ara_toplam_lbl.pack(anchor="e")

        self.kdv_tutar_lbl = ttk.Label(ozet_frame, text="KDV Tutarı: 0,00 TL")
        self.kdv_tutar_lbl.pack(anchor="e")

        self.genel_toplam_lbl = ttk.Label(
            ozet_frame, text="GENEL TOPLAM: 0,00 TL", font=("Segoe UI", 12, "bold")
        )
        self.genel_toplam_lbl.pack(anchor="e", pady=(6, 0))

    @staticmethod
    def _kalem_tutarlarini_hesapla(kalem: dict) -> None:
        brut = kalem["miktar"] * kalem["birim_fiyat"]
        iskonto = brut * (kalem["iskonto_orani"] / 100.0)
        kalem["brut_tutar"] = brut
        kalem["iskonto_tutari"] = iskonto
        kalem["net_tutar"] = brut - iskonto

    def _tablo_satirini_yenile(self, item_id: str, kalem: dict) -> None:
        self.tablo.item(
            item_id,
            values=(
                kalem["marka"],
                kalem["kod"] or "-",
                kalem["ad"],
                kalem["birim"],
                f"{kalem['miktar']:g}",
                _tl_format(kalem["birim_fiyat"]),
                f"%{kalem['iskonto_orani']:g}",
                _tl_format(kalem["net_tutar"]),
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
        if not (0 <= index < len(self.kalemler)):
            return

        kalem = self.kalemler[index]

        pencere = tk.Toplevel(self.root)
        pencere.title(f"Kalem Düzenle — {kalem['kod'] or kalem['ad'][:25]}")
        pencere.geometry("460x260")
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

        ttk.Label(cerceve, text="Miktar (Adet):").grid(row=2, column=0, sticky="w", pady=(0, 8))
        miktar_var = tk.StringVar(value=f"{kalem['miktar']:g}")
        miktar_entry = ttk.Entry(cerceve, textvariable=miktar_var, width=16)
        miktar_entry.grid(row=2, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="Birim Fiyat (TL):").grid(row=3, column=0, sticky="w", pady=(0, 8))
        fiyat_var = tk.StringVar(value=f"{kalem['birim_fiyat']:.2f}".replace(".", ","))
        ttk.Entry(cerceve, textvariable=fiyat_var, width=16).grid(row=3, column=1, sticky="w", pady=(0, 8))

        ttk.Label(cerceve, text="İskonto (%):").grid(row=4, column=0, sticky="w", pady=(0, 12))
        iskonto_var = tk.StringVar(value=f"{kalem['iskonto_orani']:g}")
        ttk.Entry(cerceve, textvariable=iskonto_var, width=16).grid(row=4, column=1, sticky="w", pady=(0, 12))

        cerceve.columnconfigure(1, weight=1)

        def kaydet(_e=None) -> None:
            yeni_ad = ad_var.get().strip()
            if not yeni_ad:
                messagebox.showwarning("Eksik Bilgi", "Açıklama boş bırakılamaz.", parent=pencere)
                return

            try:
                yeni_miktar = _sayi_oku(miktar_var.get())
                yeni_fiyat = _sayi_oku(fiyat_var.get())
                yeni_iskonto = _sayi_oku(iskonto_var.get())
            except ValueError:
                messagebox.showerror(
                    "Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.", parent=pencere
                )
                return

            if yeni_miktar <= 0 or yeni_fiyat < 0:
                messagebox.showwarning(
                    "Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.", parent=pencere
                )
                return

            if yeni_iskonto < 0 or yeni_iskonto > 100:
                messagebox.showwarning(
                    "Geçersiz İskonto", "İskonto oranı %0 ile %100 arasında olmalıdır.", parent=pencere
                )
                return

            kalem["ad"] = yeni_ad
            kalem["birim"] = birim_var.get()
            kalem["miktar"] = yeni_miktar
            kalem["birim_fiyat"] = yeni_fiyat
            kalem["iskonto_orani"] = yeni_iskonto
            self._kalem_tutarlarini_hesapla(kalem)

            self._tablo_satirini_yenile(item_id, kalem)
            self.toplamlari_guncelle()
            pencere.destroy()

        buton_bar = ttk.Frame(cerceve)
        buton_bar.grid(row=5, column=0, columnspan=2, sticky="e")
        ttk.Button(buton_bar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(buton_bar, text="Kaydet", command=kaydet).pack(side="right")

        pencere.bind("<Return>", kaydet)
        miktar_entry.focus_set()
        miktar_entry.select_range(0, tk.END)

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
        secili_tab = self.marka_notebook.select()
        if not secili_tab:
            return "GENEL"
        return self.marka_notebook.tab(secili_tab, "text")

    def _varsayilan_katalog_yukle(self) -> None:
        for aday in (Path("SIEMENS.xlsx"), Path("SIEMENS.csv")):
            if aday.exists():
                sayfa = "₺ & € Fiyatlı Ürünler" if aday.suffix.lower() in {".xlsx", ".xls"} else None
                self._marka_katalogunu_oku("SIEMENS", aday, sayfa_adi=sayfa)
                break

    def _marka_katalogunu_oku(self, marka_adi: str, yol: Path, sayfa_adi: str | None = None) -> None:
        try:
            urunler, kaynak_bilgi = katalog_yukle(yol, marka=marka_adi, sayfa_adi=sayfa_adi)
            self.markalar[marka_adi] = MarkaKatalogu(
                marka=marka_adi,
                dosya_adi=yol.name,
                sayfa_adi=kaynak_bilgi,
                urunler=urunler,
            )
            self.sekme_durum_varlar[marka_adi].set(
                f"{yol.name} [{kaynak_bilgi}] — {len(urunler)} ürün yüklendi"
            )
        except Exception as exc:
            messagebox.showerror("Katalog Hatası", f"{marka_adi} dosyası okunamadı:\n{exc}")

    def marka_dosya_sec_ve_yukle(self, marka_adi: str) -> None:
        secilen_yol = filedialog.askopenfilename(
            title=f"{marka_adi} Fiyat Listesi Dosyası Seç (Excel veya CSV)",
            filetypes=[
                ("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv"),
                ("Excel Dosyaları", "*.xlsx *.xls"),
                ("CSV Dosyaları", "*.csv"),
                ("Tüm Dosyalar", "*.*"),
            ],
        )
        if not secilen_yol:
            return
        self._marka_katalogunu_oku(marka_adi, Path(secilen_yol))

    def _urun_bilgisini_doldur(self, urun: KatalogUrunu) -> None:
        self.kod_var.set(urun.urun_kodu)
        self.ad_var.set(urun.aciklama)
        self.fiyat_var.set(f"{urun.fiyat:.2f}".replace(".", ","))

    def urun_kodu_ara(self) -> None:
        aranan = self.kod_var.get().strip().upper()
        if not aranan:
            messagebox.showinfo("Kod Girin", "Lütfen aranacak bir ürün kodu girin.")
            return

        marka_adi = self.aktif_marka_adi()
        katalog_obj = self.markalar.get(marka_adi)
        if not katalog_obj or not katalog_obj.urunler:
            messagebox.showwarning("Katalog Yok", f"Önce '{marka_adi}' sekmesi için Excel veya CSV kataloğu yükleyin.")
            return

        urunler = katalog_obj.urunler
        if aranan in urunler:
            self._urun_bilgisini_doldur(urunler[aranan])
            return

        eslesenler = [
            u for k, u in urunler.items() if aranan in k or aranan in u.aciklama.upper()
        ]
        if len(eslesenler) == 1:
            self._urun_bilgisini_doldur(eslesenler[0])
        elif len(eslesenler) > 1:
            self.katalog_arama_penceresi(baslangic_arama=self.kod_var.get().strip())
        else:
            messagebox.showinfo("Bulunamadı", f"[{marka_adi}] '{aranan}' ile eşleşen ürün bulunamadı.")

    def katalog_arama_penceresi(self, baslangic_arama: str = "") -> None:
        marka_adi = self.aktif_marka_adi()
        katalog_obj = self.markalar.get(marka_adi)
        if not katalog_obj or not katalog_obj.urunler:
            messagebox.showwarning("Katalog Yok", f"Önce '{marka_adi}' sekmesi için Excel veya CSV kataloğu yükleyin.")
            return

        urunler = katalog_obj.urunler
        pencere = tk.Toplevel(self.root)
        pencere.title(f"{marka_adi} Katalogda Ürün Ara")
        pencere.geometry("840x430")
        pencere.transient(self.root)
        pencere.grab_set()

        ust = ttk.Frame(pencere, padding=10)
        ust.pack(fill="x")

        ttk.Label(ust, text=f"{marka_adi} Kod / Açıklama:").pack(side="left", padx=(0, 6))
        arama_var = tk.StringVar(value=baslangic_arama)
        arama_entry = ttk.Entry(ust, textvariable=arama_var)
        arama_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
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

        eslesme_haritasi: dict[str, KatalogUrunu] = {}

        def listeyi_guncelle(*_args) -> None:
            for item in tablo.get_children():
                tablo.delete(item)
            eslesme_haritasi.clear()

            filtre = arama_var.get().strip().upper()
            sayac = 0
            for kod_key, urun in urunler.items():
                if not filtre or filtre in kod_key or filtre in urun.aciklama.upper():
                    iid = tablo.insert(
                        "",
                        "end",
                        values=(urun.urun_kodu, urun.aciklama, _tl_format(urun.fiyat)),
                    )
                    eslesme_haritasi[iid] = urun
                    sayac += 1
                    if sayac >= 250:
                        break

        def secili_urunu_aktar(_event=None) -> None:
            secili = tablo.selection()
            if not secili:
                return
            urun = eslesme_haritasi.get(secili[0])
            if urun:
                self._urun_bilgisini_doldur(urun)
                pencere.destroy()

        arama_var.trace_add("write", listeyi_guncelle)
        tablo.bind("<Double-1>", secili_urunu_aktar)
        listeyi_guncelle()

    def kalem_ekle(self) -> None:
        marka = self.aktif_marka_adi()
        kod = self.kod_var.get().strip()
        ad = self.ad_var.get().strip()
        if not ad:
            messagebox.showwarning("Eksik Bilgi", "Lütfen bir ürün veya hizmet açıklaması girin.")
            return

        try:
            miktar = _sayi_oku(self.miktar_var.get())
            birim_fiyat = _sayi_oku(self.fiyat_var.get())
            iskonto_orani = _sayi_oku(self.kalem_iskonto_var.get())
        except ValueError:
            messagebox.showerror("Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.")
            return

        if miktar <= 0 or birim_fiyat < 0:
            messagebox.showwarning("Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.")
            return

        if iskonto_orani < 0 or iskonto_orani > 100:
            messagebox.showwarning("Geçersiz İskonto", "Kalem iskontosu %0 ile %100 arasında olmalıdır.")
            return

        kalem = {
            "marka": marka,
            "kod": kod,
            "ad": ad,
            "birim": self.birim_var.get(),
            "miktar": miktar,
            "birim_fiyat": birim_fiyat,
            "iskonto_orani": iskonto_orani,
            "brut_tutar": 0.0,
            "iskonto_tutari": 0.0,
            "net_tutar": 0.0,
        }
        self._kalem_tutarlarini_hesapla(kalem)
        self.kalemler.append(kalem)

        item_id = self.tablo.insert("", "end", values=("",) * 8)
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

        for item_id in secilenler:
            index = self.tablo.index(item_id)
            self.tablo.delete(item_id)
            if 0 <= index < len(self.kalemler):
                self.kalemler.pop(index)

        self.toplamlari_guncelle()

    def tumunu_temizle(self) -> None:
        self.kalemler.clear()
        for item_id in self.tablo.get_children():
            self.tablo.delete(item_id)
        self.toplamlari_guncelle()

    def toplamlari_guncelle(self) -> None:
        try:
            kdv_orani = max(0.0, _sayi_oku(self.kdv_var.get()))
        except ValueError:
            kdv_orani = 0.0

        brut_toplam = sum(k["brut_tutar"] for k in self.kalemler)
        toplam_iskonto = sum(k["iskonto_tutari"] for k in self.kalemler)
        net_ara_toplam = sum(k["net_tutar"] for k in self.kalemler)
        kdv_tutari = net_ara_toplam * (kdv_orani / 100.0)
        genel_toplam = net_ara_toplam + kdv_tutari

        self.brut_toplam_lbl.config(text=f"Brüt Toplam: {_tl_format(brut_toplam)}")
        self.iskonto_tutar_lbl.config(text=f"Toplam Kalem İskontosu: -{_tl_format(toplam_iskonto)}")
        self.net_ara_toplam_lbl.config(text=f"Net Ara Toplam: {_tl_format(net_ara_toplam)}")
        self.kdv_tutar_lbl.config(text=f"KDV Tutarı (%{kdv_orani:g}): +{_tl_format(kdv_tutari)}")
        self.genel_toplam_lbl.config(text=f"GENEL TOPLAM: {_tl_format(genel_toplam)}")


if __name__ == "__main__":
    pencere = tk.Tk()
    app = TeklifUygulamasi(pencere)
    pencere.mainloop()
