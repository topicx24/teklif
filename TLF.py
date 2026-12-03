from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import pandas as pd


PARA_KURU = Decimal("0.01")


@dataclass
class KatalogUrunu:
    marka: str
    urun_kodu: str
    aciklama: str
    fiyat: Decimal


@dataclass
class MarkaKatalogu:
    marka: str
    dosya_adi: str = ""
    sayfa_adi: str = ""
    urunler: dict[str, KatalogUrunu] | None = None

    def __post_init__(self) -> None:
        if self.urunler is None:
            self.urunler = {}


def _sayi_oku(deger) -> Decimal:
    if isinstance(deger, Decimal):
        return deger

    if deger is None:
        raise ValueError("Boş değer")

    temiz = str(deger).strip().replace("\u00a0", " ").replace(" ", "")
    temiz = temiz.replace("₺", "").replace("TL", "").replace("tl", "").strip()
    if temiz == "":
        raise ValueError("Boş değer")

    if "," in temiz and "." in temiz:
        # Son görünen ayraç ondalık ayraçtır: 1.234,56 veya 1,234.56
        if temiz.rfind(",") > temiz.rfind("."):
            temiz = temiz.replace(".", "").replace(" ", "").replace("_", "").replace(",", ".")
        else:
            temiz = temiz.replace(",", "")
    elif "," in temiz:
        temiz = temiz.replace(".", "").replace("_", "").replace(",", ".")
    elif "." in temiz:
        parcalar = temiz.split(".")
        # Türkçe biçimde tek nokta ve üç haneli son parça binlik ayracı olabilir.
        if len(parcalar) == 2 and len(parcalar[1]) == 3:
            temiz = "".join(parcalar)
        else:
            temiz = temiz.replace("_", "")

    try:
        return Decimal(temiz)
    except InvalidOperation as hata:
        raise ValueError("Geçerli bir sayı değil") from hata


def _ondalik_goster(deger: Decimal | float | int) -> str:
    if not isinstance(deger, Decimal):
        deger = Decimal(str(deger))
    deger = deger.quantize(PARA_KURU, rounding=ROUND_HALF_UP)
    return f"{deger:.2f}".replace(".", ",")


def _tl_format(tutar: Decimal | float | int) -> str:
    if not isinstance(tutar, Decimal):
        tutar = Decimal(str(tutar))
    tutar = tutar.quantize(PARA_KURU, rounding=ROUND_HALF_UP)
    metin = f"{tutar:,.2f}"
    return metin.replace(",", "X").replace(".", ",").replace("X", ".") + " TL"


def _kod_metni(deger) -> str:
    if pd.isna(deger):
        return ""
    if isinstance(deger, float) and deger.is_integer():
        return str(int(deger))
    metin = str(deger).strip()
    if metin.endswith(".0"):
        metin = metin[:-2]
    return metin


def _df_katalog_ayristir(df: pd.DataFrame, marka: str) -> dict[str, KatalogUrunu]:
    df = df.dropna(how="all")
    df.columns = [str(c).strip() for c in df.columns]
    if df.empty or len(df.columns) == 0:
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
        kod = _kod_metni(satir.get(kod_col))
        if not kod:
            continue

        aciklama_deger = satir.get(acik_col)
        aciklama = "" if pd.isna(aciklama_deger) else str(aciklama_deger).strip()
        try:
            fiyat = max(Decimal("0"), _sayi_oku(satir.get(fiyat_col, 0)))
        except (ValueError, TypeError):
            fiyat = Decimal("0")

        urunler[kod.upper()] = KatalogUrunu(
            marka=marka,
            urun_kodu=kod,
            aciklama=aciklama,
            fiyat=fiyat,
        )

    return urunler


def excel_katalog_yukle(
    dosya_yolu: str | Path, marka: str, sayfa_adi: str | None = None
) -> tuple[dict[str, KatalogUrunu], str]:
    xls = pd.ExcelFile(dosya_yolu)

    hedef_sayfa = sayfa_adi if sayfa_adi in xls.sheet_names else None
    if hedef_sayfa is None:
        puanli = sorted(
            (
                (sum(
                    1 for ad in [str(c).lower() for c in pd.read_excel(dosya_yolu, sheet_name=s, nrows=2, dtype=object).columns]
                    if "kod" in ad or "açıkl" in ad or "acik" in ad or "fiyat" in ad
                ), s)
                for s in xls.sheet_names
            ),
            key=lambda oge: (oge[0], oge[1]),
            reverse=True,
        )
        hedef_sayfa = puanli[0][1] if puanli else xls.sheet_names[0]

    df = pd.read_excel(dosya_yolu, sheet_name=hedef_sayfa, dtype=object)
    return _df_katalog_ayristir(df, marka), hedef_sayfa


def csv_katalog_yukle(dosya_yolu: str | Path, marka: str) -> tuple[dict[str, KatalogUrunu], str]:
    son_hata: Exception | None = None
    for enc in ("utf-8-sig", "cp1254", "latin1"):
        try:
            df = pd.read_csv(dosya_yolu, encoding=enc, sep=None, engine="python", dtype=object)
            return _df_katalog_ayristir(df, marka), "CSV"
        except Exception as exc:
            son_hata = exc
    raise ValueError(f"CSV dosyası okunamadı: {son_hata}")


def katalog_yukle(
    dosya_yolu: str | Path, marka: str, sayfa_adi: str | None = None
) -> tuple[dict[str, KatalogUrunu], str]:
    yol = Path(dosya_yolu)
    uzanti = yol.suffix.lower()
    if uzanti == ".csv":
        return csv_katalog_yukle(yol, marka)
    if uzanti in {".xlsx", ".xls"}:
        return excel_katalog_yukle(yol, marka, sayfa_adi)
    raise ValueError(f"Desteklenmeyen dosya formatı: '{uzanti}'")


class TeklifUygulamasi:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Fiyat Teklifi Hesaplayıcı")
        self.root.geometry("1040x680")
        self.root.minsize(880, 580)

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
        ana = ttk.Frame(self.root, padding=14)
        ana.pack(fill="both", expand=True)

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
        self.kod_entry = ttk.Entry(kod_cerceve, textvariable=self.kod_var, width=18)
        self.kod_entry.pack(side="left", fill="x", expand=True)
        self.kod_entry.bind("<Return>", lambda _e: self.urun_kodu_ara())
        ttk.Button(kod_cerceve, text="Bul", width=5, command=self.urun_kodu_ara).pack(side="left", padx=(4, 0))
        ttk.Button(kod_cerceve, text="Ara", width=5, command=self.katalog_arama_penceresi).pack(side="left", padx=(4, 0))

        ttk.Label(kalem, text="Ürün / Hizmet Açıklaması:").grid(row=0, column=1, sticky="w")
        self.ad_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.ad_var, width=30).grid(row=1, column=1, padx=(0, 8), sticky="ew")

        ttk.Label(kalem, text="Birim:").grid(row=0, column=2, sticky="w")
        self.birim_var = tk.StringVar(value="Adet")
        ttk.Combobox(kalem, textvariable=self.birim_var, values=["Adet", "Saat", "Gün", "Ay", "Proje", "Paket"], width=7, state="readonly").grid(row=1, column=2, padx=(0, 8))

        ttk.Label(kalem, text="Miktar:").grid(row=0, column=3, sticky="w")
        self.miktar_var = tk.StringVar(value="1")
        ttk.Entry(kalem, textvariable=self.miktar_var, width=7).grid(row=1, column=3, padx=(0, 8))

        ttk.Label(kalem, text="Liste Fiyatı:").grid(row=0, column=4, sticky="w")
        self.fiyat_var = tk.StringVar()
        ttk.Entry(kalem, textvariable=self.fiyat_var, width=12).grid(row=1, column=4, padx=(0, 8))

        ttk.Label(kalem, text="İskonto (%):").grid(row=0, column=5, sticky="w")
        self.kalem_iskonto_var = tk.StringVar(value="0")
        ttk.Entry(kalem, textvariable=self.kalem_iskonto_var, width=8).grid(row=1, column=5, padx=(0, 8))

        ttk.Button(kalem, text="Kalem Ekle", command=self.kalem_ekle).grid(row=1, column=6, padx=(4, 0))
        kalem.columnconfigure(0, weight=2)
        kalem.columnconfigure(1, weight=3)

        liste = ttk.LabelFrame(ana, text="Teklif Kalemleri (Düzenlemek için satıra çift tıklayın)", padding=10)
        liste.pack(fill="both", expand=True, pady=(0, 10))
        kolonlar = ("marka", "kod", "ad", "birim", "miktar", "birim_fiyat", "iskonto", "net_tutar")
        self.tablo = ttk.Treeview(liste, columns=kolonlar, show="headings", height=8)
        basliklar = {"marka": "Marka", "kod": "Ürün Kodu", "ad": "Ürün / Hizmet", "birim": "Birim", "miktar": "Miktar", "birim_fiyat": "Birim Fiyat", "iskonto": "İskonto (%)", "net_tutar": "Net Tutar"}
        genislikler = {"marka": 95, "kod": 145, "ad": 280, "birim": 65, "miktar": 65, "birim_fiyat": 110, "iskonto": 85, "net_tutar": 125}
        for kolon in kolonlar:
            self.tablo.heading(kolon, text=basliklar[kolon])
            self.tablo.column(kolon, width=genislikler[kolon], anchor="e" if kolon in {"miktar", "birim_fiyat", "iskonto", "net_tutar"} else "w")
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
        self.brut_toplam_lbl = ttk.Label(ozet, text="Brüt Toplam: 0,00 TL")
        self.brut_toplam_lbl.pack(anchor="e")
        self.iskonto_tutar_lbl = ttk.Label(ozet, text="Toplam Kalem İskontosu: 0,00 TL")
        self.iskonto_tutar_lbl.pack(anchor="e")
        self.net_ara_toplam_lbl = ttk.Label(ozet, text="Net Ara Toplam: 0,00 TL")
        self.net_ara_toplam_lbl.pack(anchor="e")
        self.kdv_tutar_lbl = ttk.Label(ozet, text="KDV Tutarı: 0,00 TL")
        self.kdv_tutar_lbl.pack(anchor="e")
        self.genel_toplam_lbl = ttk.Label(ozet, text="GENEL TOPLAM: 0,00 TL", font=("Segoe UI", 12, "bold"))
        self.genel_toplam_lbl.pack(anchor="e", pady=(6, 0))

    @staticmethod
    def _kalem_tutarlarini_hesapla(kalem: dict) -> None:
        brut = kalem["miktar"] * kalem["birim_fiyat"]
        iskonto = brut * kalem["iskonto_orani"] / Decimal("100")
        kalem["brut_tutar"] = brut
        kalem["iskonto_tutari"] = iskonto
        kalem["net_tutar"] = brut - iskonto

    def _tablo_satirini_yenile(self, item_id: str, kalem: dict) -> None:
        miktar = kalem["miktar"]
        miktar_metin = _ondalik_goster(miktar).replace(",00", "")
        iskonto_metin = _ondalik_goster(kalem["iskonto_orani"]).replace(",00", "")
        self.tablo.item(item_id, values=(kalem["marka"], kalem["kod"] or "-", kalem["ad"], kalem["birim"], miktar_metin, _tl_format(kalem["birim_fiyat"]), f"%{iskonto_metin}", _tl_format(kalem["net_tutar"])))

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
        pencere.geometry("460x260")
        pencere.resizable(False, False)
        pencere.transient(self.root)
        pencere.grab_set()
        cerceve = ttk.Frame(pencere, padding=14)
        cerceve.pack(fill="both", expand=True)

        ttk.Label(cerceve, text="Açıklama:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        ad_var = tk.StringVar(value=kalem["ad"])
        ttk.Entry(cerceve, textvariable=ad_var, width=38).grid(row=0, column=1, pady=(0, 8))
        ttk.Label(cerceve, text="Birim:").grid(row=1, column=0, sticky="w", pady=(0, 8))
        birim_var = tk.StringVar(value=kalem["birim"])
        ttk.Combobox(cerceve, textvariable=birim_var, values=["Adet", "Saat", "Gün", "Ay", "Proje", "Paket"], width=14, state="readonly").grid(row=1, column=1, sticky="w", pady=(0, 8))
        ttk.Label(cerceve, text="Miktar:").grid(row=2, column=0, sticky="w", pady=(0, 8))
        miktar_var = tk.StringVar(value=_ondalik_goster(kalem["miktar"]).replace(",00", ""))
        ttk.Entry(cerceve, textvariable=miktar_var, width=16).grid(row=2, column=1, sticky="w", pady=(0, 8))
        ttk.Label(cerceve, text="Birim Fiyat (TL):").grid(row=3, column=0, sticky="w", pady=(0, 8))
        fiyat_var = tk.StringVar(value=_ondalik_goster(kalem["birim_fiyat"]))
        ttk.Entry(cerceve, textvariable=fiyat_var, width=16).grid(row=3, column=1, sticky="w", pady=(0, 8))
        ttk.Label(cerceve, text="İskonto (%):").grid(row=4, column=0, sticky="w", pady=(0, 12))
        iskonto_var = tk.StringVar(value=_ondalik_goster(kalem["iskonto_orani"]).replace(",00", ""))
        ttk.Entry(cerceve, textvariable=iskonto_var, width=16).grid(row=4, column=1, sticky="w", pady=(0, 12))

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
                messagebox.showerror("Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.", parent=pencere)
                return
            if yeni_miktar <= 0 or yeni_fiyat < 0:
                messagebox.showwarning("Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.", parent=pencere)
                return
            if not Decimal("0") <= yeni_iskonto <= Decimal("100"):
                messagebox.showwarning("Geçersiz İskonto", "İskonto oranı %0 ile %100 arasında olmalıdır.", parent=pencere)
                return
            kalem.update(ad=yeni_ad, birim=birim_var.get(), miktar=yeni_miktar, birim_fiyat=yeni_fiyat, iskonto_orani=yeni_iskonto)
            self._kalem_tutarlarini_hesapla(kalem)
            self._tablo_satirini_yenile(item_id, kalem)
            self.toplamlari_guncelle()
            pencere.destroy()

        butonlar = ttk.Frame(cerceve)
        butonlar.grid(row=5, column=0, columnspan=2, sticky="e")
        ttk.Button(butonlar, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(butonlar, text="Kaydet", command=kaydet).pack(side="right")
        pencere.bind("<Return>", kaydet)

    def _marka_sekmesi_olustur(self, marka_adi: str) -> None:
        sekme = ttk.Frame(self.marka_notebook, padding=8)
        self.marka_notebook.add(sekme, text=marka_adi)
        durum_var = tk.StringVar(value="Excel veya CSV listesi yüklenmedi.")
        self.sekme_durum_varlar[marka_adi] = durum_var
        ttk.Label(sekme, textvariable=durum_var).pack(side="left", fill="x", expand=True)
        ttk.Button(sekme, text=f"{marka_adi} Dosya Seç (Excel/CSV)", command=lambda m=marka_adi: self.marka_dosya_sec_ve_yukle(m)).pack(side="right")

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
                self._marka_katalogunu_oku("SIEMENS", aday)
                break

    def _marka_katalogunu_oku(self, marka_adi: str, yol: Path, sayfa_adi: str | None = None) -> None:
        try:
            urunler, kaynak_bilgi = katalog_yukle(yol, marka=marka_adi, sayfa_adi=sayfa_adi)
            self.markalar[marka_adi] = MarkaKatalogu(marka=marka_adi, dosya_adi=yol.name, sayfa_adi=kaynak_bilgi, urunler=urunler)
            self.sekme_durum_varlar[marka_adi].set(f"{yol.name} [{kaynak_bilgi}] — {len(urunler)} ürün yüklendi")
        except Exception as exc:
            messagebox.showerror("Katalog Hatası", f"{marka_adi} dosyası okunamadı:\n{exc}")

    def marka_dosya_sec_ve_yukle(self, marka_adi: str) -> None:
        yol = filedialog.askopenfilename(title=f"{marka_adi} Fiyat Listesi Dosyası Seç", filetypes=[("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv"), ("Excel Dosyaları", "*.xlsx *.xls"), ("CSV Dosyaları", "*.csv")])
        if yol:
            self._marka_katalogunu_oku(marka_adi, Path(yol))

    def _urun_bilgisini_doldur(self, urun: KatalogUrunu) -> None:
        self.kod_var.set(urun.urun_kodu)
        self.ad_var.set(urun.aciklama)
        self.fiyat_var.set(_ondalik_goster(urun.fiyat))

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
        urunler = katalog.urunler
        if aranan in urunler:
            self._urun_bilgisini_doldur(urunler[aranan])
            return
        eslesenler = [u for k, u in urunler.items() if aranan in k or aranan in u.aciklama.upper()]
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
        urunler = katalog.urunler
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
        tablo.column("kod", width=180)
        tablo.column("aciklama", width=500)
        tablo.column("fiyat", width=130, anchor="e")
        kaydirma = ttk.Scrollbar(pencere, orient="vertical", command=tablo.yview)
        tablo.configure(yscrollcommand=kaydirma.set)
        tablo.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=(0, 10))
        kaydirma.pack(side="right", fill="y", padx=(0, 10), pady=(0, 10))
        eslesme_haritasi: dict[str, KatalogUrunu] = {}

        def listeyi_guncelle(*_args) -> None:
            for oge in tablo.get_children():
                tablo.delete(oge)
            eslesme_haritasi.clear()
            filtre = arama_var.get().strip().upper()
            sayac = 0
            for kod, urun in urunler.items():
                if not filtre or filtre in kod or filtre in urun.aciklama.upper():
                    iid = tablo.insert("", "end", values=(urun.urun_kodu, urun.aciklama, _tl_format(urun.fiyat)))
                    eslesme_haritasi[iid] = urun
                    sayac += 1
                    if sayac >= 250:
                        break

        def gecikmeli_guncelle(*_args) -> None:
            if self._arama_zamanlayici is not None:
                pencere.after_cancel(self._arama_zamanlayici)
            self._arama_zamanlayici = pencere.after(180, listeyi_guncelle)

        def secili_aktar(_event=None) -> None:
            secilen = tablo.selection()
            if secilen:
                urun = eslesme_haritasi.get(secilen[0])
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
        if not ad:
            messagebox.showwarning("Eksik Bilgi", "Lütfen bir ürün veya hizmet açıklaması girin.")
            return
        try:
            miktar = _sayi_oku(self.miktar_var.get())
            birim_fiyat = _sayi_oku(self.fiyat_var.get())
            iskonto = _sayi_oku(self.kalem_iskonto_var.get())
        except ValueError:
            messagebox.showerror("Hatalı Değer", "Miktar, birim fiyat ve iskonto alanlarına geçerli sayı girin.")
            return
        if miktar <= 0 or birim_fiyat < 0:
            messagebox.showwarning("Geçersiz Değer", "Miktar sıfırdan büyük, birim fiyat negatif olmamalıdır.")
            return
        if not Decimal("0") <= iskonto <= Decimal("100"):
            messagebox.showwarning("Geçersiz İskonto", "Kalem iskontosu %0 ile %100 arasında olmalıdır.")
            return

        kalem = {"marka": marka, "kod": kod, "ad": ad, "birim": self.birim_var.get(), "miktar": miktar, "birim_fiyat": birim_fiyat, "iskonto_orani": iskonto, "brut_tutar": Decimal("0"), "iskonto_tutari": Decimal("0"), "net_tutar": Decimal("0")}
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

        indeksler = sorted((self.tablo.index(item_id) for item_id in secilenler), reverse=True)
        for item_id in secilenler:
            self.tablo.delete(item_id)
        for index in indeksler:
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
            kdv = max(Decimal("0"), min(Decimal("100"), _sayi_oku(self.kdv_var.get())))
        except ValueError:
            kdv = Decimal("0")

        brut = sum((k["brut_tutar"] for k in self.kalemler), Decimal("0"))
        iskonto = sum((k["iskonto_tutari"] for k in self.kalemler), Decimal("0"))
        ara = sum((k["net_tutar"] for k in self.kalemler), Decimal("0"))
        kdv_tutari = ara * kdv / Decimal("100")
        genel = ara + kdv_tutari

        self.brut_toplam_lbl.config(text=f"Brüt Toplam: {_tl_format(brut)}")
        self.iskonto_tutar_lbl.config(text=f"Toplam Kalem İskontosu: -{_tl_format(iskonto)}")
        self.net_ara_toplam_lbl.config(text=f"Net Ara Toplam: {_tl_format(ara)}")
        self.kdv_tutar_lbl.config(text=f"KDV Tutarı (%{_ondalik_goster(kdv).replace(',00', '')}): +{_tl_format(kdv_tutari)}")
        self.genel_toplam_lbl.config(text=f"GENEL TOPLAM: {_tl_format(genel)}")


if __name__ == "__main__":
    pencere = tk.Tk()
    app = TeklifUygulamasi(pencere)
    pencere.mainloop()
