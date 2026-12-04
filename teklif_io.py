from __future__ import annotations

from decimal import Decimal
import html
import json
import tempfile
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from formatters import PARA_BIRIMI, ondalik_goster, sayi_oku, tl_format


def ekle_teklif_araclari(app) -> None:
    """Ana pencerenin altına kayıt, açma ve yazdırma butonlarını ekler."""
    if hasattr(app, "teklif_islem_cercevesi"):
        app.teklif_islem_cercevesi.destroy()

    sahip = getattr(app, "ana_cerceve", app.root)

    app.teklif_islem_cercevesi = ttk.Frame(sahip, padding=(0, 8, 0, 0))
    app.teklif_islem_cercevesi.pack(fill="x", side="bottom")

    ttk.Separator(sahip, orient="horizontal").pack(fill="x", side="bottom", pady=(4, 0))

    ttk.Button(app.teklif_islem_cercevesi, text="Teklif Kaydet", command=lambda: teklif_kaydet(app)).pack(side="left")
    ttk.Button(app.teklif_islem_cercevesi, text="Teklif Aç", command=lambda: teklif_ac(app)).pack(side="left", padx=(8, 0))
    ttk.Button(app.teklif_islem_cercevesi, text="Yazdır / Önizle", command=lambda: teklif_yazdir(app)).pack(side="right")


def _teklif_verisi(app) -> dict:
    return {
        "teklif_no": app.teklif_no_var.get().strip(),
        "musteri": app.musteri_var.get().strip(),
        "kdv_orani": app.kdv_var.get().strip(),
        "kalemler": [
            {
                "marka": kalem["marka"],
                "kod": kalem["kod"],
                "ad": kalem["ad"],
                "birim": kalem["birim"],
                "miktar": str(kalem["miktar"]),
                "birim_fiyat": str(kalem["birim_fiyat"]),
                "iskonto_orani": str(kalem["iskonto_orani"]),
            }
            for kalem in app.kalemler
        ],
    }


def teklif_kaydet(app) -> None:
    if not app.kalemler:
        messagebox.showwarning("Boş Teklif", "Kaydetmeden önce en az bir kalem ekleyin.", parent=app.root)
        return

    varsayilan_ad = (app.teklif_no_var.get().strip() or "teklif") + ".json"
    yol = filedialog.asksaveasfilename(
        parent=app.root,
        title="Teklif Kaydet",
        initialfile=varsayilan_ad,
        defaultextension=".json",
        filetypes=[("Teklif Dosyası", "*.json"), ("Tüm Dosyalar", "*.*")],
    )
    if not yol:
        return

    try:
        with open(yol, "w", encoding="utf-8") as dosya:
            json.dump(_teklif_verisi(app), dosya, ensure_ascii=False, indent=2)
        messagebox.showinfo("Kayıt Tamam", f"Teklif kaydedildi:\n{yol}", parent=app.root)
    except Exception as hata:
        messagebox.showerror("Kayıt Hatası", f"Teklif kaydedilemedi:\n{hata}", parent=app.root)


def teklif_ac(app) -> None:
    yol = filedialog.askopenfilename(
        parent=app.root,
        title="Teklif Aç",
        filetypes=[("Teklif Dosyası", "*.json"), ("Tüm Dosyalar", "*.*")],
    )
    if not yol:
        return

    try:
        with open(yol, "r", encoding="utf-8") as dosya:
            veri = json.load(dosya)

        app.kalemler.clear()
        for item in app.tablo.get_children():
            app.tablo.delete(item)

        app.teklif_no_var.set(str(veri.get("teklif_no", "")))
        app.musteri_var.set(str(veri.get("musteri", "")))
        app.kdv_var.set(str(veri.get("kdv_orani", "20")))

        for satir in veri.get("kalemler", []):
            kalem = {
                "marka": str(satir.get("marka", "GENEL")),
                "kod": str(satir.get("kod", "")),
                "ad": str(satir.get("ad", "")),
                "birim": str(satir.get("birim", "Adet")),
                "miktar": sayi_oku(satir["miktar"]),
                "birim_fiyat": sayi_oku(satir["birim_fiyat"]),
                "iskonto_orani": sayi_oku(satir.get("iskonto_orani", 0)),
                "brut_tutar": Decimal("0.00"),
                "iskonto_tutari": Decimal("0.00"),
                "net_tutar": Decimal("0.00"),
            }
            app._kalem_tutarlarini_hesapla(kalem)
            app.kalemler.append(kalem)
            item_id = app.tablo.insert("", "end", values=("",) * 8)
            app._tablo_satirini_yenile(item_id, kalem)

        app.toplamlari_guncelle()
        messagebox.showinfo("Teklif Açıldı", f"Teklif yüklendi:\n{yol}", parent=app.root)
    except Exception as hata:
        messagebox.showerror("Dosya Hatası", f"Teklif açılamadı:\n{hata}", parent=app.root)


def teklif_yazdir(app) -> None:
    if not app.kalemler:
        messagebox.showwarning("Boş Teklif", "Yazdırmadan önce en az bir kalem ekleyin.", parent=app.root)
        return

    brut = sum((k["brut_tutar"] for k in app.kalemler), Decimal("0.00"))
    iskonto = sum((k["iskonto_tutari"] for k in app.kalemler), Decimal("0.00"))
    ara = sum((k["net_tutar"] for k in app.kalemler), Decimal("0.00"))

    try:
        kdv = max(Decimal("0"), min(Decimal("100"), sayi_oku(app.kdv_var.get())))
    except ValueError:
        kdv = Decimal("0")

    kdv_tutari = (ara * kdv / Decimal("100")).quantize(PARA_BIRIMI)
    genel = ara + kdv_tutari

    satirlar = []
    for kalem in app.kalemler:
        satirlar.append("""
        <tr>
            <td>{marka}</td>
            <td>{kod}</td>
            <td>{ad}</td>
            <td>{birim}</td>
            <td class="sag">{miktar}</td>
            <td class="sag">{birim_fiyat}</td>
            <td class="sag">%{iskonto}</td>
            <td class="sag">{net_tutar}</td>
        </tr>
        """.format(
            marka=html.escape(str(kalem["marka"])),
            kod=html.escape(str(kalem["kod"] or "-")),
            ad=html.escape(str(kalem["ad"])),
            birim=html.escape(str(kalem["birim"])),
            miktar=ondalik_goster(kalem["miktar"], sifirlari_gizle=True),
            birim_fiyat=html.escape(tl_format(kalem["birim_fiyat"])),
            iskonto=ondalik_goster(kalem["iskonto_orani"], sifirlari_gizle=True),
            net_tutar=html.escape(tl_format(kalem["net_tutar"])),
        ))

    belge = """<!doctype html>
<html lang="tr">
<head>
<meta charset="utf-8">
<title>Fiyat Teklifi</title>
<style>
@page {{ size: A4 portrait; margin: 12mm; }}
body {{ font-family: Arial, sans-serif; color: #222; font-size: 11pt; }}
h1 {{ margin: 0 0 8mm 0; font-size: 20pt; }}
.bilgi {{ margin-bottom: 6mm; }}
table {{ width: 100%; border-collapse: collapse; }}
th, td {{ border: 1px solid #777; padding: 5px; }}
th {{ background: #eee; }}
.sag {{ text-align: right; white-space: nowrap; }}
.ozet {{ width: 65mm; margin-left: auto; margin-top: 7mm; }}
.ozet td {{ border: 0; padding: 3px; }}
.genel {{ font-size: 13pt; font-weight: bold; }}
.btn-yazdir {{ margin-top: 10mm; padding: 8px 16px; font-size: 11pt; cursor: pointer; }}
@media print {{ .btn-yazdir {{ display: none; }} }}
</style>
</head>
<body>
<h1>FİYAT TEKLİFİ</h1>
<div class="bilgi">
<strong>Teklif No:</strong> {teklif_no}<br>
<strong>Müşteri:</strong> {musteri}
</div>
<table>
<thead><tr><th>Marka</th><th>Ürün Kodu</th><th>Açıklama</th><th>Birim</th><th>Miktar</th><th>Birim Fiyat</th><th>İskonto</th><th>Net Tutar</th></tr></thead>
<tbody>{satirlar}</tbody>
</table>
<table class="ozet">
<tr><td>Brüt Toplam</td><td class="sag">{brut}</td></tr>
<tr><td>Toplam İskonto</td><td class="sag">-{iskonto}</td></tr>
<tr><td>Net Ara Toplam</td><td class="sag">{ara}</td></tr>
<tr><td>KDV (%{kdv})</td><td class="sag">+{kdv_tutar}</td></tr>
<tr class="genel"><td>GENEL TOPLAM</td><td class="sag">{genel}</td></tr>
</table>
<button class="btn-yazdir" onclick="window.print()">Yazdır / PDF Kaydet</button>
</body>
</html>""".format(
        teklif_no=html.escape(app.teklif_no_var.get().strip()),
        musteri=html.escape(app.musteri_var.get().strip()),
        satirlar="".join(satirlar),
        brut=html.escape(tl_format(brut)),
        iskonto=html.escape(tl_format(iskonto)),
        ara=html.escape(tl_format(ara)),
        kdv=ondalik_goster(kdv, sifirlari_gizle=True),
        kdv_tutar=html.escape(tl_format(kdv_tutari)),
        genel=html.escape(tl_format(genel)),
    )

    yol = Path(tempfile.gettempdir()) / f"teklif_{app.teklif_no_var.get().strip() or 'teklif'}_.html"
    try:
        yol.write_text(belge, encoding="utf-8")
        webbrowser.open(yol.as_uri())
    except Exception as hata:
        messagebox.showerror("Yazdırma Hatası", f"Yazdırma önizlemesi açılamadı:\n{hata}", parent=app.root)
