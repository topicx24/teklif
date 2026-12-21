from __future__ import annotations

from datetime import date
from decimal import Decimal, ROUND_HALF_UP
import html
import json
import os
from pathlib import Path
import tempfile
from tkinter import filedialog, messagebox, ttk
import webbrowser

import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as PdfImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from formatters import ondalik_goster, para_format, sayi_oku


def _teklif_tarihi_al(app) -> str:
    var = getattr(app, "teklif_tarihi_var", None)
    if var is not None:
        deger = var.get().strip()
        if deger:
            return deger
    return date.today().strftime("%d.%m.%Y")


def _sunus_metni_al(app) -> str:
    """Arayüzdeki sunuş metnini (StringVar veya Text kutusundan) güvenli şekilde okur."""
    for alan_adi in ("sunus_metni_var", "sunus_var", "aciklama_var", "not_var"):
        var = getattr(app, alan_adi, None)
        if var is not None:
            deger = var.get().strip()
            if deger:
                return deger

    for widget_adi in ("sunus_metni_text", "sunus_text", "aciklama_text", "not_text"):
        widget = getattr(app, widget_adi, None)
        if widget is not None:
            deger = widget.get("1.0", "end").strip()
            if deger:
                return deger
    return ""


def _sunus_metni_yaz(app, metin: str) -> None:
    """Açılan teklifteki sunuş metnini arayüzdeki uygun alana yazar."""
    for alan_adi in ("sunus_metni_var", "sunus_var", "aciklama_var", "not_var"):
        var = getattr(app, alan_adi, None)
        if var is not None:
            var.set(metin)
            return

    for widget_adi in ("sunus_metni_text", "sunus_text", "aciklama_text", "not_text"):
        widget = getattr(app, widget_adi, None)
        if widget is not None:
            widget.delete("1.0", "end")
            if metin:
                widget.insert("1.0", metin)
            return


def _iskonto_gosterilsin_mi(app) -> bool:
    """Excel, PDF ve yazdırma çıktılarında İskonto (%) sütununu gizler."""
    return False


def _net_birim_fiyat(kalem: dict) -> Decimal:
    """İskonto düşülmüş net birim fiyatı hesaplar."""
    birim_fiyat = Decimal(str(kalem["birim_fiyat"]))
    iskonto_orani = Decimal(str(kalem.get("iskonto_orani", "0")))
    carpan = Decimal("1") - (iskonto_orani / Decimal("100"))
    return (birim_fiyat * carpan).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def ekle_teklif_araclari(app) -> None:
    if hasattr(app, "teklif_islem_cercevesi"):
        app.teklif_islem_cercevesi.destroy()

    sahip = getattr(app, "ana_cerceve", app.root)

    ttk.Separator(sahip, orient="horizontal").pack(fill="x", side="bottom", pady=(4, 0))
    app.teklif_islem_cercevesi = ttk.Frame(sahip, padding=(0, 8, 0, 0))
    app.teklif_islem_cercevesi.pack(fill="x", side="bottom")

    ttk.Button(app.teklif_islem_cercevesi, text="Teklif Kaydet (JSON)", command=lambda: teklif_kaydet(app)).pack(side="left")
    ttk.Button(app.teklif_islem_cercevesi, text="Teklif Aç", command=lambda: teklif_ac(app)).pack(side="left", padx=(8, 0))

    ttk.Button(app.teklif_islem_cercevesi, text="PDF Kaydet (A4)", command=lambda: teklif_pdf_kaydet(app)).pack(side="right", padx=(8, 0))
    ttk.Button(app.teklif_islem_cercevesi, text="Excel'e Aktar (.xlsx)", command=lambda: teklif_excel_aktar(app)).pack(side="right", padx=(8, 0))
    ttk.Button(app.teklif_islem_cercevesi, text="Yazdır / Önizle", command=lambda: teklif_yazdir(app)).pack(side="right")


def _teklif_verisi(app) -> dict:
    return {
        "teklif_no": app.teklif_no_var.get().strip(),
        "teklif_tarihi": _teklif_tarihi_al(app),
        "musteri": app.musteri_var.get().strip(),
        "gecerlilik": app.gecerlilik_var.get().strip(),
        "teslim_sarti": app.teslim_sarti_var.get().strip(),
        "sunus_metni": _sunus_metni_al(app),
        "kdv_orani": app.kdv_var.get().strip(),
        "iskonto_gizle": bool(getattr(app, "iskonto_gizle_var", None).get()) if getattr(app, "iskonto_gizle_var", None) is not None else False,
        "kalemler": [
            {
                "marka": kalem["marka"],
                "kod": kalem["kod"],
                "ad": kalem["ad"],
                "birim": kalem["birim"],
                "miktar": str(kalem["miktar"]),
                "birim_fiyat": str(kalem["birim_fiyat"]),
                "para_birimi": kalem.get("para_birimi", "TL"),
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
        if hasattr(app, "teklif_numarasini_ilerlet"):
            app.teklif_numarasini_ilerlet()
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
        if hasattr(app, "teklif_tarihi_var"):
            app.teklif_tarihi_var.set(str(veri.get("teklif_tarihi", date.today().strftime("%d.%m.%Y"))))
        app.musteri_var.set(str(veri.get("musteri", "")))
        app.gecerlilik_var.set(str(veri.get("gecerlilik", "15 Gün")))
        app.teslim_sarti_var.set(str(veri.get("teslim_sarti", "")))
        _sunus_metni_yaz(app, str(veri.get("sunus_metni", "")))
        app.kdv_var.set(str(veri.get("kdv_orani", "20")))
        if hasattr(app, "iskonto_gizle_var") and "iskonto_gizle" in veri:
            app.iskonto_gizle_var.set(bool(veri.get("iskonto_gizle", False)))

        for satir in veri.get("kalemler", []):
            kalem = {
                "marka": str(satir.get("marka", "GENEL")),
                "kod": str(satir.get("kod", "")),
                "ad": str(satir.get("ad", "")),
                "birim": str(satir.get("birim", "Adet")),
                "miktar": sayi_oku(satir["miktar"]),
                "birim_fiyat": sayi_oku(satir["birim_fiyat"]),
                "para_birimi": str(satir.get("para_birimi", "TL")),
                "iskonto_orani": sayi_oku(satir.get("iskonto_orani", 0)),
                "brut_tutar": Decimal("0.00"),
                "iskonto_tutari": Decimal("0.00"),
                "net_tutar": Decimal("0.00"),
            }
            app._kalem_tutarlarini_hesapla(kalem)
            app.kalemler.append(kalem)
            item_id = app.tablo.insert("", "end", values=("",) * 8)
            app._tablo_satirini_yenile(item_id, kalem)

        if hasattr(app, "_iskonto_gorunumunu_uygula"):
            app._iskonto_gorunumunu_uygula()
        else:
            app.toplamlari_guncelle()
        messagebox.showinfo("Teklif Açıldı", f"Teklif yüklendi:\n{yol}", parent=app.root)
    except Exception as hata:
        messagebox.showerror("Dosya Hatası", f"Teklif açılamadı:\n{hata}", parent=app.root)


def _turkce_font_kaydet() -> tuple[str, str]:
    font_adaylari = [
        ("TurkceFont", "C:/Windows/Fonts/arial.ttf", "TurkceFont-Bold", "C:/Windows/Fonts/arialbd.ttf"),
        ("TurkceFont", "C:/Windows/Fonts/segoeui.ttf", "TurkceFont-Bold", "C:/Windows/Fonts/segoeuib.ttf"),
        ("TurkceFont", "C:/Windows/Fonts/calibri.ttf", "TurkceFont-Bold", "C:/Windows/Fonts/calibrib.ttf"),
    ]
    for normal_ad, normal_yol, kalin_ad, kalin_yol in font_adaylari:
        if os.path.exists(normal_yol) and os.path.exists(kalin_yol):
            if normal_ad not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(normal_ad, normal_yol))
            if kalin_ad not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(kalin_ad, kalin_yol))
            return normal_ad, kalin_ad
    return "Helvetica", "Helvetica-Bold"


def teklif_pdf_kaydet(app) -> None:
    if not app.kalemler:
        messagebox.showwarning("Boş Teklif", "PDF oluşturmadan önce en az bir kalem ekleyin.", parent=app.root)
        return

    varsayilan_ad = (app.teklif_no_var.get().strip() or "Fiyat_Teklifi") + ".pdf"
    yol = filedialog.asksaveasfilename(
        parent=app.root,
        title="PDF Olarak Kaydet (A4)",
        initialfile=varsayilan_ad,
        defaultextension=".pdf",
        filetypes=[("PDF Dosyası", "*.pdf")],
    )
    if not yol:
        return

    try:
        iskonto_var = _iskonto_gosterilsin_mi(app)
        teklif_tarihi = _teklif_tarihi_al(app)
        font_normal, font_kalin = _turkce_font_kaydet()
        doc = SimpleDocTemplate(
            yol,
            pagesize=A4,
            leftMargin=12 * mm,
            rightMargin=12 * mm,
            topMargin=12 * mm,
            bottomMargin=12 * mm,
        )

        stiller = getSampleStyleSheet()
        stil_normal = ParagraphStyle("TrNormal", parent=stiller["Normal"], fontName=font_normal, fontSize=8.5, leading=11)
        stil_sag = ParagraphStyle("TrSag", parent=stil_normal, alignment=2)
        stil_baslik = ParagraphStyle("TrBaslik", parent=stiller["Normal"], fontName=font_kalin, fontSize=16, textColor=colors.HexColor("#2F5597"), leading=20)
        stil_firma_unvan = ParagraphStyle("TrUnvan", parent=stiller["Normal"], fontName=font_kalin, fontSize=11, textColor=colors.HexColor("#1F4E78"), alignment=2, leading=14)
        stil_firma_detay = ParagraphStyle("TrDetay", parent=stiller["Normal"], fontName=font_normal, fontSize=8.5, textColor=colors.HexColor("#444444"), alignment=2, leading=11)
        stil_tablo_baslik = ParagraphStyle("TrTabloBaslik", parent=stiller["Normal"], fontName=font_kalin, fontSize=8, textColor=colors.white, alignment=1)

        elemanlar = []
        firma = getattr(app, "firma_bilgileri", {})
        logo_yolu = Path(firma.get("logo_yolu", ""))

        logo_hucre = ""
        if logo_yolu.is_file():
            try:
                logo_hucre = PdfImage(str(logo_yolu), width=42 * mm, height=16 * mm, kind="proportional")
            except Exception:
                logo_hucre = ""

        firma_metni = [
            Paragraph(html.escape(firma.get("unvan", "")), stil_firma_unvan),
            Paragraph(html.escape(firma.get("adres", "")), stil_firma_detay),
            Paragraph(html.escape(firma.get("iletisim", "")), stil_firma_detay),
        ]
        antet_tablo = Table([[logo_hucre, firma_metni]], colWidths=[70 * mm, 116 * mm])
        antet_tablo.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 0), (-1, -1), 1.5, colors.HexColor("#2F5597")),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        elemanlar.append(antet_tablo)
        elemanlar.append(Spacer(1, 5 * mm))

        elemanlar.append(Paragraph("FİYAT TEKLİFİ", stil_baslik))
        elemanlar.append(Spacer(1, 3 * mm))

        sol_bilgi = [
            Paragraph(f"<b>Teklif No:</b> {html.escape(app.teklif_no_var.get().strip())}", stil_normal),
            Paragraph(f"<b>Müşteri / Firma:</b> {html.escape(app.musteri_var.get().strip())}", stil_normal),
            Paragraph(f"<b>Teslim Şartları:</b> {html.escape(app.teslim_sarti_var.get().strip())}", stil_normal),
        ]
        sag_bilgi = [
            Paragraph(f"<b>Teklif Tarihi:</b> {html.escape(teklif_tarihi)}", stil_sag),
            Paragraph(f"<b>Geçerlilik Süresi:</b> {html.escape(app.gecerlilik_var.get().strip())}", stil_sag),
        ]
        bilgi_tablo = Table([[sol_bilgi, sag_bilgi]], colWidths=[122 * mm, 64 * mm])
        bilgi_tablo.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ]))
        elemanlar.append(bilgi_tablo)

        sunus_metni = _sunus_metni_al(app)
        if sunus_metni:
            elemanlar.append(Spacer(1, 4 * mm))
            sunus_html = html.escape(sunus_metni).replace("\n", "<br/>")
            elemanlar.append(Paragraph(sunus_html, stil_normal))

        elemanlar.append(Spacer(1, 5 * mm))

        if iskonto_var:
            basliklar = [
                Paragraph("Sıra", stil_tablo_baslik),
                Paragraph("Marka", stil_tablo_baslik),
                Paragraph("Ürün Kodu", stil_tablo_baslik),
                Paragraph("Açıklama", stil_tablo_baslik),
                Paragraph("Birim", stil_tablo_baslik),
                Paragraph("Miktar", stil_tablo_baslik),
                Paragraph("Birim Fiyat", stil_tablo_baslik),
                Paragraph("İsk.", stil_tablo_baslik),
                Paragraph("Net Tutar", stil_tablo_baslik),
            ]
            kolon_genislikleri = [9 * mm, 18 * mm, 25 * mm, 56 * mm, 12 * mm, 13 * mm, 21 * mm, 10 * mm, 22 * mm]
        else:
            basliklar = [
                Paragraph("Sıra", stil_tablo_baslik),
                Paragraph("Marka", stil_tablo_baslik),
                Paragraph("Ürün Kodu", stil_tablo_baslik),
                Paragraph("Açıklama", stil_tablo_baslik),
                Paragraph("Birim", stil_tablo_baslik),
                Paragraph("Miktar", stil_tablo_baslik),
                Paragraph("Birim Fiyat", stil_tablo_baslik),
                Paragraph("Tutar", stil_tablo_baslik),
            ]
            kolon_genislikleri = [9 * mm, 18 * mm, 26 * mm, 64 * mm, 12 * mm, 13 * mm, 22 * mm, 22 * mm]

        tablo_verisi = [basliklar]
        for idx, k in enumerate(app.kalemler, start=1):
            dvz = k.get("para_birimi", "TL")
            birim_fiyat_gosterim = k["birim_fiyat"] if iskonto_var else _net_birim_fiyat(k)
            satir = [
                str(idx),
                Paragraph(html.escape(str(k["marka"])), stil_normal),
                Paragraph(html.escape(str(k["kod"] or "-")), stil_normal),
                Paragraph(html.escape(str(k["ad"])), stil_normal),
                str(k["birim"]),
                ondalik_goster(k["miktar"], sifirlari_gizle=True),
                para_format(birim_fiyat_gosterim, dvz),
            ]
            if iskonto_var:
                satir.append(f"%{ondalik_goster(k['iskonto_orani'], sifirlari_gizle=True)}")
            satir.append(para_format(k["net_tutar"], dvz))
            tablo_verisi.append(satir)

        kalem_tablo = Table(tablo_verisi, colWidths=kolon_genislikleri, repeatRows=1)
        kalem_tablo.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 1), (-1, -1), font_normal),
            ("FONTSIZE", (0, 1), (-1, -1), 8),
            ("ALIGN", (0, 1), (0, -1), "CENTER"),
            ("ALIGN", (4, 1), (4, -1), "CENTER"),
            ("ALIGN", (5, 1), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#888888")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]))
        elemanlar.append(kalem_tablo)
        elemanlar.append(Spacer(1, 6 * mm))

        ozetler = app.doviz_bazli_ozet()
        for dvz in ("TL", "EUR", "USD"):
            if dvz not in ozetler:
                continue
            v = ozetler[dvz]
            kdv_yuzde = ondalik_goster(v["kdv_orani"], sifirlari_gizle=True)
            if iskonto_var:
                ozet_satirlari = [
                    [f"[{dvz}] Brüt Toplam:", para_format(v["brut"], dvz)],
                    [f"[{dvz}] Toplam İskonto:", f"-{para_format(v['iskonto'], dvz)}"],
                    [f"[{dvz}] Net Ara Toplam:", para_format(v["ara"], dvz)],
                    [f"[{dvz}] KDV (%{kdv_yuzde}):", f"+{para_format(v['kdv_tutari'], dvz)}"],
                    [f"[{dvz}] GENEL TOPLAM:", para_format(v["genel"], dvz)],
                ]
            else:
                ozet_satirlari = [
                    [f"[{dvz}] Ara Toplam:", para_format(v["ara"], dvz)],
                    [f"[{dvz}] KDV (%{kdv_yuzde}):", f"+{para_format(v['kdv_tutari'], dvz)}"],
                    [f"[{dvz}] GENEL TOPLAM:", para_format(v["genel"], dvz)],
                ]
            ozet_tablo = Table(ozet_satirlari, colWidths=[45 * mm, 32 * mm], hAlign="RIGHT")
            ozet_tablo.setStyle(TableStyle([
                ("FONTNAME", (0, 0), (-1, -2), font_normal),
                ("FONTNAME", (0, -1), (-1, -1), font_kalin),
                ("FONTSIZE", (0, 0), (-1, -2), 8.5),
                ("FONTSIZE", (0, -1), (-1, -1), 9.5),
                ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#EEF2F8")),
                ("LINEABOVE", (0, -1), (-1, -1), 1, colors.HexColor("#2F5597")),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))
            elemanlar.append(ozet_tablo)
            elemanlar.append(Spacer(1, 3 * mm))

        doc.build(elemanlar)
        if hasattr(app, "teklif_numarasini_ilerlet"):
            app.teklif_numarasini_ilerlet()
        messagebox.showinfo("PDF Kaydedildi", f"Teklif A4 PDF olarak kaydedildi:\n{yol}", parent=app.root)
        if os.name == "nt":
            os.startfile(yol)
    except Exception as hata:
        messagebox.showerror("PDF Hatası", f"PDF oluşturulamadı:\n{hata}", parent=app.root)


def _excel_para_bicimi(doviz: str) -> str:
    if doviz == "EUR":
        return '#,##0.00 "€"'
    if doviz == "USD":
        return '#,##0.00 "$"'
    return '#,##0.00 "₺"'


def teklif_excel_aktar(app) -> None:
    if not app.kalemler:
        messagebox.showwarning("Boş Teklif", "Excel'e aktarmadan önce en az bir kalem ekleyin.", parent=app.root)
        return

    varsayilan_ad = (app.teklif_no_var.get().strip() or "Fiyat_Teklifi") + ".xlsx"
    yol = filedialog.asksaveasfilename(
        parent=app.root,
        title="Excel Olarak Kaydet",
        initialfile=varsayilan_ad,
        defaultextension=".xlsx",
        filetypes=[("Excel Çalışma Kitabı", "*.xlsx")],
    )
    if not yol:
        return

    try:
        iskonto_var = _iskonto_gosterilsin_mi(app)
        teklif_tarihi = _teklif_tarihi_al(app)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Fiyat Teklifi"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        kalin = Font(bold=True)
        tablo_baslik_font = Font(bold=True, color="FFFFFF")
        dolgu = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        kenarlik = Border(
            left=Side(style="thin", color="BFBFBF"),
            right=Side(style="thin", color="BFBFBF"),
            top=Side(style="thin", color="BFBFBF"),
            bottom=Side(style="thin", color="BFBFBF"),
        )

        firma = getattr(app, "firma_bilgileri", {})
        logo_yolu = Path(firma.get("logo_yolu", ""))
        if logo_yolu.is_file():
            try:
                img = ExcelImage(str(logo_yolu))
                img.width = 140
                img.height = 55
                ws.add_image(img, "A1")
            except Exception:
                pass

        ws["D1"] = firma.get("unvan", "")
        ws["D1"].font = Font(bold=True, size=13, color="1F4E78")
        ws["D2"] = firma.get("adres", "")
        ws["D3"] = firma.get("iletisim", "")

        ws["A5"] = "FİYAT TEKLİFİ"
        ws["A5"].font = Font(bold=True, size=14)

        ws["A6"] = "Teklif No:"
        ws["A6"].font = kalin
        ws["B6"] = app.teklif_no_var.get().strip()
        ws["A7"] = "Müşteri / Firma:"
        ws["A7"].font = kalin
        ws["B7"] = app.musteri_var.get().strip()
        ws["A8"] = "Teslim Şartları:"
        ws["A8"].font = kalin
        ws["B8"] = app.teslim_sarti_var.get().strip()

        sag_etiket_col = "H" if iskonto_var else "G"
        sag_deger_col = "I" if iskonto_var else "H"
        ws[f"{sag_etiket_col}6"] = "Teklif Tarihi:"
        ws[f"{sag_etiket_col}6"].font = kalin
        ws[f"{sag_etiket_col}6"].alignment = Alignment(horizontal="right")
        ws[f"{sag_deger_col}6"] = teklif_tarihi
        ws[f"{sag_deger_col}6"].alignment = Alignment(horizontal="right")

        ws[f"{sag_etiket_col}7"] = "Geçerlilik Süresi:"
        ws[f"{sag_etiket_col}7"].font = kalin
        ws[f"{sag_etiket_col}7"].alignment = Alignment(horizontal="right")
        ws[f"{sag_deger_col}7"] = app.gecerlilik_var.get().strip()
        ws[f"{sag_deger_col}7"].alignment = Alignment(horizontal="right")

        if iskonto_var:
            basliklar = ["Sıra", "Marka", "Ürün Kodu", "Açıklama", "Birim", "Miktar", "Birim Fiyat", "İskonto (%)", "Net Tutar"]
            son_col = 9
        else:
            basliklar = ["Sıra", "Marka", "Ürün Kodu", "Açıklama", "Birim", "Miktar", "Birim Fiyat", "Tutar"]
            son_col = 8

        sunus_metni = _sunus_metni_al(app)
        baslangic_satir = 10
        if sunus_metni:
            son_harf = openpyxl.utils.get_column_letter(son_col)
            ws.merge_cells(f"A10:{son_harf}10")
            hucre_sunus = ws["A10"]
            hucre_sunus.value = sunus_metni
            hucre_sunus.alignment = Alignment(wrap_text=True, vertical="top")
            satir_sayisi = sunus_metni.count("\n") + 1
            ws.row_dimensions[10].height = max(22, satir_sayisi * 16)
            baslangic_satir = 12

        for col_idx, metin in enumerate(basliklar, start=1):
            hucre = ws.cell(row=baslangic_satir, column=col_idx, value=metin)
            hucre.font = tablo_baslik_font
            hucre.fill = dolgu
            hucre.alignment = Alignment(horizontal="center", vertical="center")
            hucre.border = kenarlik

        for idx, k in enumerate(app.kalemler, start=1):
            r = baslangic_satir + idx
            dvz = k.get("para_birimi", "TL")
            bicim = _excel_para_bicimi(dvz)
            ws.cell(row=r, column=1, value=idx).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=k["marka"]).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=3, value=k["kod"] or "-")
            ws.cell(row=r, column=4, value=k["ad"])
            ws.cell(row=r, column=5, value=k["birim"]).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=6, value=float(k["miktar"])).number_format = "#,##0.##"

            if iskonto_var:
                c_fiyat = ws.cell(row=r, column=7, value=float(k["birim_fiyat"]))
                c_fiyat.number_format = bicim
                c_isk = ws.cell(row=r, column=8, value=float(k["iskonto_orani"]) / 100.0)
                c_isk.number_format = "0.0%"
                c_net = ws.cell(row=r, column=9, value=f"=ROUND(F{r}*G{r}*(1-H{r}), 2)")
                c_net.number_format = bicim
            else:
                net_bf = _net_birim_fiyat(k)
                c_fiyat = ws.cell(row=r, column=7, value=float(net_bf))
                c_fiyat.number_format = bicim
                c_net = ws.cell(row=r, column=8, value=f"=ROUND(F{r}*G{r}, 2)")
                c_net.number_format = bicim

            for col_i in range(1, son_col + 1):
                ws.cell(row=r, column=col_i).border = kenarlik

        ozetler = app.doviz_bazli_ozet()
        ozet_satir = baslangic_satir + len(app.kalemler) + 2
        for dvz in ("TL", "EUR", "USD"):
            if dvz not in ozetler:
                continue
            v = ozetler[dvz]
            bicim = _excel_para_bicimi(dvz)
            kdv_yuzde = ondalik_goster(v["kdv_orani"], sifirlari_gizle=True)
            ws.cell(row=ozet_satir, column=son_col - 1, value=f"[{dvz}] Ara Toplam:").font = kalin
            c_ara = ws.cell(row=ozet_satir, column=son_col, value=float(v["ara"]))
            c_ara.font = kalin
            c_ara.number_format = bicim

            ws.cell(row=ozet_satir + 1, column=son_col - 1, value=f"[{dvz}] KDV (%{kdv_yuzde}):").font = kalin
            c_kdv = ws.cell(row=ozet_satir + 1, column=son_col, value=float(v["kdv_tutari"]))
            c_kdv.number_format = bicim

            ws.cell(row=ozet_satir + 2, column=son_col - 1, value=f"[{dvz}] GENEL TOPLAM:").font = Font(bold=True, size=11)
            c_genel = ws.cell(row=ozet_satir + 2, column=son_col, value=float(v["genel"]))
            c_genel.font = Font(bold=True, size=11)
            c_genel.number_format = bicim
            ozet_satir += 4

        genislikler = {1: 7, 2: 14, 3: 18, 4: 48, 5: 10, 6: 11, 7: 18, 8: 18, 9: 18}
        for col_i in range(1, son_col + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = genislikler[col_i]

        wb.save(yol)
        if hasattr(app, "teklif_numarasini_ilerlet"):
            app.teklif_numarasini_ilerlet()
        messagebox.showinfo("Excel Aktarıldı", f"Teklif Excel olarak kaydedildi:\n{yol}", parent=app.root)
    except Exception as hata:
        messagebox.showerror("Excel Hatası", f"Excel dosyası oluşturulamadı:\n{hata}", parent=app.root)


def teklif_yazdir(app) -> None:
    if not app.kalemler:
        messagebox.showwarning("Boş Teklif", "Yazdırmadan önce en az bir kalem ekleyin.", parent=app.root)
        return

    iskonto_var = _iskonto_gosterilsin_mi(app)
    teklif_tarihi = _teklif_tarihi_al(app)
    sunus_metni = _sunus_metni_al(app)
    firma = getattr(app, "firma_bilgileri", {})
    logo_yolu = Path(firma.get("logo_yolu", ""))
    logo_html = ""
    if logo_yolu.is_file():
        logo_html = f'<img src="{html.escape(logo_yolu.resolve().as_uri())}" alt="Logo" style="max-height:56px;max-width:160px;">'

    satirlar = []
    for idx, kalem in enumerate(app.kalemler, start=1):
        dvz = kalem.get("para_birimi", "TL")
        birim_fiyat_gosterim = kalem["birim_fiyat"] if iskonto_var else _net_birim_fiyat(kalem)
        isk_td = f'<td class="ortala">%{ondalik_goster(kalem["iskonto_orani"], sifirlari_gizle=True)}</td>' if iskonto_var else ""
        satirlar.append(
            f"""
            <tr>
              <td class="ortala">{idx}</td>
              <td class="ortala">{html.escape(str(kalem["marka"]))}</td>
              <td>{html.escape(str(kalem["kod"] or "-"))}</td>
              <td>{html.escape(str(kalem["ad"]))}</td>
              <td class="ortala">{html.escape(str(kalem["birim"]))}</td>
              <td class="sag">{ondalik_goster(kalem["miktar"], sifirlari_gizle=True)}</td>
              <td class="sag">{html.escape(para_format(birim_fiyat_gosterim, dvz))}</td>
              {isk_td}
              <td class="sag">{html.escape(para_format(kalem["net_tutar"], dvz))}</td>
            </tr>
            """
        )

    ozetler = app.doviz_bazli_ozet()
    ozet_bloklari = []
    for dvz in ("TL", "EUR", "USD"):
        if dvz not in ozetler:
            continue
        v = ozetler[dvz]
        kdv_yuzde = ondalik_goster(v["kdv_orani"], sifirlari_gizle=True)
        if iskonto_var:
            ozet_ic = f"""
              <tr><td>[{dvz}] Brüt Toplam:</td><td class="sag">{html.escape(para_format(v['brut'], dvz))}</td></tr>
              <tr><td>[{dvz}] Toplam İskonto:</td><td class="sag">-{html.escape(para_format(v['iskonto'], dvz))}</td></tr>
              <tr><td>[{dvz}] Net Ara Toplam:</td><td class="sag">{html.escape(para_format(v['ara'], dvz))}</td></tr>
              <tr><td>[{dvz}] KDV (%{kdv_yuzde}):</td><td class="sag">+{html.escape(para_format(v['kdv_tutari'], dvz))}</td></tr>
              <tr class="genel"><td>[{dvz}] GENEL TOPLAM:</td><td class="sag">{html.escape(para_format(v['genel'], dvz))}</td></tr>
            """
        else:
            ozet_ic = f"""
              <tr><td>[{dvz}] Ara Toplam:</td><td class="sag">{html.escape(para_format(v['ara'], dvz))}</td></tr>
              <tr><td>[{dvz}] KDV (%{kdv_yuzde}):</td><td class="sag">+{html.escape(para_format(v['kdv_tutari'], dvz))}</td></tr>
              <tr class="genel"><td>[{dvz}] GENEL TOPLAM:</td><td class="sag">{html.escape(para_format(v['genel'], dvz))}</td></tr>
            """
        ozet_bloklari.append(f'<table class="ozet"><tbody>{ozet_ic}</tbody></table>')

    if iskonto_var:
        colgroup_html = """
          <colgroup>
            <col style="width:6%;">
            <col style="width:11%;">
            <col style="width:14%;">
            <col style="width:28%;">
            <col style="width:7%;">
            <col style="width:8%;">
            <col style="width:12%;">
            <col style="width:6%;">
            <col style="width:12%;">
          </colgroup>
        """
        thead_html = """
          <tr>
            <th>Sıra</th>
            <th>Marka</th>
            <th>Ürün Kodu</th>
            <th>Açıklama</th>
            <th>Birim</th>
            <th>Miktar</th>
            <th>Birim Fiyat</th>
            <th>İsk.</th>
            <th>Net Tutar</th>
          </tr>
        """
    else:
        colgroup_html = """
          <colgroup>
            <col style="width:6%;">
            <col style="width:11%;">
            <col style="width:15%;">
            <col style="width:32%;">
            <col style="width:7%;">
            <col style="width:8%;">
            <col style="width:12.5%;">
            <col style="width:12.5%;">
          </colgroup>
        """
        thead_html = """
          <tr>
            <th>Sıra</th>
            <th>Marka</th>
            <th>Ürün Kodu</th>
            <th>Açıklama</th>
            <th>Birim</th>
            <th>Miktar</th>
            <th>Birim Fiyat</th>
            <th>Tutar</th>
          </tr>
        """

    belge = """<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8">
<title>Fiyat Teklifi - A4</title>
<style>
@page {{ size: A4 portrait; margin: 12mm; }}
* {{ box-sizing: border-box; }}
body {{ font-family: Arial, sans-serif; color: #222; font-size: 9.5pt; margin: 0; padding: 0; }}
.a4-sayfa {{ width: 186mm; margin: 0 auto; }}
.antet {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #2F5597; padding-bottom: 6px; margin-bottom: 12px; }}
.firma-bilgi {{ text-align: right; font-size: 9pt; color: #444; }}
.firma-unvan {{ font-size: 12.5pt; font-weight: bold; color: #1F4E78; margin-bottom: 2px; }}
h1 {{ margin: 0 0 8px 0; font-size: 16pt; color: #2F5597; }}
.ust-bilgi-kapsayici {{ display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 10px; }}
.bilgi-sol {{ line-height: 1.6; max-width: 65%; }}
.bilgi-sag {{ text-align: right; line-height: 1.6; }}
table.kalemler {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
table.kalemler th, table.kalemler td {{ border: 1px solid #888; padding: 4px 5px; word-wrap: break-word; }}
table.kalemler th {{ background: #2F5597; color: #fff; font-size: 8.5pt; }}
.ortala {{ text-align: center; }}
.sag {{ text-align: right; white-space: nowrap; }}
.ozet-alan {{ display: flex; justify-content: flex-end; gap: 14px; flex-wrap: wrap; margin-top: 12px; }}
.ozet {{ width: 74mm; border-collapse: collapse; border: 1px solid #ccc; }}
.ozet td {{ border: 0; padding: 3px 6px; }}
.genel td {{ font-size: 10.5pt; font-weight: bold; background: #f2f5f9; border-top: 1px solid #888; }}
.btn-yazdir {{ margin-top: 14px; padding: 8px 16px; font-size: 10.5pt; cursor: pointer; }}
@media print {{ .btn-yazdir {{ display: none; }} .a4-sayfa {{ width: 100%; }} }}
</style>
</head>
<body>
<div class="a4-sayfa">
  <div class="antet">
    <div>{logo_html}</div>
    <div class="firma-bilgi">
      <div class="firma-unvan">{firma_unvan}</div>
      <div>{firma_adres}</div>
      <div>{firma_iletisim}</div>
    </div>
  </div>

  <h1>FİYAT TEKLİFİ</h1>

  <div class="ust-bilgi-kapsayici">
    <div class="bilgi-sol">
      <div><strong>Teklif No:</strong> {teklif_no}</div>
      <div><strong>Müşteri / Firma:</strong> {musteri}</div>
      <div><strong>Teslim Şartları:</strong> {teslim_sarti}</div>
    </div>
    <div class="bilgi-sag">
      <div><strong>Teklif Tarihi:</strong> {teklif_tarihi}</div>
      <div><strong>Geçerlilik Süresi:</strong> {gecerlilik}</div>
    </div>
  </div>

  {sunus_bolumu}

  <table class="kalemler">
    {colgroup_html}
    <thead>{thead_html}</thead>
    <tbody>{satirlar}</tbody>
  </table>

  <div class="ozet-alan">{ozet_bloklari}</div>

  <button class="btn-yazdir" type="button" onclick="window.print()">Yazdır / PDF Kaydet</button>
</div>
</body>
</html>
""".format(
        logo_html=logo_html,
        firma_unvan=html.escape(firma.get("unvan", "")),
        firma_adres=html.escape(firma.get("adres", "")),
        firma_iletisim=html.escape(firma.get("iletisim", "")),
        teklif_no=html.escape(app.teklif_no_var.get().strip()),
        teklif_tarihi=html.escape(teklif_tarihi),
        musteri=html.escape(app.musteri_var.get().strip()),
        gecerlilik=html.escape(app.gecerlilik_var.get().strip()),
        teslim_sarti=html.escape(app.teslim_sarti_var.get().strip()),
        sunus_bolumu=(
            f'<div style="margin: 10px 0; line-height: 1.5; white-space: pre-wrap;">'
            f'{html.escape(sunus_metni)}</div>'
            if sunus_metni else ""
        ),
        colgroup_html=colgroup_html,
        thead_html=thead_html,
        satirlar="".join(satirlar),
        ozet_bloklari="".join(ozet_bloklari),
    )

    yol = Path(tempfile.gettempdir()) / f"teklif_{app.teklif_no_var.get().strip() or 'teklif'}.html"
    try:
        yol.write_text(belge, encoding="utf-8")
        webbrowser.open(yol.as_uri())
    except Exception as hata:
        messagebox.showerror("Yazdırma Hatası", f"Yazdırma önizlemesi açılamadı:\n{hata}", parent=app.root)

