"""Generate fictional invoices in four different layouts plus one photographed receipt.

Layouts differ on purpose (labels, date and number formats, currencies, table vs.
free text) so the extractor is tested the way real inbox invoices would test it.
One invoice has a math error and one is a duplicate, to show the validation step.

    python make_sample_invoices.py --force
"""
import math
import random
import sys
from datetime import date, timedelta
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont
from reportlab.lib.colors import HexColor, white
from reportlab.lib.pagesizes import A4, letter
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "samples" / "invoices"
random.seed(7)


def money_us(v, sym="$"):
    return f"{sym}{v:,.2f}"


def money_eu(v):
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def totals(items, rate):
    sub = round(sum(q * p for _, q, p in items), 2)
    tax = round(sub * rate, 2)
    return sub, tax, round(sub + tax, 2)


def layout_a(path, inv_no, inv_date, items, rate=0.0825, bump_total=0.0):
    """US distributor: boxed table, Invoice #, MM/DD/YYYY, sales tax."""
    W, H = letter
    c = canvas.Canvas(str(path), pagesize=letter)
    c.setFillColor(HexColor("#0F766E"))
    c.rect(0, H - 8, W, 8, stroke=0, fill=1)
    c.setFillColor(HexColor("#111827"))
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, H - 60, "Northline Industrial Supply")
    c.setFont("Helvetica", 9)
    c.drawString(50, H - 74, "880 Foundry Road, Dayton, OH 45402")
    c.drawString(50, H - 86, "Tax ID: 31-7745120   |   (555) 314-2200")
    c.setFont("Helvetica-Bold", 22)
    c.drawRightString(W - 50, H - 62, "INVOICE")
    c.setFont("Helvetica", 9.5)
    due = inv_date + timedelta(days=30)
    meta = [("Invoice #:", inv_no), ("Invoice Date:", inv_date.strftime("%m/%d/%Y")),
            ("Due Date:", due.strftime("%m/%d/%Y")), ("Terms:", "Net 30")]
    y = H - 84
    for k, v in meta:
        c.drawRightString(W - 140, y, k)
        c.drawRightString(W - 50, y, v)
        y -= 13
    c.setFont("Helvetica-Bold", 9.5)
    c.drawString(50, H - 150, "BILL TO")
    c.setFont("Helvetica", 9.5)
    for i, line in enumerate(["Brightline Facility Services", "Attn: Accounts Payable",
                              "1200 Example Blvd", "Springfield, IL 62701"]):
        c.drawString(50, H - 164 - i * 12, line)
    top = H - 240
    cols = [50, 330, 390, 470, W - 50]
    c.setFillColor(HexColor("#E5F3F1"))
    c.rect(cols[0], top - 18, cols[-1] - cols[0], 18, stroke=0, fill=1)
    c.setFillColor(HexColor("#111827"))
    c.setFont("Helvetica-Bold", 9.5)
    heads = ["Description", "Qty", "Unit Price", "Amount"]
    for i, h in enumerate(heads):
        if i == 0:
            c.drawString(cols[0] + 6, top - 13, h)
        else:
            c.drawRightString(cols[i + 1] - 6, top - 13, h)
    c.setFont("Helvetica", 9.5)
    y = top - 18
    for desc, q, p in items:
        y -= 18
        c.drawString(cols[0] + 6, y + 5, desc)
        c.drawRightString(cols[2] - 6, y + 5, f"{q:g}")
        c.drawRightString(cols[3] - 6, y + 5, money_us(p))
        c.drawRightString(cols[4] - 6, y + 5, money_us(q * p))
    c.setStrokeColor(HexColor("#9CA3AF"))
    c.setLineWidth(0.6)
    rows = [top] + [top - 18 - 18 * i for i in range(len(items) + 1)]
    for yy in rows:
        c.line(cols[0], yy, cols[-1], yy)
    for xx in cols:
        c.line(xx, top, xx, rows[-1])
    sub, tax, total = totals(items, rate)
    total = round(total + bump_total, 2)
    y = rows[-1] - 24
    c.setFont("Helvetica", 10)
    for k, v, bold in [("Subtotal", sub, False), (f"Sales Tax ({rate * 100:.2f}%)", tax, False),
                       ("Total Due", total, True)]:
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 10.5 if bold else 10)
        c.drawString(cols[2], y, k)
        c.drawRightString(cols[-1] - 6, y, money_us(v))
        y -= 16
    c.setFont("Helvetica", 8.5)
    c.setFillColor(HexColor("#6B7280"))
    c.drawString(50, 60, "Please include the invoice number with your payment. Thank you for your business.")
    c.save()


def layout_b(path, inv_no, inv_date, items, rate=0.20):
    """UK services firm: minimal, no grid lines, '12 Nov 2026', VAT, GBP."""
    W, H = A4
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFillColor(HexColor("#1E293B"))
    c.setFont("Helvetica-Bold", 20)
    c.drawString(56, H - 72, "Clearwater Electrical Ltd")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor("#475569"))
    c.drawString(56, H - 88, "Unit 4, Riverside Works, Leeds LS10 1AB  |  VAT Reg No. GB 284 5521 07")
    c.setFillColor(HexColor("#1E293B"))
    c.setFont("Helvetica-Bold", 11)
    c.drawString(56, H - 130, "Invoice no. " + inv_no)
    c.setFont("Helvetica", 10)
    c.drawString(56, H - 146, "Issue date: " + inv_date.strftime("%d %b %Y"))
    c.drawString(56, H - 160, "Payment due: " + (inv_date + timedelta(days=14)).strftime("%d %b %Y"))
    c.drawString(330, H - 130, "Billed to")
    c.drawString(330, H - 146, "Brightline Facility Services UK")
    c.drawString(330, H - 160, "22 Albion Street, Leeds LS1 6HX")
    y = H - 210
    c.setFont("Helvetica-Bold", 9.5)
    c.drawString(56, y, "Service")
    c.drawRightString(380, y, "Hours")
    c.drawRightString(460, y, "Rate")
    c.drawRightString(W - 56, y, "Line total")
    c.setStrokeColor(HexColor("#CBD5E1"))
    c.line(56, y - 6, W - 56, y - 6)
    c.setFont("Helvetica", 10)
    for desc, q, p in items:
        y -= 20
        c.drawString(56, y, desc)
        c.drawRightString(380, y, f"{q:g}")
        c.drawRightString(460, y, f"£{p:,.2f}")
        c.drawRightString(W - 56, y, f"£{q * p:,.2f}")
    c.line(56, y - 8, W - 56, y - 8)
    sub, tax, total = totals(items, rate)
    y -= 30
    for k, v in [("Net", sub), (f"VAT ({rate * 100:.0f}%)", tax)]:
        c.drawString(360, y, k)
        c.drawRightString(W - 56, y, f"£{v:,.2f}")
        y -= 16
    c.setFont("Helvetica-Bold", 12)
    c.drawString(360, y - 4, "Amount due")
    c.drawRightString(W - 56, y - 4, f"£{total:,.2f}")
    c.setFont("Helvetica", 8.5)
    c.setFillColor(HexColor("#64748B"))
    c.drawString(56, 70, "Bank transfer to Clearwater Electrical Ltd, sort code 00-00-00, account 00000000 (sample).")
    c.save()


def layout_c(path, inv_no, inv_date, items, rate=0.19):
    """German supplier writing in English: DD.MM.YYYY, 1.234,56 EUR, net/VAT/total."""
    W, H = A4
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Helvetica-Bold", 15)
    c.drawString(60, H - 70, "Brandt & Söhne Technik GmbH")
    c.setFont("Helvetica", 8.5)
    c.drawString(60, H - 84, "Industriestraße 17, 70565 Stuttgart, Germany  -  USt-IdNr.: DE 811 202 554")
    c.setFont("Helvetica-Bold", 13)
    c.drawString(60, H - 130, "Invoice")
    c.setFont("Helvetica", 9.5)
    rows = [("Invoice Number:", inv_no), ("Invoice Date:", inv_date.strftime("%d.%m.%Y")),
            ("Due Date:", (inv_date + timedelta(days=30)).strftime("%d.%m.%Y")),
            ("Customer No.:", "K-20931")]
    y = H - 150
    for k, v in rows:
        c.drawString(60, y, k)
        c.drawString(160, y, v)
        y -= 13
    c.drawString(340, H - 150, "Brightline Facility Services")
    c.drawString(340, H - 163, "1200 Example Blvd")
    c.drawString(340, H - 176, "Springfield, IL 62701, USA")
    top = H - 230
    cols = [60, 90, 330, 380, 460, W - 60]
    heads = ["Pos.", "Item", "Qty", "Unit price", "Total"]
    c.setFont("Helvetica-Bold", 9)
    for i, h in enumerate(heads):
        if i < 2:
            c.drawString(cols[i] + 4, top - 12, h)
        else:
            c.drawRightString(cols[i + 1] - 4, top - 12, h)
    c.setFont("Helvetica", 9)
    y = top - 16
    for n, (desc, q, p) in enumerate(items, start=1):
        y -= 16
        c.drawString(cols[0] + 4, y + 4, str(n))
        c.drawString(cols[1] + 4, y + 4, desc)
        c.drawRightString(cols[3] - 4, y + 4, f"{q:g}")
        c.drawRightString(cols[4] - 4, y + 4, money_eu(p))
        c.drawRightString(cols[5] - 4, y + 4, money_eu(q * p))
    c.setLineWidth(0.5)
    lines = [top, top - 16] + [top - 16 - 16 * (i + 1) for i in range(len(items))]
    for yy in lines:
        c.line(cols[0], yy, cols[-1], yy)
    for xx in cols:
        c.line(xx, top, xx, lines[-1])
    sub, tax, total = totals(items, rate)
    y = lines[-1] - 22
    for k, v, b in [("Net amount", sub, False), (f"VAT {rate * 100:.0f}%", tax, False), ("Total amount", total, True)]:
        c.setFont("Helvetica-Bold" if b else "Helvetica", 9.5)
        c.drawString(330, y, k)
        c.drawRightString(W - 64, y, money_eu(v))
        y -= 14
    c.setFont("Helvetica", 8)
    c.drawString(60, 80, "Payment within 30 days without deduction. IBAN DE00 0000 0000 0000 0000 00 (sample).")
    c.save()


def layout_d(path, inv_no, inv_date, items, rate=0.0, bump_total=0.0):
    """Small service company: items written as text lines, no table at all."""
    W, H = letter
    c = canvas.Canvas(str(path), pagesize=letter)
    c.setFont("Helvetica-Bold", 18)
    c.drawString(60, H - 70, "Peak HVAC Services")
    c.setFont("Helvetica", 9.5)
    c.drawString(60, H - 86, "PO Box 2210, Boise, ID 83702  -  peakhvac@example.com")
    c.setFont("Helvetica-Bold", 12)
    c.drawString(60, H - 130, f"INVOICE NO. {inv_no}")
    c.setFont("Helvetica", 10)
    c.drawString(60, H - 148, f"Date: {inv_date.strftime('%B %d, %Y')}")
    c.drawString(60, H - 162, f"Due: {(inv_date + timedelta(days=15)).strftime('%B %d, %Y')}")
    c.drawString(60, H - 190, "Customer: Brightline Facility Services, 1200 Example Blvd, Springfield")
    c.setFont("Helvetica-Bold", 10)
    c.drawString(60, H - 225, "Work and materials")
    c.setFont("Helvetica", 10)
    y = H - 245
    for desc, q, p in items:
        c.drawString(72, y, f"{q:g} x {desc} @ {p:.2f} = {q * p:.2f}")
        y -= 16
    sub, tax, total = totals(items, rate)
    total = round(total + bump_total, 2)
    y -= 14
    c.drawString(72, y, f"Subtotal: {sub:,.2f} USD")
    c.drawString(72, y - 16, f"Tax: {tax:,.2f} USD")
    c.setFont("Helvetica-Bold", 11)
    c.drawString(72, y - 34, f"TOTAL: {total:,.2f} USD")
    c.setFont("Helvetica", 9)
    c.drawString(60, 70, "Thank you! Questions about this invoice: peakhvac@example.com")
    c.save()


def receipt_photo(path):
    """A photographed paper receipt: rotated, shadowed and slightly blurred (needs AI mode)."""
    fonts = ["arial.ttf", "DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "/Library/Fonts/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf"]

    def font(size):
        for f in fonts:
            try:
                return ImageFont.truetype(f, size)
            except OSError:
                continue
        return ImageFont.load_default()

    paper = Image.new("RGB", (560, 880), (250, 249, 244))
    d = ImageDraw.Draw(paper)
    y = 30
    for text, size, center in [("QUICK HARDWARE #12", 34, True), ("415 Main St, Tucson AZ 85701", 20, True),
                               ("Tel (555) 610-4477", 20, True)]:
        f = font(size)
        w = d.textlength(text, font=f)
        d.text(((560 - w) / 2 if center else 30, y), text, fill=(30, 30, 30), font=f)
        y += size + 10
    y += 10
    f = font(21)
    d.text((30, y), "Receipt: 0012-88315", fill=(30, 30, 30), font=f)
    y += 30
    d.text((30, y), "Date: 11/21/2026  14:37", fill=(30, 30, 30), font=f)
    y += 40
    items = [("PVC elbow 3/4in", 6, 1.29), ("Pipe cement 8oz", 1, 7.49), ("Teflon tape", 2, 1.99),
             ("Hose clamp 2in", 4, 2.15)]
    for desc, q, p in items:
        d.text((30, y), f"{desc}", fill=(30, 30, 30), font=f)
        y += 26
        d.text((60, y), f"{q} @ {p:.2f}", fill=(60, 60, 60), font=f)
        amt = f"{q * p:.2f}"
        d.text((530 - d.textlength(amt, font=f), y), amt, fill=(30, 30, 30), font=f)
        y += 34
    sub = round(sum(q * p for _, q, p in items), 2)
    tax = round(sub * 0.087, 2)
    for k, v in [("SUBTOTAL", sub), ("TAX 8.7%", tax), ("TOTAL", round(sub + tax, 2))]:
        fb = font(24 if k == "TOTAL" else 21)
        d.text((30, y), k, fill=(20, 20, 20), font=fb)
        val = f"{v:.2f}"
        d.text((530 - d.textlength(val, font=fb), y), val, fill=(20, 20, 20), font=fb)
        y += 34
    y += 10
    d.text((30, y), "VISA ****4417   APPROVED", fill=(60, 60, 60), font=f)
    y += 40
    d.text((140, y), "THANK YOU!", fill=(30, 30, 30), font=font(26))

    bg = Image.new("RGB", (900, 1100), (120, 96, 70))
    bd = ImageDraw.Draw(bg)
    for i in range(0, 1100, 7):
        shade = 110 + int(10 * math.sin(i / 23.0))
        bd.line([(0, i), (900, i + 40)], fill=(shade, shade - 22, shade - 45), width=4)
    shadow = Image.new("RGBA", (600, 920), (0, 0, 0, 0))
    ImageDraw.Draw(shadow).rectangle([20, 20, 580, 900], fill=(0, 0, 0, 120))
    shadow = shadow.filter(ImageFilter.GaussianBlur(14)).rotate(-4, expand=True, resample=Image.BICUBIC)
    bg.paste(shadow, (150, 90), shadow)
    rot = paper.convert("RGBA").rotate(-4, expand=True, resample=Image.BICUBIC, fillcolor=(0, 0, 0, 0))
    bg.paste(rot, (160, 80), rot)
    bg = bg.filter(ImageFilter.GaussianBlur(0.7))
    bg.save(path, quality=82)


def build():
    OUT.mkdir(parents=True, exist_ok=True)
    supply = [("Ball bearing 6205-2RS", 12, 4.85), ("V-belt A42", 6, 9.40), ("Grease cartridge 14oz", 10, 6.75),
              ("Hex bolt M12x60 (box of 25)", 2, 18.20), ("Safety glasses, clear", 12, 3.95),
              ("Nitrile gloves L (box)", 4, 11.50)]
    dates = [date(2026, 11, d) for d in (3, 9, 12, 16, 18, 20, 23, 24, 25)]
    layout_a(OUT / "northline_NIS-10421.pdf", "NIS-10421", dates[0], random.sample(supply, 4))
    layout_a(OUT / "northline_NIS-10437.pdf", "NIS-10437", dates[3], random.sample(supply, 3))
    layout_a(OUT / "northline_NIS-10452.pdf", "NIS-10452", dates[6], random.sample(supply, 5), bump_total=10.00)
    layout_b(OUT / "clearwater_CWE-2026-118.pdf", "CWE-2026-118", dates[1],
             [("Fault finding - distribution board", 3.5, 62.00), ("Emergency call-out", 1, 95.00),
              ("RCBO replacement (labour)", 2, 62.00)])
    layout_b(OUT / "clearwater_CWE-2026-131.pdf", "CWE-2026-131", dates[5],
             [("EICR inspection - 3 floors", 7, 58.00), ("Report and certificate", 1, 120.00)])
    layout_c(OUT / "brandt_RE-2026-0457.pdf", "RE-2026-0457", dates[2],
             [("Frequency inverter 7.5 kW", 2, 1180.00), ("EMC filter", 2, 214.50), ("Commissioning (hours)", 6, 96.00)])
    layout_c(OUT / "brandt_RE-2026-0472.pdf", "RE-2026-0472", dates[7],
             [("Proximity sensor M18", 10, 42.30), ("Connector cable 5m", 10, 18.90)])
    hvac = [("Air filter 20x25x2", 4, 12.40), ("Service labour (hours)", 3, 85.00), ("Refrigerant R-454B (lb)", 2.5, 38.00)]
    layout_d(OUT / "peak-hvac_PHS-7781.pdf", "PHS-7781", dates[4], hvac)
    layout_d(OUT / "peak-hvac_PHS-7781_resent.pdf", "PHS-7781", dates[4], hvac)
    layout_d(OUT / "peak-hvac_PHS-7790.pdf", "PHS-7790", dates[8],
             [("Condensate pump replacement", 1, 164.00), ("Service labour (hours)", 1.5, 85.00)])
    receipt_photo(OUT / "receipt_photo_quick-hardware.jpg")
    print(f"Sample invoices -> {OUT.relative_to(ROOT)} ({len(list(OUT.iterdir()))} files, fictional)")


if __name__ == "__main__":
    if OUT.exists() and any(OUT.iterdir()) and "--force" not in sys.argv:
        print("samples/invoices already has files. Run with --force to recreate them.")
        sys.exit(0)
    build()
