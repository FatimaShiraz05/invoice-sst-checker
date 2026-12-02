"""Create fictional Malaysian invoices (PDF) and the correct answers for them.

All companies, people and SST numbers are made up. Some invoices contain
mistakes on purpose, so the checks in extractor.py can be tested.
    python generate_samples.py
"""
import json
from pathlib import Path

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

OUT = Path(__file__).parent / "samples"
W, H = A4
L, R = 50, W - 50

# problems = what a correct checker must report for this file (nothing more, nothing less)
INVOICES = [
    dict(file="01_office_supplies.pdf", layout="A", supplier="Demo Meranti Office Services", sst_no="W00-0000-00000001",
         invoice_no="MOS-1041", date="03/11/2026", due="03/12/2026", buyer="Contoh Trading",
         lines=[["Monthly office cleaning", "4", "350.00", "1400.00"], ["Carpet shampoo", "2", "180.50", "361.00"]],
         subtotal="1761.00", rate="8", sst="140.88", total="1901.88", problems=[]),
    dict(file="02_kitchen_goods.pdf", layout="B", supplier="Demo Seri Dapur Enterprise", sst_no="B00-0000-00000002",
         invoice_no="SD/2026/207", date="05/11/2026", due="05/12/2026", buyer="Contoh Trading",
         lines=[["Periuk keluli 5L", "12", "64.90", "778.80"], ["Sudu hidangan", "40", "3.75", "150.00"],
                ["Dulang aluminium", "15", "22.40", "336.00"]],
         subtotal="1264.80", rate="10", sst="126.48", total="1391.28", problems=[]),
    dict(file="03_catering.pdf", layout="C", supplier="Demo Nasi Warisan Catering", sst_no="W00-0000-00000003",
         invoice_no="NWC 0088", date="2026-11-07", due="2026-11-21", buyer="Contoh Trading",
         lines=[["Lunch set", "60", "14.50", "870.00"], ["Drinks station", "1", "220.00", "220.00"]],
         subtotal="1090.00", discount="90.00", rate="6", sst="60.00", total="1060.00", problems=[]),
    dict(file="04_wrong_line_amount.pdf", layout="A", supplier="Demo Pantai Printing", sst_no="W00-0000-00000004",
         invoice_no="PP-3310", date="10/11/2026", due="10/12/2026", buyer="Contoh Trading",
         lines=[["A5 flyers (box)", "8", "95.00", "860.00"], ["Banner 3x6 ft", "3", "75.00", "225.00"]],
         subtotal="1085.00", rate="8", sst="86.80", total="1171.80", problems=["line_maths"]),
    dict(file="05_wrong_sst_amount.pdf", layout="B", supplier="Demo Seri Dapur Enterprise", sst_no="B00-0000-00000002",
         invoice_no="SD/2026/219", date="12/11/2026", due="12/12/2026", buyer="Contoh Trading",
         lines=[["Kuali besi 14 inci", "10", "58.00", "580.00"]],
         subtotal="580.00", rate="10", sst="85.00", total="665.00", problems=["sst_amount"]),
    dict(file="06_wrong_total.pdf", layout="C", supplier="Demo Nasi Warisan Catering", sst_no="W00-0000-00000003",
         invoice_no="NWC 0093", date="2026-11-14", due="2026-11-28", buyer="Contoh Trading",
         lines=[["Tea break set", "45", "9.80", "441.00"]],
         subtotal="441.00", rate="6", sst="26.46", total="476.46", problems=["total"]),
    dict(file="07_unusual_sst_rate.pdf", layout="A", supplier="Demo Kota IT Support", sst_no="W00-0000-00000005",
         invoice_no="KIT-778", date="16/11/2026", due="16/12/2026", buyer="Contoh Trading",
         lines=[["Laptop servicing", "5", "120.00", "600.00"]],
         subtotal="600.00", rate="7", sst="42.00", total="642.00", problems=["sst_rate"]),
    dict(file="08_sst_without_number.pdf", layout="B", supplier="Demo Warna Cat & Hardware", sst_no=None,
         invoice_no="WCH/551", date="18/11/2026", due="18/12/2026", buyer="Contoh Trading",
         lines=[["Cat dinding 5L", "6", "89.90", "539.40"], ["Berus cat", "10", "7.20", "72.00"]],
         subtotal="611.40", rate="10", sst="61.14", total="672.54", problems=["sst_number"]),
    dict(file="09_same_invoice_again.pdf", layout="A", supplier="Demo Meranti Office Services", sst_no="W00-0000-00000001",
         invoice_no="MOS-1041", date="03/11/2026", due="03/12/2026", buyer="Contoh Trading",
         lines=[["Monthly office cleaning", "4", "350.00", "1400.00"], ["Carpet shampoo", "2", "180.50", "361.00"]],
         subtotal="1761.00", rate="8", sst="140.88", total="1901.88", problems=["duplicate"]),
    dict(file="10_small_shop_no_sst.pdf", layout="C", supplier="Demo Kedai Bunga Melur", sst_no=None,
         invoice_no="KBM 0012", date="2026-11-20", due="2026-12-04", buyer="Contoh Trading",
         lines=[["Table flowers", "8", "35.00", "280.00"], ["Delivery", "1", "15.00", "15.00"]],
         subtotal="295.00", rate=None, sst=None, total="295.00", problems=[]),
    dict(file="11_wrong_subtotal_and_due_date.pdf", layout="A", supplier="Demo Pantai Printing", sst_no="W00-0000-00000004",
         invoice_no="PP-3342", date="24/11/2026", due="14/11/2026", buyer="Contoh Trading",
         lines=[["Name cards (box)", "20", "28.00", "560.00"], ["Letterhead (ream)", "5", "62.00", "310.00"]],
         subtotal="890.00", rate="8", sst="71.20", total="961.20", problems=["due_date", "subtotal"]),
    dict(file="12_scan_without_text.pdf", layout="SCAN", problems=["no_text"]),
]


def rm(v):
    return f"{float(v):,.2f}"


def layout_a(c, d):
    """English, ruled table, description first."""
    c.setFillColor(HexColor("#1F4E78")); c.rect(0, H - 14, W, 14, fill=1, stroke=0); c.setFillColor(HexColor("#000000"))
    c.setFont("Helvetica-Bold", 16); c.drawString(L, H - 60, d["supplier"])
    c.setFont("Helvetica", 10); c.drawString(L, H - 78, "12 Jalan Contoh, 50000 Kuala Lumpur")
    if d["sst_no"]:
        c.drawString(L, H - 92, f"SST Reg. No: {d['sst_no']}")
    c.setFont("Helvetica-Bold", 13); c.drawRightString(R, H - 116, "INVOICE")
    c.setFont("Helvetica", 10)
    for i, t in enumerate([f"Invoice No: {d['invoice_no']}", f"Invoice Date: {d['date']}", f"Due Date: {d['due']}"]):
        c.drawRightString(R, H - 134 - 14 * i, t)
    c.drawString(L, H - 134, f"Bill To: {d['buyer']}")
    y = H - 205
    c.setFont("Helvetica-Bold", 10); c.drawString(L, y, "Description")
    for x, t in ((330, "Qty"), (430, "Unit Price (RM)"), (R, "Amount (RM)")):
        c.drawRightString(x, y, t)
    c.line(L, y - 5, R, y - 5); c.setFont("Helvetica", 10)
    for name, q, p, a in d["lines"]:
        y -= 20; c.drawString(L, y, name); c.drawRightString(330, y, q); c.drawRightString(430, y, rm(p)); c.drawRightString(R, y, rm(a))
    c.line(L, y - 7, R, y - 7)
    return [("Subtotal", d["subtotal"]), ("Discount", d.get("discount")), (f"Service Tax ({d['rate']}%)", d["sst"]), ("Total (RM)", d["total"])], y - 28


def layout_b(c, d):
    """Malay labels, numbered rows, quantity with a unit price in RM."""
    c.setFont("Times-Bold", 17); c.drawCentredString(W / 2, H - 60, d["supplier"])
    c.setFont("Times-Roman", 10); c.drawCentredString(W / 2, H - 76, "Lot 8, Taman Contoh, 47300 Petaling Jaya")
    if d["sst_no"]:
        c.drawCentredString(W / 2, H - 90, f"No. SST: {d['sst_no']}")
    c.setFont("Times-Bold", 14); c.drawCentredString(W / 2, H - 118, "INVOIS")
    c.setFont("Times-Roman", 11)
    for i, t in enumerate([f"No. Invois: {d['invoice_no']}", f"Tarikh: {d['date']}", f"Tarikh Akhir Bayaran: {d['due']}", f"Kepada: {d['buyer']}"]):
        c.drawString(L, H - 146 - 15 * i, t)
    y = H - 235
    c.setFont("Times-Bold", 11); c.drawString(L, y, "Bil"); c.drawString(L + 30, y, "Keterangan")
    for x, t in ((340, "Kuantiti"), (440, "Harga Seunit"), (R, "Amaun")):
        c.drawRightString(x, y, t)
    c.setFont("Times-Roman", 11)
    for i, (name, q, p, a) in enumerate(d["lines"], 1):
        y -= 20; c.drawString(L, y, f"{i}."); c.drawString(L + 30, y, name)
        c.drawRightString(340, y, q); c.drawRightString(440, y, f"RM {rm(p)}"); c.drawRightString(R, y, f"RM {rm(a)}")
    return [("Jumlah Kecil", d["subtotal"]), ("Diskaun", d.get("discount")), (f"Cukai Jualan {d['rate']}%", d["sst"]), ("Jumlah Besar", d["total"])], y - 30


def layout_c(c, d):
    """Receipt style: '60 x Lunch set @ RM14.50'."""
    c.setFont("Courier-Bold", 14); c.drawString(L, H - 60, d["supplier"])
    c.setFont("Courier", 10); y = H - 78
    head = ["Jalan Contoh 3, Kuala Lumpur"] + ([f"SST ID: {d['sst_no']}"] if d["sst_no"] else [])
    head += ["", f"Invoice #: {d['invoice_no']}", f"Date: {d['date']}", f"Payment due: {d['due']}", f"Customer: {d['buyer']}", ""]
    for t in head:
        c.drawString(L, y, t); y -= 14
    for name, q, p, a in d["lines"]:
        c.drawString(L, y, f"{q} x {name} @ RM{rm(p)}"); c.drawRightString(R, y, f"RM{rm(a)}"); y -= 16
    return [("Sub-total", d["subtotal"]), ("Less discount", d.get("discount")), (f"SST @ {d['rate']}%", d["sst"]), ("Amount due", d["total"])], y - 14


def draw(d):
    c = canvas.Canvas(str(OUT / d["file"]), pagesize=A4, invariant=1)
    c.setTitle("Fictional sample invoice")
    if d["layout"] == "SCAN":  # stands for a scanned page: shapes only, no text layer
        c.setFillColor(HexColor("#DDDDDD")); c.rect(L, 120, R - L, H - 240, fill=1, stroke=0)
        c.setFillColor(HexColor("#777777"))
        for i in range(18):
            c.rect(L + 30, H - 170 - 30 * i, 150 + (i * 67) % 260, 8, fill=1, stroke=0)
    else:
        totals, y = {"A": layout_a, "B": layout_b, "C": layout_c}[d["layout"]](c, d)
        for label, value in totals:
            if value is not None:
                sign = "-" if label in ("Discount", "Diskaun", "Less discount") else ""
                prefix = "" if d["layout"] == "A" else "RM" if d["layout"] == "C" else "RM "
                c.drawString(330, y, label); c.drawRightString(R, y, f"{sign}{prefix}{rm(value)}"); y -= 16
        c.setFont("Helvetica-Oblique", 8); c.drawString(L, 40, "Fictional sample for a software demo. Not a real invoice.")
    c.save()


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    for inv in INVOICES:
        draw(inv)
    (OUT / "answers.json").write_text(json.dumps(INVOICES, indent=1), encoding="utf-8")
    print(f"{len(INVOICES)} invoices -> {OUT}")
