"""Read PDF invoices, check the maths and the SST, and write one Excel report.

    python extractor.py                         # reads ./samples, writes Invoice_Report.xlsx
    python extractor.py --folder in --out x.xlsx

Values are read from the PDF text with label rules. All sums use Decimal, so
there are no floating-point surprises with money. A value that cannot be read
is reported as missing; it is never guessed.
"""
from __future__ import annotations

import argparse
import io
import re
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pandas as pd
import pdfplumber

# Sales tax is 5% or 10%; service tax is 8%, or 6% for some services.
# The tool checks that the rate exists, not which one a product or service needs.
SST_RATES = {Decimal(5), Decimal(6), Decimal(8), Decimal(10)}
TOLERANCE = Decimal("0.01")  # suppliers may round SST per line or per invoice
SEN = Decimal("0.01")

# The whole rest of the line must be the amount. A negative total (credit note) or
# another currency does not match, so it is reported as missing, not misread.
MONEY = r"(?:RM)?\s*(\d[\d,]*\.\d{2})$"
DATE = r"(\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{4}|\d{1,2} [A-Za-z]{3,9} \d{4})"

# To support a new invoice design, add its wording here.
LABELS = {
    "invoice_no": r"^.*?\b(?:Invoice (?:No\.?|Number|#)|No\. Invois)\s*:?\s*(\S.*?)\s*$",
    "date": r"^(?!.*(?:Due|Akhir)).*?\b(?:Invoice Date|Date|Tarikh)\s*:\s*" + DATE,
    "due_date": r"\b(?:Due Date|Payment due|Tarikh Akhir Bayaran)\s*:\s*" + DATE,
    "buyer": r"^(?:Bill To|Customer|Kepada)\s*:\s*(.+?)(?:\s+Invoice (?:No|Date).*)?\s*$",
    "sst_no": r"\b(?:SST (?:Reg\.? ?)?(?:No\.?|ID)|No\. SST)\s*:?\s*([A-Z]\d{2}-\d{4}-\d{8})",
    "subtotal": r"^(?:Sub-?\s?total|Jumlah Kecil)\s*" + MONEY,
    "discount": r"^(?:Less discount|Discount|Diskaun)\s*-?\s*" + MONEY,
    "sst": r"^(?:SST|Service Tax|Sales Tax|Cukai Jualan|Cukai Perkhidmatan)\s*[@(]?\s*(\d+(?:\.\d+)?)\s*%\s*\)?\s*" + MONEY,
    "total": r"^(?:Total(?: \(RM\))?|Amount due|Jumlah Besar)\s*" + MONEY,
}
LINE_PATTERNS = [
    re.compile(r"^(?P<qty>\d+(?:\.\d+)?) x (?P<item>.+?) @ RM\s?(?P<price>[\d,]+\.\d{2})\s+RM\s?(?P<amount>[\d,]+\.\d{2})$"),
    re.compile(r"^(?:\d+\.\s+)?(?P<item>.+?)\s+(?P<qty>\d+(?:\.\d+)?)\s+(?:RM\s?)?(?P<price>[\d,]+\.\d{2})\s+(?:RM\s?)?(?P<amount>[\d,]+\.\d{2})$"),
]
REQUIRED = ["supplier", "invoice_no", "date", "subtotal", "total"]


def dec(text: str) -> Decimal:
    return Decimal(text.replace(",", ""))


def sen(value: Decimal) -> Decimal:
    return value.quantize(SEN, ROUND_HALF_UP)


def parse_date(text: str) -> date | None:
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


# ---------------------------------------------------------------- reading
def pdf_text(source) -> str:
    with pdfplumber.open(source) as pdf:
        return "\n".join(page.extract_text() or "" for page in pdf.pages).strip()


def read_invoice(text: str, file: str) -> dict:
    inv = {"file": file, "supplier": None, "invoice_no": None, "date": None, "due_date": None, "buyer": None,
           "sst_no": None, "subtotal": None, "discount": None, "sst_rate": None, "sst": None, "total": None, "lines": []}
    rows = [r.strip() for r in text.splitlines() if r.strip()]
    if not rows:
        return inv
    inv["supplier"] = rows[0]
    for field, pattern in LABELS.items():
        m = next((m for r in rows if (m := re.search(pattern, r, re.I))), None)
        if not m:
            continue
        if field in ("date", "due_date"):
            inv[field] = parse_date(m.group(1))
        elif field == "sst":
            inv["sst_rate"], inv["sst"] = Decimal(m.group(1)), dec(m.group(2))
        elif field in ("subtotal", "discount", "total"):
            inv[field] = dec(m.group(1))
        else:
            inv[field] = m.group(1).strip()
    for r in rows:
        m = next((m for p in LINE_PATTERNS if (m := p.match(r))), None)
        if m:
            inv["lines"].append({"item": m["item"], "qty": Decimal(m["qty"]), "price": dec(m["price"]), "amount": dec(m["amount"])})
    return inv


# ---------------------------------------------------------------- checking
def recalculate(inv: dict) -> Decimal | None:
    """What the total should be, worked out from quantity x price."""
    if not inv["lines"]:
        return None
    net = sum((sen(l["qty"] * l["price"]) for l in inv["lines"]), Decimal(0)) - (inv["discount"] or 0)
    return net + (sen(net * inv["sst_rate"] / 100) if inv["sst_rate"] is not None else 0)


def check_invoice(inv: dict, has_text: bool) -> list[dict]:
    found: list[dict] = []

    def add(code, message):
        found.append({"file": inv["file"], "supplier": inv["supplier"] or "", "invoice_no": inv["invoice_no"] or "",
                      "code": code, "problem": message})

    def differs(a, b):
        return abs(a - b) > TOLERANCE

    if not has_text:
        add("no_text", "The PDF has no readable text (probably a scan). Read it by hand or run OCR first.")
        return found
    missing = [f for f in REQUIRED if inv[f] is None] + ([] if inv["lines"] else ["item lines"])
    if missing:
        add("missing_field", "Could not read: " + ", ".join(missing).replace("_", " "))

    for l in inv["lines"]:
        right = sen(l["qty"] * l["price"])
        if differs(right, l["amount"]):
            add("line_maths", f"{l['item']}: {l['qty']} x RM {l['price']:,} is RM {right:,}, but the invoice says RM {l['amount']:,}")
    if inv["lines"] and inv["subtotal"] is not None:
        right = sum(l["amount"] for l in inv["lines"])
        if differs(right, inv["subtotal"]):
            add("subtotal", f"The lines add up to RM {right:,}, but the subtotal says RM {inv['subtotal']:,}")
    if inv["subtotal"] is not None:
        net = inv["subtotal"] - (inv["discount"] or 0)
        if inv["sst"] is not None:
            right = sen(net * inv["sst_rate"] / 100)
            if differs(right, inv["sst"]):
                add("sst_amount", f"{inv['sst_rate']}% of RM {net:,} is RM {right:,}, but the invoice charges RM {inv['sst']:,}")
        if inv["total"] is not None:
            right = net + (inv["sst"] or 0)
            if differs(right, inv["total"]):
                add("total", f"Subtotal, discount and SST give RM {right:,}, but the total says RM {inv['total']:,}")
    if inv["sst"] is not None:
        if inv["sst_rate"] not in SST_RATES:
            add("sst_rate", f"{inv['sst_rate']}% is not a Malaysian SST rate (5%, 6%, 8% or 10%)")
        if not inv["sst_no"]:
            add("sst_number", "SST is charged, but no SST registration number was found")
    if inv["date"] and inv["due_date"] and inv["due_date"] < inv["date"]:
        add("due_date", f"The due date ({inv['due_date']}) is before the invoice date ({inv['date']})")
    return found


def process(files: list[tuple[str, object]]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """files = [(name, path or file object)] -> invoices, item lines, problems"""
    invoices, lines, problems, seen = [], [], [], {}
    for name, source in files:
        try:
            text = pdf_text(source)
        except Exception:  # damaged or password-protected file: report it and go on
            text = ""
        inv = read_invoice(text, name)
        found = check_invoice(inv, bool(text))
        if inv["supplier"] and inv["invoice_no"]:
            key = (inv["supplier"].lower(), inv["invoice_no"].lower())
            if key in seen:
                found.append({"file": name, "supplier": inv["supplier"], "invoice_no": inv["invoice_no"], "code": "duplicate",
                              "problem": f"Same supplier and invoice number as {seen[key]}. Do not pay twice."})
            else:
                seen[key] = name
        right = recalculate(inv)
        status = "OK" if not found else "Read by hand" if found[0]["code"] in ("no_text", "missing_field") else "Check"
        lines += [{"file": name, "invoice_no": inv["invoice_no"], **l} for l in inv.pop("lines")]
        invoices.append({"status": status, **inv, "recalculated_total": right,
                         "difference": inv["total"] - right if right is not None and inv["total"] is not None else None})
        problems += found
    return (pd.DataFrame(invoices),
            pd.DataFrame(lines, columns=["file", "invoice_no", "item", "qty", "price", "amount"]),
            pd.DataFrame(problems, columns=["file", "supplier", "invoice_no", "code", "problem"]))


# ---------------------------------------------------------------- report
def summary(inv: pd.DataFrame, problems: pd.DataFrame) -> list[tuple[str, object]]:
    ok = inv[inv["status"] == "OK"]
    return [("Invoices read", len(inv)),
            ("OK", len(ok)),
            ("Need a check", int((inv["status"] == "Check").sum())),
            ("Read by hand", int((inv["status"] == "Read by hand").sum())),
            ("Problems found", len(problems)),
            ("Total of OK invoices (RM)", sum(ok["total"], Decimal(0))),
            ("SST in OK invoices (RM)", sum(ok["sst"].dropna(), Decimal(0)))]


def write_excel(inv: pd.DataFrame, lines: pd.DataFrame, problems: pd.DataFrame, out) -> None:
    def plain(df):
        return df.map(lambda v: float(v) if isinstance(v, Decimal) else v)

    with pd.ExcelWriter(out, engine="xlsxwriter", date_format="yyyy-mm-dd", datetime_format="yyyy-mm-dd") as xw:
        wb = xw.book
        head = wb.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78", "border": 1, "text_wrap": True, "valign": "top"})
        title, bold = wb.add_format({"bold": True, "font_size": 16}), wb.add_format({"bold": True})
        money, wrap = wb.add_format({"num_format": "#,##0.00"}), wb.add_format({"text_wrap": True, "valign": "top"})
        ws = wb.add_worksheet("Summary"); xw.sheets["Summary"] = ws
        ws.set_column(0, 0, 32); ws.set_column(1, 1, 16)
        ws.write(0, 0, "Invoice and SST check", title)
        for i, (k, v) in enumerate(summary(inv, problems), 2):
            ws.write(i, 0, k, bold); ws.write(i, 1, float(v) if isinstance(v, Decimal) else v, money if "RM" in k else None)
        wide = {"problem": 80, "file": 34, "supplier": 32, "item": 28, "buyer": 18, "sst_no": 20}
        money_cols = {"subtotal", "discount", "sst", "total", "recalculated_total", "difference", "price", "amount"}
        for name, df in (("Invoices", inv), ("Problems", problems), ("Item Lines", lines)):
            plain(df).to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for j, col in enumerate(df.columns):
                ws.write(0, j, col.replace("_", " "), head)
                ws.set_column(j, j, wide.get(col, 13), wrap if col == "problem" else money if col in money_cols else None)
            ws.freeze_panes(1, 0); ws.autofilter(0, 0, max(len(df), 1), len(df.columns) - 1)
        colors = {"OK": "#C6EFCE", "Check": "#FFEB9C", "Read by hand": "#F8CBAD"}
        for value, color in colors.items():
            xw.sheets["Invoices"].conditional_format(1, 0, max(len(inv), 1), 0, {
                "type": "cell", "criteria": "==", "value": f'"{value}"', "format": wb.add_format({"bg_color": color})})


def excel_bytes(inv, lines, problems) -> bytes:
    buf = io.BytesIO()
    write_excel(inv, lines, problems, buf)
    return buf.getvalue()


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--folder", default=str(Path(__file__).parent / "samples"))
    p.add_argument("--out", default="Invoice_Report.xlsx")
    a = p.parse_args()
    files = sorted(f for f in Path(a.folder).iterdir() if f.suffix.lower() == ".pdf")
    if not files:
        raise SystemExit(f"No PDF files in {a.folder}")
    inv, lines, problems = process([(f.name, f) for f in files])
    write_excel(inv, lines, problems, a.out)
    for k, v in summary(inv, problems):
        print(f"{k:<28}{v:,}")
    print()
    for r in problems.itertuples():
        print(f"{r.file}: {r.problem}")
    print(f"\nSaved -> {a.out}")


if __name__ == "__main__":
    main()
