"""Checks extractor.py against the known answers in samples/answers.json.

1. Every field and every item line must be read exactly.
2. Every planted mistake must be found, and nothing else may be flagged.
3. Damaged or unknown invoices must never come out as "OK".
    python check_extractor.py
"""
import json
import tempfile
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd

import extractor as ex

S = Path(__file__).parent / "samples"
answers = json.loads((S / "answers.json").read_text(encoding="utf-8"))
fails = 0


def check(ok: bool, message: str) -> None:
    global fails
    fails += not ok
    print(("PASS  " if ok else "FAIL  ") + message)


def day(text):
    return datetime.strptime(text, "%Y-%m-%d" if text[4] == "-" else "%d/%m/%Y").date()


# ---- 1. fields and lines, read exactly
fields = lines = 0
wrong = []
for a in answers:
    if a["layout"] == "SCAN":
        continue
    got = ex.read_invoice(ex.pdf_text(S / a["file"]), a["file"])
    num = lambda k: Decimal(a[k]) if a.get(k) else None
    want = {"supplier": a["supplier"], "invoice_no": a["invoice_no"], "buyer": a["buyer"], "sst_no": a["sst_no"],
            "date": day(a["date"]), "due_date": day(a["due"]), "subtotal": num("subtotal"), "discount": num("discount"),
            "sst_rate": num("rate"), "sst": num("sst"), "total": num("total")}
    for k, v in want.items():
        fields += 1
        if got[k] != v:
            wrong.append((a["file"], k, got[k], v))
    want_lines = [(n, Decimal(q), Decimal(p), Decimal(m)) for n, q, p, m in a["lines"]]
    lines += len(want_lines)
    if [(l["item"], l["qty"], l["price"], l["amount"]) for l in got["lines"]] != want_lines:
        wrong.append((a["file"], "lines", got["lines"], want_lines))
for w in wrong:
    print("      ", *w)
check(not wrong, f"{fields} fields and {lines} item lines read exactly")

# ---- 2. problems: exactly the planted ones
inv, item_lines, problems = ex.process([(a["file"], S / a["file"]) for a in answers])
planted = sorted((a["file"], p) for a in answers for p in a["problems"])
found = sorted(zip(problems["file"], problems["code"]))
check(found == planted, f"{len(planted)} planted mistakes found, no false alarms")
clean = {a["file"] for a in answers if not a["problems"]}
check(set(inv[inv["status"] == "OK"]["file"]) == clean, f"exactly the {len(clean)} correct invoices are OK")

# ---- 3. damaged or unknown invoices are never OK
good = ex.pdf_text(S / "01_office_supplies.pdf")
broken = {
    "SST line missing": good.replace("Service Tax (8%) 140.88\n", ""),
    "item line missing": good.replace("Carpet shampoo 2 180.50 361.00\n", ""),
    "total missing": good.replace("Total (RM) 1,901.88", ""),
    "total is negative (credit note)": good.replace("Total (RM) 1,901.88", "Total (RM) -1,901.88"),
    "total in another currency": good.replace("Total (RM) 1,901.88", "Total USD 1,901.88"),
    "one digit changed in the total": good.replace("1,901.88", "1,907.88"),
    "unknown wording": good.replace("Subtotal", "Value of work").replace("Total (RM)", "Please transfer"),
}
for name, text in broken.items():
    assert text != good, name
    check(bool(ex.check_invoice(ex.read_invoice(text, "x.pdf"), True)), f"not OK: {name}")
with tempfile.TemporaryDirectory() as tmp:
    bad = Path(tmp) / "bad.pdf"
    bad.write_bytes(b"this is not a pdf")
    check(ex.process([("bad.pdf", bad)])[0].loc[0, "status"] == "Read by hand", "not OK: damaged PDF file")

    # ---- 4. the Excel file says the same
    out = Path(tmp) / "r.xlsx"
    ex.write_excel(inv, item_lines, problems, out)
    x = pd.read_excel(out, sheet_name=None)
    want_total = sum(Decimal(a["total"]) for a in answers if a["file"] in clean)
    ok_total = x["Invoices"].query("status == 'OK'")["total"].sum()
    check(abs(ok_total - float(want_total)) < 0.001, f"Excel total of OK invoices is RM {want_total:,}")
    check(len(x["Problems"]) == len(planted) and len(x["Item Lines"]) == lines, "Excel has every problem and item line")
    del x

print("\nALL CHECKS PASSED" if not fails else f"\n{fails} CHECK(S) FAILED")
raise SystemExit(1 if fails else 0)
