# Invoice and SST Checker

[![CI](https://github.com/FatimaShiraz05/invoice-sst-checker/actions/workflows/ci.yml/badge.svg)](https://github.com/FatimaShiraz05/invoice-sst-checker/actions/workflows/ci.yml)

**🔴 Live demo: [invoice-sst-checker.streamlit.app](https://invoice-sst-checker.streamlit.app)**

**▶ Animated demo, no install: [fatimashiraz05.github.io/invoice-sst-checker](https://fatimashiraz05.github.io/invoice-sst-checker/)** (replay of a real tested run)

Reads supplier invoices (PDF), puts them into one Excel file, and finds mistakes **before the invoice is paid**: wrong sums, wrong Malaysian SST, and the same invoice sent twice.

![Dashboard](screenshots/dashboard.png)

## What it does for a business

A shop or office that types invoices into Excel by hand gets:

- **One Excel file** with every invoice, every item line and every problem
- **A clear reason for each problem**, for example: *"8 x RM 95.00 is RM 760.00, but the invoice says RM 860.00"*
- **A recalculated total** next to the printed one, so an overcharge is easy to see

| Check | Example it catches |
|---|---|
| Quantity × price for each line | RM 860.00 instead of RM 760.00 |
| Lines add up to the subtotal | RM 890.00 instead of RM 870.00 |
| SST amount matches the printed rate | RM 85.00 instead of RM 58.00 |
| SST rate exists in Malaysia (5%, 6%, 8%, 10%) | 7% |
| SST is charged but there is no SST number | |
| Subtotal − discount + SST = total | RM 476.46 instead of RM 467.46 |
| Same supplier and invoice number twice | a copy of an earlier invoice |
| Due date before invoice date | |
| Scanned, damaged or unknown PDF | goes to "Read by hand" |

## Tested

`generate_samples.py` makes 12 fictional invoices in three designs (English, Malay and receipt style) with **9 mistakes planted on purpose**. `check_extractor.py` compares the results with the known answers:

```
PASS  121 fields and 20 item lines read exactly
PASS  9 planted mistakes found, no false alarms
PASS  exactly the 4 correct invoices are OK
PASS  not OK: SST line missing / item line missing / total missing / credit note /
      other currency / one digit changed / unknown wording / damaged PDF
PASS  Excel total of OK invoices is RM 4,648.16
ALL CHECKS PASSED
```

## Limits

- It reads the wording listed in `LABELS` in `extractor.py`. A new invoice design usually needs a few new words there. Until then it is reported as "Read by hand", not guessed.
- The tests use invoices I made myself. For a real job I test with the client's own invoices first.
- Scans need OCR, which is not included.
- It checks that the SST rate exists and the sum is right. It does not decide which rate a product or service needs, and it is not tax advice.

## Run it

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

python extractor.py                          # reads samples, writes Invoice_Report.xlsx
python extractor.py --folder my_invoices     # your own PDFs
python check_extractor.py                    # the tests
streamlit run app.py                         # dashboard at http://localhost:8501
```

## How it works

1. `pdfplumber` takes the text out of the PDF.
2. Label rules find the fields in English or Malay (`Subtotal` / `Jumlah Kecil`, `Service Tax` / `Cukai Jualan`).
3. Plain code does all the maths with `Decimal`, so there are no rounding surprises. A difference of 1 sen is accepted, because suppliers round in different ways.
4. `XlsxWriter` builds the Excel file: Summary, Invoices, Problems, Item Lines.

**Tech:** Python · pdfplumber · pandas · XlsxWriter · Streamlit
