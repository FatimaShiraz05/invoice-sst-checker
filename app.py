"""Streamlit demo: read PDF invoices, check the maths and the SST.
    streamlit run app.py
"""
from decimal import Decimal
from pathlib import Path

import pandas as pd
import streamlit as st

import extractor as ex

SAMPLES = Path(__file__).parent / "samples"
REPO = "https://github.com/FatimaShiraz05/invoice-sst-checker"
MAX_FILES = 20

st.set_page_config(page_title="Invoice and SST Checker", page_icon="🧾", layout="wide")


@st.cache_data(show_spinner="Reading the sample invoices...")
def run_samples():
    return ex.process([(f.name, f) for f in sorted(SAMPLES.glob("*.pdf"))])


def show(df: pd.DataFrame, **kw) -> None:
    st.dataframe(df.map(lambda v: float(v) if isinstance(v, Decimal) else v), hide_index=True, width="stretch", **kw)


st.title("🧾 Invoice and SST Checker")
st.write("Reads supplier invoices (PDF), puts them in one Excel file, and finds wrong sums, "
         "wrong SST and invoices sent twice **before you pay**.")

source = st.radio("Invoices", ["Sample invoices", "My own PDFs"], horizontal=True)
if source == "Sample invoices":
    st.caption("12 fictional invoices. Some have mistakes on purpose.")
    inv, lines, problems = run_samples()
else:
    st.caption("This is a public demo: please do not upload confidential invoices. The app does not save your files. "
               "It knows the wording of the sample designs, so other designs may come out as \"Read by hand\".")
    files = st.file_uploader(f"PDF invoices (up to {MAX_FILES})", type="pdf", accept_multiple_files=True)
    if not files:
        st.stop()
    if len(files) > MAX_FILES:
        st.warning(f"Only the first {MAX_FILES} files are read.")
    inv, lines, problems = ex.process([(f.name, f) for f in files[:MAX_FILES]])

s = dict(ex.summary(inv, problems))
c1, c2, c3, c4 = st.columns([2, 2, 2, 3])
c1.metric("Invoices read", s["Invoices read"])
c2.metric("OK", s["OK"])
c3.metric("Need a check", s["Need a check"] + s["Read by hand"])
c4.metric("Total of OK invoices", f"RM {s['Total of OK invoices (RM)']:,.2f}")

st.download_button("⬇️ Download the Excel report", ex.excel_bytes(inv, lines, problems), file_name="Invoice_Report.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

tab1, tab2, tab3 = st.tabs(["⚠️ Problems", "📄 Invoices", "📦 Item lines"])
money = lambda label: st.column_config.NumberColumn(label, format="%.2f")
with tab1:
    if problems.empty:
        st.success("No problems found.")
    else:
        show(problems[["file", "invoice_no", "problem"]], height=min(35 * (len(problems) + 1) + 3, 600), column_config={
            "file": "File", "invoice_no": "Invoice no.", "problem": st.column_config.TextColumn("Problem", width="large")})
with tab2:
    show(inv[["status", "file", "supplier", "invoice_no", "date", "due_date", "sst_no", "subtotal", "discount", "sst_rate",
              "sst", "total", "recalculated_total", "difference"]], column_config={
        "subtotal": money("Subtotal"), "discount": money("Discount"), "sst_rate": st.column_config.NumberColumn("SST %"),
        "sst": money("SST"), "total": money("Total"), "recalculated_total": money("Recalculated"), "difference": money("Difference")})
    st.caption("Recalculated = quantity × price for each line, minus discount, plus SST at the printed rate. "
               "A positive difference means the invoice asks for too much.")
with tab3:
    show(lines, column_config={"price": money("price"), "amount": money("amount")})

st.divider()
st.caption("The checker confirms that the SST rate exists (5%, 6%, 8% or 10%) and that the sum is right. It does not decide which "
           "rate a product or service needs, and it is not tax advice.")
st.caption(f"Built by Fatima Shiraz · Python, pdfplumber, pandas, Streamlit · [Code on GitHub]({REPO})")
