from io import BytesIO
from pathlib import Path
import base64
import hashlib

import pandas as pd
import streamlit as st
from processor import process_files

st.set_page_config(
    page_title="ADM | AR Matching Tool",
    page_icon="📄",
    layout="wide",
)

# Open Demand visual theme: navy, green accent, white panels.
st.markdown("""
<style>
:root {
    --navy: #09265d;
    --hero: #06235e;
    --green: #58a832;
    --muted: #667586;
    --border: #dce2e8;
    --surface: #f5f7f8;
}
.stApp { background: var(--surface); color: var(--navy); }
.stApp, .stApp button, .stApp input, .stApp label { font-family: Arial, sans-serif; }
.stApp h1, .stApp h2, .stApp h3 { color: var(--navy); }
[data-testid="stHeader"] { background: transparent; }
#MainMenu, footer { visibility: hidden; }
.block-container {
    max-width: 1450px;
    padding: 2rem 3.5rem 2.5rem;
}
[data-testid="stVerticalBlockBorderWrapper"],
[data-testid="stVerticalBlock"][style*="border"] {
    background: white;
    border-color: var(--border) !important;
    border-radius: 5px !important;
}
.brandbar {
    background: #fff;
    border: 1px solid var(--border);
    border-bottom: 0;
    border-radius: 5px 5px 0 0;
    padding: 18px 27px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 20px;
}
.brand-left { display: flex; align-items: center; gap: 24px; }
.brand-logo { max-width: 142px; width: auto; height: auto; max-height: 48px; object-fit: contain; }
.brand-word { color: var(--navy); font-size: 32px; font-weight: 800; letter-spacing: -1.5px; }
.brand-divider { height: 29px; border-left: 1px solid #dce2e8; }
.brand-name { color: var(--navy); font-size: 15px; font-weight: 700; }
.brand-right { color: var(--muted); font-size: 12px; }
.hero {
    padding: 24px 27px 27px;
    background: var(--hero);
    color: #fff;
    border-bottom: 5px solid var(--green);
}
.hero h1 { font: 700 32px Georgia, serif; color: white; margin: 0 0 7px; padding: 0; }
.hero p { font-size: 14px; color: #e0e8f4; margin: 0; }
.section-heading { margin: 0 0 3px; font-size: 20px; font-weight: 700; color: var(--navy); }
.section-caption { color: var(--muted); font-size: 13px; margin: 0 0 8px; }
.upload-title { font-size: 15px; font-weight: 700; color: var(--navy); }
.upload-note { color: var(--muted); font-size: 12px; margin-top: 4px; min-height: 17px; }
.upload-status { font-size: 12px; font-weight: 700; margin: 0 0 4px; }
.status-ok { color: #327c25; }
.status-wait { color: #667586; }
.kpi-card {
    border: 1px solid var(--border); border-top: 4px solid var(--green);
    background: white; border-radius: 5px; padding: 16px 20px;
    min-height: 100px;
}
.kpi-label { font-size: 13px; color: var(--muted); font-weight: 600; }
.kpi-value { font-size: 29px; font-weight: 700; color: var(--navy); margin-top: 8px; font-variant-numeric: tabular-nums; }
[data-testid="stFileUploaderDropzone"] {
    background: #f5f7fa !important;
    border: 1px dashed #b9c6d3 !important;
    border-radius: 4px !important;
    padding: 13px !important;
}
[data-testid="stFileUploaderDropzone"] button {
    color: var(--navy) !important; background: white !important;
    border: 1px solid #b9c6d3 !important; border-radius: 4px !important;
    font-size: 13px !important;
}
[data-testid="stFileUploaderDropzone"] button:hover { border-color: var(--green) !important; }
[data-testid="stButton"] button, [data-testid="stDownloadButton"] button {
    border-radius: 4px !important;
    font-weight: 700 !important; min-height: 43px;
}
[data-testid="stButton"] button[kind="primary"],
[data-testid="stDownloadButton"] button[kind="primary"] {
    background: var(--navy) !important; color: white !important;
    border: 1px solid var(--navy) !important;
}
[data-testid="stButton"] button[kind="primary"]:hover,
[data-testid="stDownloadButton"] button[kind="primary"]:hover {
    background: #173c78 !important;
}
[data-testid="stButton"] button:disabled { opacity: .45; cursor: not-allowed; }
[data-testid="stProgress"] div[role="progressbar"] > div { background: var(--green); }
[data-testid="stTextInput"] input { color: var(--navy); }
[data-testid="stDataFrame"] { border: 1px solid var(--border); border-radius: 4px; overflow: hidden; }
.app-footer { padding: 15px 0 0; border-top: 1px solid var(--border); color: var(--muted); font-size: 12px; }
@media (max-width: 700px) {
    .block-container { padding: 1.3rem 1rem 2rem; }
    .brandbar { padding: 14px 16px; }
    .brand-left { gap: 10px; }
    .brand-logo { max-width: 90px; }
    .brand-right { display: none; }
    .hero { padding: 20px 16px; }
    .hero h1 { font-size: 27px; }
}
</style>
""", unsafe_allow_html=True)


def build_workbook(result, payment_df):
    """Preserve both row sets and all columns, using one output worksheet."""
    payment_normalized = payment_df.rename(columns={
        "Company code": "Company Code",
        "Company": "CompanyName",
    })
    combined_df = pd.concat(
        [result, payment_normalized], ignore_index=True, sort=False
    )
    combined_df = combined_df.sort_values(
        by="CompanyName",
        key=lambda col: col.astype("string").str.strip().str.casefold(),
        ascending=True,
        kind="stable",
        na_position="last",
    ).reset_index(drop=True)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        combined_df.to_excel(
            writer, index=False, sheet_name="AR Matching Result", na_rep=""
        )
    return combined_df, output.getvalue()


def render_header():
    logo_path = Path(__file__).resolve().parent / "adm_logo.png"
    # Use the user's existing logo. A text fallback prevents missing-file errors.
    if logo_path.is_file():
        encoded = base64.b64encode(logo_path.read_bytes()).decode("ascii")
        logo = f'<img class="brand-logo" alt="ADM" src="data:image/png;base64,{encoded}">'
    else:
        logo = '<span class="brand-word">ADM</span>'
    st.markdown(f"""
    <div class="brandbar">
      <div class="brand-left">{logo}<span class="brand-divider"></span>
        <span class="brand-name">Finance Operations</span>
      </div>
      <span class="brand-right">Accounts Receivable</span>
    </div>
    <div class="hero">
      <h1>AR Matching Tool</h1>
      <p>Match invoices and payments into one consolidated Excel report.</p>
    </div>
    """, unsafe_allow_html=True)


def upload_card(title, note, key):
    with st.container(border=True):
        st.markdown(
            f'<div class="upload-title">{title}</div><div class="upload-note">{note}</div>',
            unsafe_allow_html=True,
        )
        file = st.file_uploader(
            title, type=["xlsx"], key=key, label_visibility="collapsed"
        )
        status_class, status = (
            ("status-ok", "●  File uploaded") if file is not None
            else ("status-wait", "○  Awaiting file")
        )
        st.markdown(
            f'<div class="upload-status {status_class}">{status}</div>',
            unsafe_allow_html=True,
        )
        return file


def kpi(label, value):
    st.markdown(
        f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div></div>',
        unsafe_allow_html=True,
    )


def file_signature(files):
    """Invalidate stale results if any input file changes."""
    return tuple(
        (file.name, hashlib.sha256(file.getbuffer()).hexdigest())
        if file is not None else None
        for file in files
    )


render_header()

st.markdown(
    '<div class="section-heading">Source files</div>'
    '<div class="section-caption">Upload the four required .xlsx reports to begin reconciliation.</div>',
    unsafe_allow_html=True,
)
left, right = st.columns(2, gap="medium")
with left:
    ar_file = upload_card("AR Aging Detail", "Customer balances and aging records", "ar")
    bkav_file = upload_card("BKAV Invoice", "BKAV invoice reference data", "bkav")
with right:
    invoice_file = upload_card("Invoices Live", "Sales invoice details", "invoice")
    position_file = upload_card("Positions & Contracts Live", "Contract and commodity details", "positions")

files = [ar_file, bkav_file, invoice_file, position_file]
ready_count = sum(file is not None for file in files)
signature = file_signature(files)

# Keep the result across Streamlit reruns (including search and download).
if st.session_state.get("ar_input_signature") != signature:
    st.session_state["ar_input_signature"] = signature
    st.session_state.pop("ar_output", None)
    st.session_state.pop("ar_company_search", None)

with st.container(border=True):
    status_col, action_col = st.columns([2.5, 1], vertical_alignment="center")
    with status_col:
        st.markdown(f"**{ready_count} of 4 source files uploaded**")
        st.progress(ready_count / 4)
        st.caption(
            "All files ready. You can run AR matching."
            if ready_count == 4 else
            f"{4 - ready_count} file(s) remaining before processing."
        )
    with action_col:
        clicked = st.button(
            "Run AR matching", type="primary",
            use_container_width=True, disabled=ready_count != 4,
        )

if clicked:
    # Clear old results before a new attempt; failed runs must not show old data.
    st.session_state.pop("ar_output", None)
    try:
        with st.spinner("Matching invoices and consolidating payments…"):
            for file in files:
                file.seek(0)
            result, payment_df = process_files(*files)
            combined_df, workbook = build_workbook(result, payment_df)
            st.session_state["ar_output"] = {
                "data": combined_df,
                "workbook": workbook,
                "invoice_count": len(result),
                "payment_count": len(payment_df),
            }
    except Exception as exc:
        st.error(f"Processing failed: {exc}")
        with st.expander("Technical details"):
            st.exception(exc)

st.markdown('<div class="section-heading">Matching results</div>', unsafe_allow_html=True)
report = st.session_state.get("ar_output")

if report is None:
    with st.container(border=True):
        st.caption("Your consolidated report and Excel download will appear here after processing.")
else:
    df = report["data"]
    st.success("Processing complete. Your consolidated report is ready.")
    m1, m2, m3, m4 = st.columns(4, gap="medium")
    with m1:
        kpi("AR matching rows", f"{report['invoice_count']:,}")
    with m2:
        kpi("Payment rows", f"{report['payment_count']:,}")
    with m3:
        kpi("Total combined rows", f"{len(df):,}")
    with m4:
        kpi("Excel worksheets", "1")

    with st.container(border=True):
        search_col, download_col = st.columns([2.5, 1.25], vertical_alignment="bottom")
        with search_col:
            query = st.text_input(
                "Search company", placeholder="Enter company name…",
                key="ar_company_search",
            )
        with download_col:
            st.download_button(
                "Download Excel",
                data=report["workbook"],
                file_name="AR_Matching_Result.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        preview = df
        if query.strip():
            mask = df["CompanyName"].astype("string").str.contains(
                query.strip(), case=False, regex=False, na=False
            )
            preview = df.loc[mask]
        st.caption(
            f"Showing {len(preview):,} of {len(df):,} rows · "
            "CompanyName A–Z · Excel download includes all rows."
        )
        if preview.empty:
            st.info("No matching rows.")
        else:
            # Preview keeps numeric/date types and supports horizontal scrolling.
            st.dataframe(preview, use_container_width=True, hide_index=True, height=420)

st.markdown(
    '<div class="app-footer">ADM · AR Matching Tool</div>',
    unsafe_allow_html=True,
)
