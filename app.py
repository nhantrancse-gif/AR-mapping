
import streamlit as st
import pandas as pd
from processor import process_files
from io import BytesIO

st.set_page_config(
    page_title="ADM | AR Matching Tool",
    page_icon="🌿",
    layout="wide"
)

# =====================================================
# ADM-inspired styling
# =====================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

.stApp {
    background: #f5f7f5;
}

.block-container {
    max-width: 1200px;
    padding-top: 1.5rem;
    padding-bottom: 3rem;
}

header[data-testid="stHeader"] {
    background: transparent;
}

#MainMenu, footer {
    visibility: hidden;
}

.adm-header {
    background: #fff;
    border: 1px solid #e4e9e4;
    border-radius: 18px;
    padding: 18px 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 24px;
    box-shadow: 0 4px 18px rgba(20,50,20,.04);
}

.adm-title {
    color: #176b36;
    font-weight: 800;
    font-size: 25px;
    letter-spacing: -.5px;
    margin: 0;
}

.adm-subtitle {
    color: #65736a;
    font-size: 13px;
    margin-top: 4px;
}

.pill {
    border-radius: 999px;
    padding: 7px 12px;
    background: #eaf4ec;
    color: #176b36;
    font-size: 12px;
    font-weight: 700;
}

.section-title {
    color: #173e25;
    font-size: 19px;
    font-weight: 750;
    margin: 0 0 4px 0;
}

.section-help {
    color: #6b766e;
    font-size: 13px;
    margin-bottom: 16px;
}

.upload-card {
    background: #fff;
    border: 1px solid #e3e9e3;
    border-radius: 16px;
    padding: 20px;
    box-shadow: 0 4px 16px rgba(20,50,20,.035);
}

.file-label {
    color: #234a31;
    font-size: 14px;
    font-weight: 650;
}

div.stButton > button[kind="primary"] {
    background: #176b36;
    border: 0;
    border-radius: 10px;
    padding: .65rem 1.3rem;
    font-weight: 700;
}

div.stButton > button[kind="primary"]:hover {
    background: #12552b;
    border: 0;
}

div[data-testid="stDownloadButton"] button {
    border: 1px solid #176b36;
    color: #176b36;
    background: #fff;
    border-radius: 10px;
    font-weight: 700;
}

div[data-testid="stDownloadButton"] button:hover {
    background: #eef6ef;
    color: #12552b;
}

div[data-testid="stFileUploader"] {
    border-radius: 12px;
}

hr {
    border-color: #e2e9e2;
}
</style>
""", unsafe_allow_html=True)


# =====================================================
# Header / Branding
# =====================================================

logo_col, title_col, badge_col = st.columns(
    [1.25, 3.4, 1.2],
    vertical_alignment="center"
)

with logo_col:
    st.image("adm_logo.png", width=210)

with title_col:
    st.markdown(
        '<div class="adm-title">AR Matching Tool</div>'
        '<div class="adm-subtitle">'
        'Accounts Receivable reconciliation workspace'
        '</div>',
        unsafe_allow_html=True
    )

with badge_col:
    st.markdown(
        '<div style="text-align:right">'
        '<span class="pill">FINANCE · AUTOMATION</span>'
        '</div>',
        unsafe_allow_html=True
    )


# =====================================================
# Upload source files
# =====================================================

st.markdown("<hr>", unsafe_allow_html=True)

st.markdown(
    '<div class="section-title">Upload source files</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="section-help">'
    'Upload all four Excel files to run the AR matching process.'
    '</div>',
    unsafe_allow_html=True
)

col1, col2 = st.columns(2, gap="large")

with col1:

    # 01 - AR Aging Detail
    st.markdown(
        '<div class="file-label">01 · AR Aging Detail</div>',
        unsafe_allow_html=True
    )

    ar_file = st.file_uploader(
        "AR Aging Detail",
        type=["xlsx"],
        key="ar",
        label_visibility="collapsed"
    )

    st.markdown(
        '<div style="height:10px"></div>',
        unsafe_allow_html=True
    )

    # 02 - BKAV Invoice
    st.markdown(
        '<div class="file-label">02 · BKAV Invoice</div>',
        unsafe_allow_html=True
    )

    bkav_file = st.file_uploader(
        "BKAV Invoice",
        type=["xlsx"],
        key="bkav",
        label_visibility="collapsed"
    )


with col2:

    # 03 - Invoices Live
    st.markdown(
        '<div class="file-label">03 · Invoices Live</div>',
        unsafe_allow_html=True
    )

    invoice_file = st.file_uploader(
        "Invoices Live",
        type=["xlsx"],
        key="invoice",
        label_visibility="collapsed"
    )

    st.markdown(
        '<div style="height:10px"></div>',
        unsafe_allow_html=True
    )

    # 04 - Positions & Contracts Live
    st.markdown(
        '<div class="file-label">'
        '04 · Positions & Contracts Live'
        '</div>',
        unsafe_allow_html=True
    )

    position_file = st.file_uploader(
        "Positions & Contracts Live",
        type=["xlsx"],
        key="positions",
        label_visibility="collapsed"
    )


# =====================================================
# Check uploaded files
# =====================================================

files = [
    ar_file,
    bkav_file,
    invoice_file,
    position_file
]

file_names = [
    "AR Aging Detail",
    "BKAV Invoice",
    "Invoices Live",
    "Positions & Contracts Live"
]

ready_count = sum(f is not None for f in files)

st.markdown("<hr>", unsafe_allow_html=True)

status_col, action_col = st.columns(
    [2.5, 1],
    vertical_alignment="center"
)

with status_col:

    st.markdown(f"**Files uploaded:** {ready_count} / 4")

    st.progress(ready_count / 4)

    if ready_count == 4:
        st.success("All source files are ready.")

    else:
        st.caption(
            "Upload the remaining files to enable processing."
        )


with action_col:

    process_clicked = st.button(
        "▶  Process AR Matching",
        type="primary",
        use_container_width=True,
        disabled=(ready_count != 4)
    )


# =====================================================
# Process files
# =====================================================

if process_clicked:

    try:

        with st.spinner(
            "Matching invoices and preparing output workbook..."
        ):

            # -----------------------------------------
            # 1. Receive two DataFrames from processor.py
            # -----------------------------------------

            result, payment_df = process_files(
                ar_file,
                bkav_file,
                invoice_file,
                position_file
            )

            # -----------------------------------------
            # 2. Create Excel workbook in memory
            # -----------------------------------------

            output = BytesIO()

            # -----------------------------------------
            # 3. Export both DataFrames to one workbook
            # -----------------------------------------

            with pd.ExcelWriter(
                output,
                engine="openpyxl"
            ) as writer:

                # Sheet 1: AR Matching Result
                result.to_excel(
                    writer,
                    index=False,
                    sheet_name="AR Matching Result"
                )

                # Sheet 2: Payment
                payment_df.to_excel(
                    writer,
                    index=False,
                    sheet_name="Payment"
                )

            # Reset buffer position after saving workbook
            output.seek(0)

        # ---------------------------------------------
        # 4. Processing completed
        # ---------------------------------------------

        st.success(
            f"Processing completed successfully — "
            f"{len(result):,} AR rows and "
            f"{len(payment_df):,} Payment rows generated."
        )

        # ---------------------------------------------
        # 5. Output metrics
        # ---------------------------------------------

        st.markdown("### Output")

        metric1, metric2, metric3 = st.columns(3)

        metric1.metric(
            "AR Matching Rows",
            f"{len(result):,}"
        )

        metric2.metric(
            "Payment Rows",
            f"{len(payment_df):,}"
        )

        metric3.metric(
            "Excel Sheets",
            "2"
        )

        # ---------------------------------------------
        # 6. Download Excel workbook
        # ---------------------------------------------

        st.download_button(
            label="⬇  Download AR Matching Result.xlsx",
            data=output.getvalue(),
            file_name="AR_Matching_Result.xlsx",
            mime=(
                "application/vnd.openxmlformats-"
                "officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True
        )

    except Exception as e:

        st.error(f"Processing failed: {e}")

        st.exception(e)


# =====================================================
# Footer
# =====================================================

st.markdown(
    "<div style='margin-top:30px;"
    "color:#879188;"
    "font-size:12px;"
    "text-align:center'>"
    "ADM · AR Matching Tool"
    "</div>",
    unsafe_allow_html=True
)
