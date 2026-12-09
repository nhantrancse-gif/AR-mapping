import re
import pandas as pd


def _read_excel(uploaded_file, **kwargs):
    """Read an uploaded Streamlit file safely."""
    uploaded_file.seek(0)
    return pd.read_excel(uploaded_file, engine="openpyxl", **kwargs)


def process_files(ar_file, bkav_file, invoice_file, position_file):
    """Process four uploaded Excel files and return the AR matching result."""

    # =====================================================
    # 1. AR Aging Detail
    # Header is on Excel row 7 (skip first 6 rows)
    # =====================================================
    ar_df = _read_excel(ar_file, skiprows=6)

    customer_col = "Customer"

    if customer_col not in ar_df.columns:
        raise ValueError(
            f'AR Aging file is missing required column: "{customer_col}"'
        )

    marker_mask = ar_df[customer_col].astype(str).str.contains(
        "No Customer/Project",
        case=False,
        na=False
    )

    if not marker_mask.any():
        raise ValueError(
            'AR Aging file does not contain the "No Customer/Project" marker.'
        )

    start_idx = marker_mask[marker_mask].index[0]
    ar_df = ar_df.loc[start_idx + 1:].copy()

    # =====================================================
    # Extract Company Code + Company Name
    # =====================================================

    current_company = None
    current_company_code = None

    company_list = []
    company_code_list = []

    for value in ar_df[customer_col]:

        text = str(value).strip()

        m1 = re.match(
            r"^Total\s*-\s*(SA\d+)\s+(.*)$",
            text,
            flags=re.IGNORECASE
        )

        m2 = re.match(
            r"^(SA\d+)\s+(.*)$",
            text,
            flags=re.IGNORECASE
        )

        if m1:
            current_company_code = m1.group(1).strip()
            current_company = m1.group(2).strip()

        elif m2:
            current_company_code = m2.group(1).strip()
            current_company = m2.group(2).strip()

        company_code_list.append(current_company_code)
        company_list.append(current_company)

    ar_df["Company Code"] = company_code_list
    ar_df["Company"] = company_list

    ar_df["Company Code"] = ar_df["Company Code"].ffill()
    ar_df["Company"] = ar_df["Company"].ffill()

    # =====================================================
    # Remove company header rows and subtotal rows
    # =====================================================

    remove_pattern = r"^(SA\d+\s+.*|Total\s*-\s*SA\d+\s+.*)$"

    ar_df = ar_df[
        ~ar_df[customer_col].astype(str).str.match(
            remove_pattern,
            case=False,
            na=False
        )
    ]

    ar_df = ar_df[
        ~ar_df[customer_col].astype(str).str.startswith(
            "Total",
            na=False
        )
    ]

    ar_df = ar_df.reset_index(drop=True)

    ar_df = ar_df.dropna(
        subset=["Company", "Company Code"]
    )

    ar_df.drop(
        columns=[customer_col],
        inplace=True,
        errors="ignore"
    )
    # =====================================================
    # Payment Sheet
    # =====================================================

    payment_df = ar_df.copy()

    if "Transaction Type" in payment_df.columns:

        payment_df = payment_df[
            payment_df["Transaction Type"]
            .astype(str)
            .str.strip()
            .str.upper()
            .eq("PAYMENT")
        ].copy()

    else:
        payment_df = pd.DataFrame()

    if not payment_df.empty:

        payment_df = payment_df.rename(
            columns={
                "Company Code": "Company code",
                "Transaction Type": "Type"
            }
        )

        payment_columns = [
            "Company code",
            "Company",
            "Type",
            "Document Number",
            "Open Balance"
        ]

        payment_df = payment_df[
            [
                c
                for c in payment_columns
                if c in payment_df.columns
            ]
        ]

        payment_df["Document Number"] = (
            payment_df["Document Number"]
            .astype(str)
            .str.strip()
        )

        payment_df = payment_df.sort_values(
            by=["Company", "Document Number"],
            ascending=True
        ).reset_index(drop=True)
    # =====================================================
    # Keep only SI invoices
    # =====================================================

    if "Document Number" not in ar_df.columns:
        raise ValueError(
            'AR Aging file is missing required column: "Document Number"'
        )

    ar_df = ar_df[
        ar_df["Document Number"]
        .astype(str)
        .str.startswith("SI", na=False)
    ].copy()

    # =====================================================
    # Move Company Code and Company to first columns
    # =====================================================

    company_code = ar_df.pop("Company Code")
    company = ar_df.pop("Company")

    ar_df.insert(0, "Company Code", company_code)
    ar_df.insert(1, "Company", company)

    # =====================================================
    # 2. BKAV Invoice
    # =====================================================
    bkav_df = _read_excel(
        bkav_file,
        sheet_name="Hóa đơn",
        dtype={"SoHoaDon": str}
    )

    required_bkav_cols = [
        "NgayThangNamHD",
        "DonViTinh",
        "SoLuong",
        "GhiChu",
        "SoHoaDon"
    ]

    missing = [
        c for c in required_bkav_cols
        if c not in bkav_df.columns
    ]

    if missing:
        raise ValueError(
            "BKAV file is missing required column(s): "
            + ", ".join(missing)
        )

    # Convert invoice date
    bkav_df["NgayThangNamHD"] = pd.to_datetime(
        bkav_df["NgayThangNamHD"],
        dayfirst=True,
        errors="coerce"
    )

    # Convert quantity from tons to kilograms
    ton_mask = (
        bkav_df["DonViTinh"]
        .astype(str)
        .str.strip()
        .str.lower() == "tấn"
    )

    bkav_df.loc[ton_mask, "SoLuong"] = (
        bkav_df.loc[ton_mask, "SoLuong"] * 1000
    )

    # Expand BKAV rows according to SI invoice numbers
    expanded_rows = []

    for _, row in bkav_df.iterrows():

        text = str(row["GhiChu"]).strip()
        doc_numbers = []

        # Find all SI invoice numbers (SI + 7 digits)
        si_matches = re.findall(
            r"SI\d{7}",
            text,
            flags=re.IGNORECASE
        )

        doc_numbers.extend([x.upper() for x in si_matches])

        # Bill/IDCT can contain SI invoice or 5-digit ID
        bill_match = re.search(
            r"Bill/IDCT:\s*(SI\d{7}|\d{5})",
            text,
            flags=re.IGNORECASE
        )

        if bill_match:
            bill_doc = bill_match.group(1).upper()

            if bill_doc not in doc_numbers:
                doc_numbers.append(bill_doc)

        # If no SI number was found, try standalone 5-digit number
        if not doc_numbers:
            five_digit_match = re.search(
                r"\b\d{5}\b",
                text
            )

            if five_digit_match:
                doc_numbers.append(
                    five_digit_match.group(0)
                )

        # No document number found
        if not doc_numbers:
            new_row = row.copy()
            new_row["DocumentNumber"] = "NA"
            expanded_rows.append(new_row)

        else:
            # One BKAV row may contain multiple SI invoice numbers
            for doc in doc_numbers:
                new_row = row.copy()
                new_row["DocumentNumber"] = doc
                expanded_rows.append(new_row)

    bkav_df = pd.DataFrame(expanded_rows)

    # Remove empty / NA documents
    bkav_df = bkav_df[
        bkav_df["DocumentNumber"].notna()
    ]

    bkav_df = bkav_df[
        ~bkav_df["DocumentNumber"].isin(["NA", ""])
    ]

    # Keep only SI invoices
    bkav_df = bkav_df[
        bkav_df["DocumentNumber"]
        .astype(str)
        .str.upper()
        .str.startswith("SI", na=False)
    ]

    # =====================================================
    # 2.1 BKAV Invoice Number Mapping
    # SoHoaDon = BKAV invoice number
    # DocumentNumber = SI invoice number
    # =====================================================
    bkav_invoice_mapping = (
        bkav_df[["DocumentNumber", "SoHoaDon"]]
        .drop_duplicates(
            subset=["DocumentNumber"],
            keep="first"
        )
        .copy()
    )

    # Keep AR invoices that appear in BKAV
    ar_df = ar_df[
        ar_df["Document Number"].astype(str).isin(
            bkav_df["DocumentNumber"].astype(str)
        )
    ].copy()

    # =====================================================
    # 3. Invoices Live
    # =====================================================
    invoice_df = _read_excel(
        invoice_file,
        sheet_name="SalesInvoices"
    )

    if "SalesInvoiceNumber" not in invoice_df.columns:
        raise ValueError(
            'Invoices Live is missing required column: "SalesInvoiceNumber"'
        )

    matched_invoice = invoice_df[
        invoice_df["SalesInvoiceNumber"]
        .astype(str)
        .str.strip()
        .isin(
            ar_df["Document Number"]
            .astype(str)
            .str.strip()
        )
    ].copy()

    matched_invoice = matched_invoice.drop_duplicates(
        subset=["SalesInvoiceNumber"],
        keep="first"
    )

    # =====================================================
    # 3.1 Add BKAV Invoice Number (SoHoaDon)
    # =====================================================
    matched_invoice = matched_invoice.merge(
        bkav_invoice_mapping,
        left_on="SalesInvoiceNumber",
        right_on="DocumentNumber",
        how="left"
    )

    matched_invoice.drop(
        columns=["DocumentNumber"],
        inplace=True,
        errors="ignore"
    )

    # =====================================================
    # 3.1.1 Add Company Code + Company from AR
    # =====================================================
    ar_company_mapping = (
        ar_df[
            [
                "Document Number",
                "Company Code",
                "Company"
            ]
        ]
        .drop_duplicates(
            subset=["Document Number"]
        )
        .copy()
    )

    matched_invoice = matched_invoice.merge(
        ar_company_mapping,
        left_on="SalesInvoiceNumber",
        right_on="Document Number",
        how="left"
    )

    matched_invoice.drop(
        columns=["Document Number"],
        inplace=True,
        errors="ignore"
    )

    # =====================================================
    # 3.2 Fill Contract if blank
    # =====================================================
    def fill_contract(row):

        contract = row.get("Contract")

        if pd.isna(contract) or str(contract).strip() in ["", "(blank)"]:

            desc = str(row.get("ItemDescription", ""))

            match = re.search(
                r"to\s+SC:\s*(SC\d+)",
                desc,
                re.IGNORECASE
            )

            if match:
                return match.group(1)

        return contract

    if "Contract" not in matched_invoice.columns:
        raise ValueError(
            'Invoices Live is missing required column: "Contract"'
        )

    matched_invoice["Contract"] = matched_invoice.apply(
        fill_contract,
        axis=1
    )

    # =====================================================
    # 4. Positions & Contracts Live
    # =====================================================
    positions_live = _read_excel(
        position_file,
        sheet_name="Contracts"
    )

    if "ContractNumber" not in positions_live.columns:
        raise ValueError(
            'Positions & Contracts Live is missing required column: "ContractNumber"'
        )

    result = matched_invoice.merge(
        positions_live,
        left_on="Contract",
        right_on="ContractNumber",
        how="inner"
    )

    # =====================================================
    # 5. Payment Terms -> InvoiceDays -> DueDate
    # =====================================================
    if "PaymentTerms" not in result.columns:
        raise ValueError(
            'Merged result is missing required column: "PaymentTerms"'
        )

    if "InvoiceDate" not in result.columns:
        raise ValueError(
            'Merged result is missing required column: "InvoiceDate"'
        )

    def get_invoice_days(term):

        if pd.isna(term):
            return 0

        term = str(term).strip().upper()

        if " DINVD" in term:
            match = re.search(
                r"(\d+)\s*DINVD",
                term
            )

            if match:
                return int(match.group(1))

        return 0

    result["InvoiceDays"] = result["PaymentTerms"].apply(
        get_invoice_days
    )

    result["InvoiceDate"] = pd.to_datetime(
        result["InvoiceDate"],
        errors="coerce"
    )

    result["DueDate"] = (
        result["InvoiceDate"]
        + pd.to_timedelta(result["InvoiceDays"], unit="D")
    )

    # =====================================================
    # 6. Overdue Days
    # =====================================================
    today = pd.Timestamp.today().normalize()

    result["OverdueDays"] = (
        today - result["DueDate"]
    ).dt.days

    result["OverdueDays"] = (
        result["OverdueDays"]
        .fillna(0)
        .astype(int)
    )

    # =====================================================
    # 7. Aging Buckets
    # =====================================================
    result["Current"] = result["LineTotal"]

    result["Delay 1-5 days"] = result["LineTotal"].where(
        result["OverdueDays"].between(1, 5)
    )

    result["Delay 6-30 days"] = result["LineTotal"].where(
        result["OverdueDays"].between(6, 30)
    )

    result["Delay 31-60 days"] = result["LineTotal"].where(
        result["OverdueDays"].between(31, 60)
    )

    result["Delay 61-90 days"] = result["LineTotal"].where(
        result["OverdueDays"].between(61, 90)
    )

    result["Delay >90 days"] = result["LineTotal"].where(
        result["OverdueDays"] > 90
    )

    # =====================================================
    # 8. Output Columns
    # =====================================================
    output_columns = [
        "Company Code", #Company code
        "SoHoaDon",             # BKAV Invoice Number
        "SalesInvoiceNumber",   # SI Invoice Number
        "CompanyName",
        "Quantity",
        "UnitPrice",
        "LineTotal",
        "Contract",
        "CommodityType",
        "InvoiceDate",
        "DueDate",
        "OverdueDays",
        "Current",
        "Delay 1-5 days",
        "Delay 6-30 days",
        "Delay 31-60 days",
        "Delay 61-90 days",
        "Delay >90 days"
    ]

    result = result[
        [c for c in output_columns if c in result.columns]
    ]
    result["InvoiceDate"] = pd.to_datetime(
        result["InvoiceDate"]
    ).dt.strftime("%d/%m/%Y")
    
    result["DueDate"] = pd.to_datetime(
        result["DueDate"]
    ).dt.strftime("%d/%m/%Y")
    number_cols = [
        "Quantity",
        "UnitPrice",
        "LineTotal",
        "Current",
        "Delay 1-5 days",
        "Delay 6-30 days",
        "Delay 31-60 days",
        "Delay 61-90 days",
        "Delay >90 days"
    ]

    for col in number_cols:
        if col in result.columns:
            result[col] = pd.to_numeric(
                result[col],
                errors="coerce"
            )
    # =====================================================
    # 9. Sort by CompanyName
    # =====================================================
    if "CompanyName" in result.columns:

        result = result.sort_values(
            by="CompanyName",
            key=lambda x: x.astype(str).str.upper(),
            ascending=True
        ).reset_index(drop=True)
    # =====================================================
    # Remove duplicate invoices
    # =====================================================
    if "SalesInvoiceNumber" in result.columns:

        result = result.drop_duplicates(
            subset=["SalesInvoiceNumber"],
            keep="first"
        ).reset_index(drop=True)
    return result,payment_df
