import streamlit as st
import pandas as pd
import numpy as np
import re
from io import BytesIO

st.set_page_config(
    page_title="BKAV Processor",
    layout="wide"
)

st.title("BKAV Processor")
# Upload source files.
#
# BKAV:
#     Electronic invoice data.
#
# AR Aging:
#     Customer receivable balances.
#
# Payment Term:
#     Customer payment terms master.
bkav_file = st.file_uploader(
    "Upload BKAV File",
    type=["xlsx"]
)

ar_file = st.file_uploader(
    "Upload AR Aging File",
    type=["xlsx"]
)

pt_file = st.file_uploader(
    "Upload Payment Term File",
    type=["xlsx"]
)

# ==================================================
# PROCESS
# ==================================================
if st.button("Process"):

    if not all([bkav_file, ar_file, pt_file]):
        st.error("Please upload all 3 files.")
        st.stop()

    with st.spinner("Processing..."):

        # ==================================================
        # BKAV
        # ==================================================
        bkav_df = pd.read_excel(
            bkav_file,
            sheet_name="Hóa đơn"
        )

        bkav_df["NgayThangNamHD"] = pd.to_datetime(
            bkav_df["NgayThangNamHD"],
            dayfirst=True,
            errors="coerce"
        )

        mask_ton = (
            bkav_df["DonViTinh"]
            .astype(str)
            .str.lower()
            .str.strip()
            .eq("tấn")
        )

        bkav_df.loc[
            mask_ton,
            "SoLuong"
        ] = (
            bkav_df.loc[
                mask_ton,
                "SoLuong"
            ] * 1000
        )

        # commodity_list = [
        #     "Lúa mì",
        #     "Khô dầu đậu nành",
        #     "Bắp",
        #     "Khô dầu hướng dương",
        #     "Dầu cọ",
        #     "Bột gluten",
        #     "Dầu nành"
        # ]

        # pattern = "|".join(commodity_list)

        # bkav_df = bkav_df[
        #     bkav_df["TenHangHoaDichVu"]
        #     .astype(str)
        #     .str.contains(
        #         pattern,
        #         case=False,
        #         na=False
        #     )
        # ].copy()
        # ==================================================
        # EXPAND DOCUMENT NUMBER
        # ==================================================

        expanded_rows = []

        for _, row in bkav_df.iterrows():

            text = str(row["GhiChu"]).strip()

            doc_numbers = []

            # Lấy tất cả SIxxxxxxx

            si_matches = re.findall(
                r"SI\d{7}",
                text,
                flags=re.IGNORECASE
            )

            doc_numbers.extend(
                [x.upper() for x in si_matches]
            )

            # Lấy document nằm sau Bill/IDCT

            bill_match = re.search(
                r"Bill\/IDCT:\s*(SI\d{7}|\d{5})",
                text,
                flags=re.IGNORECASE
            )

            if bill_match:

                bill_doc = bill_match.group(1).upper()

                if bill_doc not in doc_numbers:

                    doc_numbers.append(
                        bill_doc
                    )

            # Nếu không có SI nào
            # thử tìm mã 5 số đứng riêng

            if len(doc_numbers) == 0:

                five_digit_match = re.fullmatch(
                    r"\d{5}",
                    text
                )

                if five_digit_match:

                    doc_numbers.append(
                        five_digit_match.group(0)
                    )

            # Tạo record mới

            for doc in doc_numbers:

                new_row = row.copy()

                new_row["DocumentNumber"] = doc

                expanded_rows.append(
                    new_row
                )

        bkav_df = pd.DataFrame(
            expanded_rows
        )

        # Xóa document number rỗng

        bkav_df = bkav_df[
            bkav_df["DocumentNumber"]
            .notna()
        ]

        # Remove duplicate

        bkav_df = bkav_df.drop_duplicates(
            subset=["DocumentNumber"]
        )




        # ==================================================
        # PAYMENT TERM
        # ==================================================
        pt_df = pd.read_excel(
            pt_file,
            sheet_name="Vietnam"
        )

        pt_df = pt_df[
            pt_df["Country/Region Code"]
            .eq("VN")
        ].copy()

        pt_df["Payment Day"] = (
            pt_df["Payment Terms Code"]
            .astype(str)
            .str.extract(
                r"(\d+)\s*DAYS",
                expand=False
            )
        )

        pt_df["Payment Day"] = pd.to_numeric(
            pt_df["Payment Day"],
            errors="coerce"
        )

        pt_lookup = (
            pt_df[
                ["Name", "Payment Day"]
            ]
            .drop_duplicates(
                subset=["Name"]
            )
        )

        # ==================================================
        # AR
        # ==================================================
        ar_df = pd.read_excel(
            ar_file,
            skiprows=6
        )

        customer_col = "Customer"

        matches = ar_df[
            ar_df[customer_col]
            .astype(str)
            .str.contains(
                "No Customer/Project",
                na=False
            )
        ]

        if matches.empty:
            st.error(
                "Cannot find 'No Customer/Project'"
            )
            st.stop()

        start_idx = matches.index[0]

        ar_df = ar_df.loc[
            start_idx + 1:
        ].copy()

        current_company = None
        companies = []

        for value in ar_df[customer_col] :
            text = str(value).strip()
            m1 = re.match(
                r"^Total\s*-\s*SA\d+\s+(.*)$",
                text,
                re.IGNORECASE
            )

            m2 = re.match(
                r"^SA\d+\s+(.*)$",
                text,
                re.IGNORECASE
            )

            if m1:
                current_company = m1.group(1)

            elif m2:
                current_company = m2.group(1)

            companies.append(current_company)

        ar_df["Company"] = companies
        ar_df["Company"] = ar_df["Company"].ffill()

        remove_pattern = (
            r"^(SA\d+\s+.*|"
            r"Total\s*-\s*SA\d+\s+.*)$"
        )

        ar_df = ar_df[
            ~ar_df[customer_col]
            .astype(str)
            .str.match(
                remove_pattern,
                case=False,
                na=False
            )
        ].copy()

        ar_df.drop(
            columns=["Customer"],
            errors="ignore",
            inplace=True
        )

        ar_df["Document Number"] = (
            ar_df["Document Number"]
            .astype(str)
            .str.strip()
        )

        ar_df["Date"] = pd.to_datetime(
            ar_df["Date"],
            errors="coerce"
        )
        # Xóa các dòng không xác định được Company

        ar_df = ar_df.dropna(
            subset=["Company"]
        )
        ar_lookup = (
            ar_df[
                [
                    "Document Number",
                    "Date",
                    "Company"
                ]
            ]
             .drop_duplicates(
             subset=["Document Number"]
            )
        )

        # ==================================================
        # MATCH AR -> BKAV
        # ==================================================
        result_df = ar_lookup.merge(
            bkav_df,
            left_on="Document Number",
            right_on="DocumentNumber",
            how="left",
            indicator=True
        )

        result_df["Description"] = ""

        not_found_mask = (
            result_df["_merge"]
            .eq("left_only")
        )

        result_df.loc[
            not_found_mask,
            "Description"
        ] = "Not in BKAV"

        bkav_columns = bkav_df.columns.tolist()

        for col in bkav_columns:

            if col != "DocumentNumber":

                result_df[col] = (
                    result_df[col]
                    .astype("object")
                )

                result_df.loc[
                    not_found_mask,
                    col
                ] = "NA"

        # ==================================================
        # PAYMENT TERM
        # ==================================================
        result_df = result_df.merge(
            pt_lookup,
            left_on="Company",
            right_on="Name",
            how="left"
        )

        result_df["Due Date"] = (
            "No date in Payment term"
        )

        payment_mask = (
            result_df["Payment Day"]
            .notna()
        )

        result_df.loc[
            payment_mask,
            "Due Date"
        ] = (
            result_df.loc[
                payment_mask,
                "Date"
            ]
            +
            pd.to_timedelta(
                result_df.loc[
                    payment_mask,
                    "Payment Day"
                ],
                unit="D"
            )
        ).dt.strftime("%Y-%m-%d")

        result_df.drop(
            columns=[
                "_merge"
            ],
            errors="ignore",
            inplace=True
        )

        # ==================================================
        # OUTPUT
        # ==================================================
        output = BytesIO()

        with pd.ExcelWriter(
            output,
            engine="openpyxl"
        ) as writer:

            result_df.to_excel(
                writer,
                index=False,
                sheet_name="Result"
            )

            ws = writer.sheets["Result"]

            ws.auto_filter.ref = ws.dimensions

        output.seek(0)

        st.success(
            "Process completed successfully."
        )

        st.dataframe(
            result_df.head(20),
            use_container_width=True
        )

        st.download_button(
            label="Download Result",
            data=output,
            file_name="BKAV_Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )