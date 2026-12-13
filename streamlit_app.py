
import io
import json
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------
# PAGE CONFIGURATION
# ---------------------------------------------------------
st.set_page_config(
    page_title="DataMatch | Universal Reconciliation",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
.stApp { background-color: #F7F9FC; color: #172B4D; }
.block-container { padding-top: 2rem; }
.main-title { color: #17365D; font-size: 34px; font-weight: 800; }
.subtitle { color: #64748B; font-size: 16px; margin-bottom: 8px; }
.section-title {
    color: #17365D; font-size: 20px; font-weight: 700;
    border-bottom: 2px solid #DCE7F5; padding-bottom: 8px;
    margin-top: 22px; margin-bottom: 12px;
}
.info-card {
    background: #FFFFFF; border: 1px solid #DCE7F5;
    border-radius: 10px; padding: 16px; margin: 10px 0;
}
div[data-testid="stMetric"] {
    background: #FFFFFF; border: 1px solid #DCE7F5;
    padding: 14px; border-radius: 10px;
}
</style>
""", unsafe_allow_html=True)

st.markdown(
    '<div class="main-title">📊 DataMatch</div>',
    unsafe_allow_html=True
)
st.markdown(
    '<div class="subtitle">Universal File Comparison & Reconciliation System</div>',
    unsafe_allow_html=True
)
st.markdown(
    '<div style="color:#1D5FA7;font-size:13px;font-weight:600;">'
    'DATA VALIDATION | FILE COMPARISON | EXCEPTION REPORTING</div>',
    unsafe_allow_html=True
)


# ---------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------
def read_uploaded_file(uploaded_file):
    name = uploaded_file.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)

    if name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file)

    raise ValueError("Unsupported file type. Upload CSV or Excel.")


def clean_dataframe(df):
    df = df.copy()
    df.columns = [str(column).strip() for column in df.columns]

    if len(df.columns) != len(set(df.columns)):
        raise ValueError(
            "A file contains duplicate column names. "
            "Rename duplicate columns and upload again."
        )

    return df


def values_are_equal(left, right):
    left_missing = pd.isna(left)
    right_missing = pd.isna(right)

    if left_missing and right_missing:
        return True

    if left_missing != right_missing:
        return False

    try:
        return bool(left == right)
    except (TypeError, ValueError):
        return str(left) == str(right)


def make_duplicate_report(df1, df2, key1, key2, name1, name2):
    duplicate_rows = []

    for df, key_column, source_name in [
        (df1, key1, name1),
        (df2, key2, name2)
    ]:
        normalized_key = df[key_column].astype("string").str.strip()

        duplicate_mask = normalized_key.duplicated(keep=False)
        duplicate_data = df.loc[duplicate_mask].copy()
        duplicate_keys = normalized_key.loc[duplicate_mask]

        if not duplicate_data.empty:
            counts = duplicate_keys.map(
                duplicate_keys.value_counts(dropna=False)
            )

            for position, (_, row) in enumerate(
                duplicate_data.iterrows()
            ):
                duplicate_rows.append({
                    "Source File": source_name,
                    "Matching Key": duplicate_keys.iloc[position],
                    "Occurrence Count": int(counts.iloc[position]),
                    "Review Status": "Needs Review",
                    "Record Data": json.dumps(
                        row.to_dict(), default=str
                    )
                })

    return pd.DataFrame(
        duplicate_rows,
        columns=[
            "Source File",
            "Matching Key",
            "Occurrence Count",
            "Review Status",
            "Record Data"
        ]
    )


def reconcile_files(df1, df2, key1, key2, name1, name2):
    left = df1.copy()
    right = df2.copy()

    left["_MATCH_KEY"] = (
        left[key1].astype("string").str.strip()
    )
    right["_MATCH_KEY"] = (
        right[key2].astype("string").str.strip()
    )

    # Exclude duplicate IDs from automatic matching.
    left_unique = left.drop_duplicates(
        "_MATCH_KEY", keep=False
    ).copy()

    right_unique = right.drop_duplicates(
        "_MATCH_KEY", keep=False
    ).copy()

    # Compare columns that have the same name in both files.
    common_columns = [
        column for column in df1.columns
        if column in df2.columns
        and column != key1
        and column != key2
    ]

    merged = left_unique.merge(
        right_unique,
        on="_MATCH_KEY",
        how="outer",
        suffixes=("_File1", "_File2"),
        indicator=True
    )

    statuses = []
    mismatch_lists = []
    mismatch_rows = []

    for _, row in merged.iterrows():

        if row["_merge"] == "left_only":
            statuses.append(f"Missing in {name2}")
            mismatch_lists.append("")
            continue

        if row["_merge"] == "right_only":
            statuses.append(f"Missing in {name1}")
            mismatch_lists.append("")
            continue

        mismatches = []

        for column in common_columns:
            left_value = row.get(f"{column}_File1")
            right_value = row.get(f"{column}_File2")

            if not values_are_equal(left_value, right_value):
                mismatches.append(column)

                mismatch_rows.append({
                    "Matching Key": row["_MATCH_KEY"],
                    "Column": column,
                    f"{name1} Value": left_value,
                    f"{name2} Value": right_value
                })

        mismatch_lists.append(", ".join(mismatches))

        statuses.append(
            "Mismatch" if mismatches else "Matched"
        )

    merged["Mismatched Columns"] = mismatch_lists
    merged["Status"] = statuses

    merged = merged.drop(
        columns=["_MATCH_KEY", "_merge"]
    )

    mismatch_report = pd.DataFrame(
        mismatch_rows,
        columns=[
            "Matching Key",
            "Column",
            f"{name1} Value",
            f"{name2} Value"
        ]
    )

    return merged, mismatch_report, common_columns


def create_summary(report, duplicate_report, name1, name2):
    counts = (
        report["Status"].value_counts()
        if not report.empty else {}
    )

    return pd.DataFrame([
        {
            "Metric": "Unique Records Compared",
            "Value": len(report)
        },
        {
            "Metric": "Matched",
            "Value": int(counts.get("Matched", 0))
        },
        {
            "Metric": "Mismatched",
            "Value": int(counts.get("Mismatch", 0))
        },
        {
            "Metric": f"Missing in {name2}",
            "Value": int(counts.get(f"Missing in {name2}", 0))
        },
        {
            "Metric": f"Missing in {name1}",
            "Value": int(counts.get(f"Missing in {name1}", 0))
        },
        {
            "Metric": "Duplicate Rows Requiring Review",
            "Value": len(duplicate_report)
        }
    ])


def create_excel_report(sheets):
    output = io.BytesIO()

    with pd.ExcelWriter(
        output, engine="openpyxl"
    ) as writer:

        for sheet_name, dataframe in sheets.items():
            dataframe.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False
            )

        header_fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )
        header_font = Font(
            color="FFFFFF",
            bold=True
        )
        exception_fill = PatternFill(
            fill_type="solid",
            fgColor="FCE4D6"
        )

        for worksheet in writer.book.worksheets:

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center"
                )

            for column_cells in worksheet.columns:

                max_length = max(
                    (
                        len(str(cell.value))
                        if cell.value is not None else 0
                    )
                    for cell in column_cells
                )

                letter = get_column_letter(
                    column_cells[0].column
                )

                worksheet.column_dimensions[
                    letter
                ].width = min(
                    max(max_length + 2, 12), 40
                )

            if worksheet.title == "Complete Report":

                headers = {
                    cell.value: cell.column
                    for cell in worksheet[1]
                }

                status_column = headers.get("Status")

                if status_column:
                    for row_number in range(
                        2, worksheet.max_row + 1
                    ):
                        status = worksheet.cell(
                            row=row_number,
                            column=status_column
                        ).value

                        if status != "Matched":
                            for cell in worksheet[row_number]:
                                cell.fill = exception_fill

    output.seek(0)
    return output.getvalue()


# ---------------------------------------------------------
# FILE UPLOAD
# ---------------------------------------------------------
st.markdown(
    '<div class="section-title">1. Upload Any Two Files</div>',
    unsafe_allow_html=True
)

col1, col2 = st.columns(2)

with col1:
    file1 = st.file_uploader(
        "First file",
        type=["xlsx", "xls", "csv"],
        key="file1"
    )

with col2:
    file2 = st.file_uploader(
        "Second file",
        type=["xlsx", "xls", "csv"],
        key="file2"
    )


# ---------------------------------------------------------
# PREVIEW AND MATCHING COLUMN SELECTION
# ---------------------------------------------------------
if file1 is not None and file2 is not None:

    try:
        df1 = clean_dataframe(
            read_uploaded_file(file1)
        )
        df2 = clean_dataframe(
            read_uploaded_file(file2)
        )

        name1 = file1.name.rsplit(".", 1)[0]
        name2 = file2.name.rsplit(".", 1)[0]

        st.success("Both files loaded successfully.")

        st.markdown(
            '<div class="section-title">2. File Preview</div>',
            unsafe_allow_html=True
        )

        preview1, preview2 = st.columns(2)

        with preview1:
            st.markdown(f"**{file1.name}**")
            st.dataframe(
                df1.head(10),
                use_container_width=True,
                hide_index=True
            )

        with preview2:
            st.markdown(f"**{file2.name}**")
            st.dataframe(
                df2.head(10),
                use_container_width=True,
                hide_index=True
            )

        if len(df1.columns) == 0 or len(df2.columns) == 0:
            st.error(
                "Both files must contain at least one column."
            )
            st.stop()

        st.markdown(
            '<div class="section-title">3. Select Matching Columns</div>',
            unsafe_allow_html=True
        )

        key_col1, key_col2 = st.columns(2)

        with key_col1:
            selected_key1 = st.selectbox(
                f"Matching column in {file1.name}",
                options=list(df1.columns),
                key="selected_key1"
            )

        with key_col2:
            selected_key2 = st.selectbox(
                f"Matching column in {file2.name}",
                options=list(df2.columns),
                key="selected_key2"
            )

        if st.button(
            "Compare Files",
            type="primary",
            use_container_width=True
        ):

            if (
                df1[selected_key1].isna().any()
                or df2[selected_key2].isna().any()
            ):
                st.error(
                    "The selected matching columns contain "
                    "blank values. Correct them before comparison."
                )
                st.stop()

            if (
                df1[selected_key1].astype("string").str.strip().eq("").any()
                or df2[selected_key2].astype("string").str.strip().eq("").any()
            ):
                st.error(
                    "The selected matching columns contain "
                    "empty values. Correct them before comparison."
                )
                st.stop()

            duplicate_report = make_duplicate_report(
                df1,
                df2,
                selected_key1,
                selected_key2,
                file1.name,
                file2.name
            )

            report, mismatch_report, common_columns = reconcile_files(
                df1,
                df2,
                selected_key1,
                selected_key2,
                file1.name,
                file2.name
            )

            exceptions_report = report[
                report["Status"] != "Matched"
            ].copy()

            summary = create_summary(
                report,
                duplicate_report,
                file1.name,
                file2.name
            )

            st.session_state["datamatch_results"] = {
                "report": report,
                "mismatch_report": mismatch_report,
                "exceptions_report": exceptions_report,
                "duplicate_report": duplicate_report,
                "summary": summary,
                "name1": file1.name,
                "name2": file2.name,
                "key1": selected_key1,
                "key2": selected_key2,
                "common_columns": common_columns
            }

        # -------------------------------------------------
        # DISPLAY CURRENT RESULTS
        # -------------------------------------------------
        results = st.session_state.get("datamatch_results")

        if results and (
            results["name1"] != file1.name
            or results["name2"] != file2.name
            or results["key1"] != selected_key1
            or results["key2"] != selected_key2
        ):
            results = None

        if results:

            report = results["report"]
            mismatch_report = results["mismatch_report"]
            exceptions_report = results["exceptions_report"]
            duplicate_report = results["duplicate_report"]
            summary = results["summary"]
            name1_result = results["name1"]
            name2_result = results["name2"]
            common_columns = results["common_columns"]

            st.markdown(
                '<div class="section-title">4. Comparison Settings</div>',
                unsafe_allow_html=True
            )

            st.write(
                "Columns compared:",
                ", ".join(common_columns)
                if common_columns
                else "No other common columns found; only matching keys were checked."
            )

            st.markdown(
                '<div class="section-title">5. Reconciliation Dashboard</div>',
                unsafe_allow_html=True
            )

            counts = (
                report["Status"].value_counts()
                if not report.empty else {}
            )

            metric_data = [
                ("Matched", int(counts.get("Matched", 0))),
                ("Mismatched", int(counts.get("Mismatch", 0))),
                (
                    f"Missing in {name2_result}",
                    int(counts.get(f"Missing in {name2_result}", 0))
                ),
                (
                    f"Missing in {name1_result}",
                    int(counts.get(f"Missing in {name1_result}", 0))
                ),
                ("Duplicate Rows", len(duplicate_report))
            ]

            metric_columns = st.columns(5)

            for metric_column, (label, value) in zip(
                metric_columns, metric_data
            ):
                metric_column.metric(label, value)

            if not report.empty:
                chart = (
                    report["Status"]
                    .value_counts()
                    .rename_axis("Status")
                    .to_frame("Records")
                )
                st.bar_chart(chart)

            st.markdown(
                '<div class="section-title">6. Complete Comparison Report</div>',
                unsafe_allow_html=True
            )

            st.dataframe(
                report,
                use_container_width=True,
                hide_index=True
            )

            st.markdown(
                '<div class="section-title">7. Detailed Mismatch Analysis</div>',
                unsafe_allow_html=True
            )

            if mismatch_report.empty:
                st.success("No mismatches found.")
            else:
                st.dataframe(
                    mismatch_report,
                    use_container_width=True,
                    hide_index=True
                )

            st.markdown(
                '<div class="section-title">8. Exceptions Report</div>',
                unsafe_allow_html=True
            )

            if exceptions_report.empty:
                st.success("No exceptions found.")
            else:
                st.dataframe(
                    exceptions_report,
                    use_container_width=True,
                    hide_index=True
                )

            st.markdown(
                '<div class="section-title">9. Duplicate Review</div>',
                unsafe_allow_html=True
            )

            if duplicate_report.empty:
                st.success("No duplicate records found.")
            else:
                st.warning(
                    "Duplicate records are excluded from matching "
                    "and require manual review. Uploaded source files "
                    "are not changed."
                )
                st.dataframe(
                    duplicate_report,
                    use_container_width=True,
                    hide_index=True
                )

            st.markdown(
                '<div class="section-title">10. Download Reconciliation Report</div>',
                unsafe_allow_html=True
            )

            excel_data = create_excel_report({
                "Summary": summary,
                "Complete Report": report,
                "Exceptions": exceptions_report,
                "Mismatch Details": mismatch_report,
                "Duplicate Review": duplicate_report
            })

            st.download_button(
                label="Download Excel Report",
                data=excel_data,
                file_name="DataMatch_Reconciliation_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as error:
        st.error(f"Unable to process the files: {error}")

else:
    st.info(
        "Upload both files to preview them and select the matching columns."
    )


# ---------------------------------------------------------
# FOOTER
# ---------------------------------------------------------
st.markdown("---")
st.caption(
    "DataMatch | Universal File Comparison & Reconciliation System"
)
