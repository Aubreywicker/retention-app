import io, math, re, zipfile
from typing import Dict, Tuple

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

OUTPUT_MONTH_TAG = "MAY 2026"

STATUS_MAP = {
    "W": "WTH",
    "99": "LAPSED",
    "I": "INC",
    "N": "NTO",
    "D": "DCL",
    "CSA": "LAPSED",
}

EXCLUDE_STATUSES = {"22", "21", "DLR", "ISS", "CAS", "RES", "REI", "A2", "45", "SUB", "DLX"}
DELETE_COLUMNS = {"ADDON SW", "WRT AGENTNAME", "LOOKUP_STATUS"}
DATE_COLUMNS = {"SUBMIT DATE", "ISSUE DATE", "PAID TO DATE"}

COLUMN_RENAMES = {
    "SUB DATE": "SUBMIT DATE",
    "SUBMITDT": "SUBMIT DATE",
    "ISS DATE": "ISSUE DATE",
    "PAID DATE": "PAID TO DATE",
    "PAIDTODATE": "PAID TO DATE",
    "POLICY STAT": "POLICY STATUS",
    "POLICY STAT.": "POLICY STATUS",
    "SUB PREM": "SUBMIT PREMIUM",
    "SUBMITPREM": "SUBMIT PREMIUM",
    "PAID 4TH MTH ISS": "PAID 4TH MTH ISSUE",
    "PAID4THMTHISSUE": "PAID 4TH MTH ISSUE",
}

STANDARD_COLUMN_ORDER = [
    "POLICY", "POLICYHOLDER", "SUBMIT DATE", "ISSUE DATE", "PAID TO DATE",
    "SUBMIT PREMIUM", "PAID 4TH MTH ISSUE", "POLICY STATUS",
    "MONTHS PAID IN", "REI/REO",
]

STANDARD_WIDTHS = {
    "POLICY": 15,
    "POLICYHOLDER": 28,
    "SUBMIT DATE": 13,
    "ISSUE DATE": 13,
    "PAID TO DATE": 13,
    "SUBMIT PREMIUM": 16,
    "PAID 4TH MTH ISSUE": 20,
    "POLICY STATUS": 15,
    "MONTHS PAID IN": 17,
    "REI/REO": 10,
}


def normalize_columns(df):
    df = df.copy()
    df.columns = df.columns.astype(str).str.upper().str.strip()
    return df.rename(columns=COLUMN_RENAMES)


def smart_parse_dates(series: pd.Series) -> Tuple[pd.Series, int]:
    original = series.copy()
    parsed = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

    # First pass: pandas handles true datetimes and many standard text dates.
    direct = pd.to_datetime(original, errors="coerce", format="mixed")
    parsed = parsed.fillna(direct)

    # Second pass: Excel serial dates, e.g. 45567.
    numeric = pd.to_numeric(original, errors="coerce")
    serial_mask = numeric.notna() & numeric.between(20000, 60000) & parsed.isna()
    if serial_mask.any():
        parsed.loc[serial_mask] = pd.to_datetime(
            numeric.loc[serial_mask], unit="D", origin="1899-12-30", errors="coerce"
        )

    # Third pass: clean text strings and try again.
    text = original.astype(str).str.strip()
    text = text.replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "None": np.nan, "NaT": np.nan})
    text = text.str.replace("\u00a0", " ", regex=False)
    text = text.str.replace(r"^\s*'", "", regex=True)

    still_blank = parsed.isna() & text.notna()
    if still_blank.any():
        parsed.loc[still_blank] = pd.to_datetime(text.loc[still_blank], errors="coerce", format="mixed")

    # Fourth pass: compact dates like 20260501.
    still_blank = parsed.isna() & text.notna()
    ymd = still_blank & text.str.fullmatch(r"\d{8}", na=False)
    if ymd.any():
        parsed.loc[ymd] = pd.to_datetime(text.loc[ymd], errors="coerce", format="%Y%m%d")

    # Fifth pass: compact dates like 05012026.
    still_blank = parsed.isna() & text.notna()
    mdy = still_blank & text.str.fullmatch(r"\d{8}", na=False)
    if mdy.any():
        parsed.loc[mdy] = pd.to_datetime(text.loc[mdy], errors="coerce", format="%m%d%Y")

    original_nonblank = original.notna() & (original.astype(str).str.strip() != "")
    unparsed_count = int((original_nonblank & parsed.isna()).sum())
    return parsed, unparsed_count


def find_lookup_columns(lookup):
    cols = list(lookup.columns)
    policy_col = next((c for c in cols if "POLICY" in c.replace(" ", "")), None)
    holder_col = next((c for c in cols if "HOLDER" in c.replace(" ", "") or "INSURED" in c.replace(" ", "") or c == "NAME"), None)
    status_col = next((c for c in cols if "STATUS" in c.replace(" ", "")), None)
    missing = []
    if not policy_col: missing.append("policy column")
    if not holder_col: missing.append("policyholder/name column")
    if not status_col: missing.append("status column")
    if missing:
        raise ValueError("Lookup CSV missing: " + ", ".join(missing))
    return policy_col, holder_col, status_col


def load_lookup(uploaded_csv):
    lookup = pd.read_csv(uploaded_csv)
    lookup.columns = lookup.columns.astype(str).str.upper().str.strip()
    policy_col, holder_col, status_col = find_lookup_columns(lookup)
    lookup = lookup.rename(columns={policy_col: "POLICY", holder_col: "POLICYHOLDER", status_col: "LOOKUP_STATUS"})
    lookup = lookup[["POLICY", "POLICYHOLDER", "LOOKUP_STATUS"]].copy()
    lookup["POLICY"] = lookup["POLICY"].astype(str).str.strip()
    lookup["LOOKUP_STATUS"] = lookup["LOOKUP_STATUS"].astype(str).str.strip()
    return lookup


def clean_agent_name(filename):
    name = filename.rsplit(".", 1)[0]
    name = re.sub(r"\s*\(\d+\)$", "", name)
    name = re.sub(r"\s+\d{2}-\d{2}-\d{4}$", "", name)
    return name.strip()


def output_filename(input_filename):
    base = clean_agent_name(input_filename)
    return f"{base.replace(' ', '_')}_MAY_2026.xlsx"


def order_columns(df):
    ordered = [c for c in STANDARD_COLUMN_ORDER if c in df.columns]
    remaining = [c for c in df.columns if c not in ordered]
    return df[ordered + remaining]


def to_excel_bytes(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Retention"

    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    thin_gray = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    for col in ws.iter_cols(min_row=1, max_row=1):
        header = (col[0].value or "").strip().upper()
        letter = col[0].column_letter

        if header in DATE_COLUMNS:
            for cell in ws[letter][1:]:
                cell.number_format = "mm/dd/yyyy"

        if header == "MONTHS PAID IN":
            for cell in ws[letter][1:]:
                cell.number_format = "0"

        ws.column_dimensions[letter].width = STANDARD_WIDTHS.get(header, 14)

    ws.row_dimensions[1].height = 20

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def process_report(uploaded_report, lookup):
    df = pd.read_excel(uploaded_report)
    original_rows = len(df)
    df = normalize_columns(df)

    if "POLICY" not in df.columns:
        for c in df.columns:
            if "POLICY" in c.replace(" ", ""):
                df = df.rename(columns={c: "POLICY"})
                break

    required = ["POLICY", "PAID TO DATE", "ISSUE DATE"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"{uploaded_report.name}: missing columns: {', '.join(missing)}")

    df["POLICY"] = df["POLICY"].astype(str).str.strip()

    if "POLICYHOLDER" in df.columns:
        df = df.drop(columns=["POLICYHOLDER"])
    if "POLICY STATUS" in df.columns:
        df = df.drop(columns=["POLICY STATUS"])

    df = df.merge(lookup, on="POLICY", how="left")
    df["POLICY STATUS"] = df["LOOKUP_STATUS"].astype(str).str.strip()

    df = df.drop(columns=[c for c in df.columns if c.upper() in DELETE_COLUMNS], errors="ignore")
    df["POLICY STATUS"] = df["POLICY STATUS"].replace(STATUS_MAP)

    date_issues = {}
    for c in DATE_COLUMNS:
        if c in df.columns:
            df[c], date_issues[c] = smart_parse_dates(df[c])

    if "SUBMIT PREMIUM" not in df.columns:
        df["SUBMIT PREMIUM"] = 0
    if "PAID 4TH MTH ISSUE" not in df.columns:
        df["PAID 4TH MTH ISSUE"] = 0

    df = df[
        df["POLICYHOLDER"].notna()
        & (df["POLICYHOLDER"].astype(str).str.strip() != "")
        & (df["SUBMIT PREMIUM"] != 0)
        & (df["PAID 4TH MTH ISSUE"] == 0)
        & (~df["POLICY STATUS"].isin(EXCLUDE_STATUSES))
    ].copy()

    before_dedupe = len(df)
    df = df.drop_duplicates(subset="POLICY", keep="first").copy()

    months = (df["PAID TO DATE"] - df["ISSUE DATE"]).dt.days / 30
    df["MONTHS PAID IN"] = months.apply(lambda x: int(round(x, 0)) if pd.notna(x) else 0)
    df["REI/REO"] = df["MONTHS PAID IN"].apply(lambda x: "REI" if x > 0 else "REO")

    df = df.drop(columns=[c for c in df.columns if c.upper() in DELETE_COLUMNS], errors="ignore")
    df = order_columns(df)

    for c in DATE_COLUMNS:
        if c in df.columns:
            df[c] = df[c].dt.to_pydatetime()

    stats = {
        "original_rows": original_rows,
        "final_rows": len(df),
        "duplicates_removed": before_dedupe - len(df),
        "unparsed_submit_date": date_issues.get("SUBMIT DATE", 0),
        "unparsed_issue_date": date_issues.get("ISSUE DATE", 0),
        "unparsed_paid_to_date": date_issues.get("PAID TO DATE", 0),
    }
    return output_filename(uploaded_report.name), to_excel_bytes(df), stats


def make_zip(files: Dict[str, bytes]) -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for filename, content in files.items():
            z.writestr(filename, content)
    output.seek(0)
    return output.getvalue()


st.set_page_config(page_title="Retention Report Formatter", page_icon="📊", layout="wide")
st.title("Retention Report Formatter — MAY 2026 Rules")
st.caption("Includes improved date handling for text dates, mixed formats, and Excel serial dates.")

with st.expander("Locked MAY 2026 rules", expanded=True):
    st.markdown("""
1. Apply standard retention report format: columns, order, widths, filters, freeze panes.
2. Use lookup CSV on `POLICY` to populate `POLICYHOLDER` and `POLICY STATUS`.
3. Delete `Addon SW` and `Wrt AgentName`.
4. Normalize `W → WTH`, `99 → LAPSED`, `I → INC`, `N → NTO`, `D → DCL`, and `CSA → LAPSED`.
5. Delete rows where policyholder is blank, submit premium is 0, paid 4th month issue is not 0, or status is excluded.
6. Delete duplicate policy numbers, keeping first occurrence.
7. Keep all dates in Short Date format.
8. Add `MONTHS PAID IN` and `REI/REO`.
9. Output files as `AGENT_NAME_MAY_2026.xlsx`.
""")

lookup_file = st.file_uploader("Upload lookup CSV", type=["csv"])
report_files = st.file_uploader("Upload retention report Excel files", type=["xlsx"], accept_multiple_files=True)

if st.button("Format reports", type="primary"):
    if lookup_file is None:
        st.error("Please upload the lookup CSV first.")
        st.stop()
    if not report_files:
        st.error("Please upload at least one retention report.")
        st.stop()

    try:
        lookup_df = load_lookup(lookup_file)
    except Exception as e:
        st.error(f"Lookup CSV error: {e}")
        st.stop()

    outputs = {}
    rows = []
    progress = st.progress(0)

    for i, report in enumerate(report_files, start=1):
        try:
            filename, content, stats = process_report(report, lookup_df)
            outputs[filename] = content
            rows.append({
                "Input file": report.name,
                "Output file": filename,
                "Original rows": stats["original_rows"],
                "Final rows": stats["final_rows"],
                "Duplicates removed": stats["duplicates_removed"],
                "Unparsed SUBMIT DATE": stats["unparsed_submit_date"],
                "Unparsed ISSUE DATE": stats["unparsed_issue_date"],
                "Unparsed PAID TO DATE": stats["unparsed_paid_to_date"],
                "Status": "Success",
            })
        except Exception as e:
            rows.append({
                "Input file": report.name,
                "Output file": "",
                "Original rows": "",
                "Final rows": "",
                "Duplicates removed": "",
                "Unparsed SUBMIT DATE": "",
                "Unparsed ISSUE DATE": "",
                "Unparsed PAID TO DATE": "",
                "Status": f"Error: {e}",
            })
        progress.progress(i / len(report_files))

    st.subheader("Results")
    results_df = pd.DataFrame(rows)
    st.dataframe(results_df, use_container_width=True)

    if not results_df.empty:
        issue_cols = ["Unparsed SUBMIT DATE", "Unparsed ISSUE DATE", "Unparsed PAID TO DATE"]
        total_issues = 0
        for c in issue_cols:
            total_issues += pd.to_numeric(results_df[c], errors="coerce").fillna(0).sum()
        if total_issues > 0:
            st.warning("Some nonblank date values could not be parsed. Check the unparsed date counts above.")

    if outputs:
        st.success(f"Formatted {len(outputs)} report(s).")
        st.subheader("Individual downloads")
        for filename, content in outputs.items():
            st.download_button(
                label=f"Download {filename}",
                data=content,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        if len(outputs) > 1:
            st.subheader("Batch download")
            st.download_button(
                label="Download all as ZIP",
                data=make_zip(outputs),
                file_name="Retention_MAY_2026_formatted_reports.zip",
                mime="application/zip",
            )
