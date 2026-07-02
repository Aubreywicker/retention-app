
import io
import json
import re
import zipfile
from typing import Dict, Tuple

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.dataframe import dataframe_to_rows


DEFAULT_SETTINGS = {
    "output_month_label": "MAY 2026",
    "output_month_filename": "MAY_2026",
    "status_map": {
        "W": "WTH",
        "99": "LAPSED",
        "I": "INC",
        "N": "NTO",
        "D": "DCL",
        "CSA": "LAPSED",
    },
    "exclude_statuses": ["22", "21", "DLR", "ISS", "CAS", "RES", "REI", "A2", "45", "SUB", "DLX"],
    "delete_columns": ["ADDON SW", "WRT AGENTNAME", "LOOKUP_STATUS"],
    "date_columns": ["SUBMIT DATE", "ISSUE DATE", "PAID TO DATE"],
    "max_months_paid": None,
    "months_paid_decimals": 0,
    "include_clean_suffix": False,
}

COLUMN_RENAMES = {
    "SUB DATE": "SUBMIT DATE",
    "SUBMITDT": "SUBMIT DATE",
    "SUBMITDATE": "SUBMIT DATE",
    "ISS DATE": "ISSUE DATE",
    "ISSUEDATE": "ISSUE DATE",
    "PAID DATE": "PAID TO DATE",
    "PAIDTODATE": "PAID TO DATE",
    "PAIDTO DATE": "PAID TO DATE",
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


def init_settings():
    if "settings" not in st.session_state:
        st.session_state.settings = json.loads(json.dumps(DEFAULT_SETTINGS))


def parse_lines(text: str):
    return [x.strip().upper() for x in text.splitlines() if x.strip()]


def parse_status_map(text: str):
    mapping = {}
    for line in text.splitlines():
        line = line.strip()
        if not line or "=" not in line:
            continue
        left, right = line.split("=", 1)
        left = left.strip().upper()
        right = right.strip().upper()
        if left:
            mapping[left] = right
    return mapping


def status_map_to_text(mapping: Dict[str, str]):
    return "\n".join(f"{k}={v}" for k, v in mapping.items())


def normalize_columns(df):
    df = df.copy()
    df.columns = df.columns.astype(str).str.upper().str.strip()
    return df.rename(columns=COLUMN_RENAMES)


def smart_parse_dates_preserve(series: pd.Series) -> Tuple[pd.Series, pd.Series, int]:
    original = series.copy()
    parsed = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

    text = original.astype(str).str.strip()
    text = text.str.replace("\u00a0", " ", regex=False)
    text = text.str.replace(r"^\s*'", "", regex=True)
    text = text.replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "None": np.nan, "NaT": np.nan})

    parsed = parsed.fillna(pd.to_datetime(original, errors="coerce", format="mixed"))
    parsed = parsed.fillna(pd.to_datetime(text, errors="coerce", format="mixed"))

    numeric = pd.to_numeric(original, errors="coerce")
    serial_mask = numeric.notna() & numeric.between(20000, 60000) & parsed.isna()
    if serial_mask.any():
        parsed.loc[serial_mask] = pd.to_datetime(
            numeric.loc[serial_mask],
            unit="D",
            origin="1899-12-30",
            errors="coerce",
        )

    still_blank = parsed.isna() & text.notna()
    compact = still_blank & text.str.fullmatch(r"\d{8}", na=False)
    if compact.any():
        ymd = pd.to_datetime(text.loc[compact], errors="coerce", format="%Y%m%d")
        mdy = pd.to_datetime(text.loc[compact], errors="coerce", format="%m%d%Y")
        parsed.loc[compact] = ymd.fillna(mdy)

    original_nonblank = original.notna() & (original.astype(str).str.strip() != "")
    unparsed_count = int((original_nonblank & parsed.isna()).sum())

    visible_output = parsed.astype("object")
    unparsed_mask = original_nonblank & parsed.isna()
    visible_output.loc[unparsed_mask] = original.loc[unparsed_mask]
    return visible_output, parsed, unparsed_count


def find_lookup_columns(lookup):
    cols = list(lookup.columns)
    policy_col = next((c for c in cols if "POLICY" in c.replace(" ", "")), None)
    holder_col = next(
        (c for c in cols if "HOLDER" in c.replace(" ", "") or "INSURED" in c.replace(" ", "") or c == "NAME"),
        None,
    )
    status_col = next((c for c in cols if "STATUS" in c.replace(" ", "")), None)
    missing = []
    if not policy_col:
        missing.append("policy column")
    if not holder_col:
        missing.append("policyholder/name column")
    if not status_col:
        missing.append("status column")
    if missing:
        raise ValueError("Lookup CSV missing: " + ", ".join(missing))
    return policy_col, holder_col, status_col


def load_lookup(uploaded_csv):
    lookup = pd.read_csv(uploaded_csv)
    lookup.columns = lookup.columns.astype(str).str.upper().str.strip()
    policy_col, holder_col, status_col = find_lookup_columns(lookup)
    lookup = lookup.rename(
        columns={policy_col: "POLICY", holder_col: "POLICYHOLDER", status_col: "LOOKUP_STATUS"}
    )
    lookup = lookup[["POLICY", "POLICYHOLDER", "LOOKUP_STATUS"]].copy()
    lookup["POLICY"] = lookup["POLICY"].astype(str).str.strip()
    lookup["LOOKUP_STATUS"] = lookup["LOOKUP_STATUS"].astype(str).str.strip()
    return lookup


def clean_agent_name(filename):
    name = filename.rsplit(".", 1)[0]
    name = re.sub(r"\s*\(\d+\)$", "", name)
    name = re.sub(r"\s+\d{2}-\d{2}-\d{4}$", "", name)
    return name.strip()


def output_filename(input_filename, settings):
    base = clean_agent_name(input_filename)
    suffix = "_CLEAN" if settings.get("include_clean_suffix") else ""
    return f"{base.replace(' ', '_')}_{settings['output_month_filename']}{suffix}.xlsx"


def order_columns(df):
    ordered = [c for c in STANDARD_COLUMN_ORDER if c in df.columns]
    remaining = [c for c in df.columns if c not in ordered]
    return df[ordered + remaining]


def to_excel_bytes(df, settings):
    date_columns = set(settings["date_columns"])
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
        if header in date_columns:
            for cell in ws[letter][1:]:
                cell.number_format = "mm/dd/yyyy"
        if header == "MONTHS PAID IN":
            for cell in ws[letter][1:]:
                cell.number_format = "0"
        ws.column_dimensions[letter].width = STANDARD_WIDTHS.get(header, 14)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def process_report(uploaded_report, lookup, settings):
    df = pd.read_excel(uploaded_report)
    original_rows = len(df)
    df = normalize_columns(df)

    date_columns = set(settings["date_columns"])
    delete_columns = set(x.upper() for x in settings["delete_columns"])
    exclude_statuses = set(x.upper() for x in settings["exclude_statuses"])
    status_map = {str(k).upper(): str(v).upper() for k, v in settings["status_map"].items()}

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
    df = df.drop(columns=[c for c in df.columns if c.upper() in delete_columns], errors="ignore")
    df["POLICY STATUS"] = df["POLICY STATUS"].replace(status_map)

    date_issues = {}
    parsed_dates_for_calc = {}
    for c in date_columns:
        if c in df.columns:
            visible, parsed, count = smart_parse_dates_preserve(df[c])
            df[c] = visible
            parsed_dates_for_calc[c] = parsed
            date_issues[c] = count

    if "SUBMIT PREMIUM" not in df.columns:
        df["SUBMIT PREMIUM"] = 0
    if "PAID 4TH MTH ISSUE" not in df.columns:
        df["PAID 4TH MTH ISSUE"] = 0

    df = df[
        df["POLICYHOLDER"].notna()
        & (df["POLICYHOLDER"].astype(str).str.strip() != "")
        & (df["SUBMIT PREMIUM"] != 0)
        & (df["PAID 4TH MTH ISSUE"] == 0)
        & (~df["POLICY STATUS"].isin(exclude_statuses))
    ].copy()

    before_dedupe = len(df)
    df = df.drop_duplicates(subset="POLICY", keep="first").copy()

    paid_parsed = parsed_dates_for_calc.get("PAID TO DATE", pd.Series(pd.NaT, index=df.index)).reindex(df.index)
    issue_parsed = parsed_dates_for_calc.get("ISSUE DATE", pd.Series(pd.NaT, index=df.index)).reindex(df.index)

    months = (paid_parsed - issue_parsed).dt.days / 30
    decimals = int(settings.get("months_paid_decimals", 0))
    max_months = settings.get("max_months_paid")

    def calc_months(x):
        if pd.isna(x):
            return 0
        value = round(float(x), decimals)
        if max_months is not None:
            value = min(value, float(max_months))
        return int(value) if decimals == 0 else value

    df["MONTHS PAID IN"] = months.apply(calc_months)
    df["REI/REO"] = df["MONTHS PAID IN"].apply(lambda x: "REI" if x > 0 else "REO")

    df = df.drop(columns=[c for c in df.columns if c.upper() in delete_columns], errors="ignore")
    df = order_columns(df)

    stats = {
        "original_rows": original_rows,
        "final_rows": len(df),
        "duplicates_removed": before_dedupe - len(df),
        "unparsed_submit_date": date_issues.get("SUBMIT DATE", 0),
        "unparsed_issue_date": date_issues.get("ISSUE DATE", 0),
        "unparsed_paid_to_date": date_issues.get("PAID TO DATE", 0),
    }
    return output_filename(uploaded_report.name, settings), to_excel_bytes(df, settings), stats


def make_zip(files: Dict[str, bytes]) -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for filename, content in files.items():
            z.writestr(filename, content)
    output.seek(0)
    return output.getvalue()


st.set_page_config(page_title="Retention Report Formatter", page_icon="📊", layout="wide")
init_settings()

st.title("Retention Report Formatter")
st.caption("Same team link. Editable settings. No Python needed for team members.")

settings_tab, format_tab = st.tabs(["Settings", "Format Reports"])

with settings_tab:
    st.subheader("Editable Settings")

    uploaded_settings = st.file_uploader("Optional: upload a saved settings JSON", type=["json"])
    if uploaded_settings is not None:
        try:
            st.session_state.settings = json.load(uploaded_settings)
            st.success("Settings loaded.")
        except Exception as e:
            st.error(f"Could not load settings: {e}")

    settings = st.session_state.settings

    col1, col2 = st.columns(2)
    with col1:
        settings["output_month_label"] = st.text_input("Output month label", value=settings.get("output_month_label", "MAY 2026"))
    with col2:
        settings["output_month_filename"] = st.text_input("Filename month tag", value=settings.get("output_month_filename", "MAY_2026"))

    settings["include_clean_suffix"] = st.checkbox("Add _CLEAN to output filenames", value=bool(settings.get("include_clean_suffix", False)))
    settings["months_paid_decimals"] = st.number_input("MONTHS PAID IN decimals", min_value=0, max_value=2, value=int(settings.get("months_paid_decimals", 0)), step=1)

    max_months_enabled = st.checkbox("Cap MONTHS PAID IN at a maximum value", value=settings.get("max_months_paid") is not None)
    if max_months_enabled:
        settings["max_months_paid"] = st.number_input("Maximum MONTHS PAID IN", min_value=1, max_value=60, value=int(settings.get("max_months_paid") or 7), step=1)
    else:
        settings["max_months_paid"] = None

    st.markdown("### Status Mapping")
    settings["status_map"] = parse_status_map(st.text_area("One mapping per line, example: CSA=LAPSED", value=status_map_to_text(settings["status_map"]), height=150))

    st.markdown("### Excluded Statuses")
    settings["exclude_statuses"] = parse_lines(st.text_area("One status per line. Rows with these POLICY STATUS values will be removed.", value="\n".join(settings["exclude_statuses"]), height=180))

    st.markdown("### Deleted Columns")
    settings["delete_columns"] = parse_lines(st.text_area("One column per line.", value="\n".join(settings["delete_columns"]), height=120))

    st.markdown("### Date Columns")
    settings["date_columns"] = parse_lines(st.text_area("Date columns to parse and format.", value="\n".join(settings["date_columns"]), height=100))

    st.session_state.settings = settings

    st.download_button("Download current settings JSON", data=json.dumps(settings, indent=2), file_name="retention_formatter_settings.json", mime="application/json")

    if st.button("Reset to default May 2026 settings"):
        st.session_state.settings = json.loads(json.dumps(DEFAULT_SETTINGS))
        st.rerun()

with format_tab:
    st.subheader("Format Retention Reports")

    with st.expander("Active settings preview", expanded=False):
        st.json(st.session_state.settings)

    lookup_file = st.file_uploader("Upload lookup CSV", type=["csv"], key="lookup")
    report_files = st.file_uploader("Upload retention report Excel files", type=["xlsx"], accept_multiple_files=True, key="reports")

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
                filename, content, stats = process_report(report, lookup_df, st.session_state.settings)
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
        st.dataframe(pd.DataFrame(rows), use_container_width=True)

        if outputs:
            st.success(f"Formatted {len(outputs)} report(s).")
            st.subheader("Individual downloads")
            for filename, content in outputs.items():
                st.download_button(label=f"Download {filename}", data=content, file_name=filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            if len(outputs) > 1:
                st.subheader("Batch download")
                st.download_button(label="Download all as ZIP", data=make_zip(outputs), file_name=f"Retention_{st.session_state.settings['output_month_filename']}_formatted_reports.zip", mime="application/zip")
