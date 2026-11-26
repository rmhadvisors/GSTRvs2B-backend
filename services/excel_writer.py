import datetime
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from services.normalizer import normalize_date

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
ALT_ROW_FILL = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CURRENCY_FIELDS_HINTS = [
    "value", "amount", "gst", "cgst", "sgst", "igst", "cess", "gross",
    "taxable", "difference", "total", "tax",
]
DATE_FIELDS_HINTS = ["date"]


def _looks_like_currency(col_name: str) -> bool:
    lower = col_name.lower()
    if "rate" in lower or "payer" in lower:
        return False
    return any(h in lower for h in CURRENCY_FIELDS_HINTS)


def _looks_like_date(col_name: str) -> bool:
    lower = col_name.lower()
    return any(h in lower for h in DATE_FIELDS_HINTS)


# Misspellings common in the accountant's working files (headers and REMARK
# values), corrected when the uploaded 2B / TALLY data is copied into the output.
SPELLING_FIXES = {
    "PARTACLUR": "PARTICULARS",
    "PARTACULAR": "PARTICULAR",
    "PARTACULARS": "PARTICULARS",
    "TAXEBLE": "TAXABLE",
    "MACTH": "MATCH",
    "MACTHED": "MATCHED",
    "MISMACTH": "MISMATCH",
    "INELIGBLE": "INELIGIBLE",
}
_SPELLING_RE = re.compile(r"\b(" + "|".join(SPELLING_FIXES) + r")\b", re.IGNORECASE)


def _fix_spelling(value):
    if not isinstance(value, str):
        return value

    def repl(m):
        fixed = SPELLING_FIXES[m.group(0).upper()]
        word = m.group(0)
        if word.isupper():
            return fixed
        if word.istitle():
            return fixed.title()
        return fixed.lower()

    # "AMT  MISS MACTH" -> "AMT MISMATCH"
    value = re.sub(r"\bMISS\s+MACTH\b", "MISMATCH", value, flags=re.IGNORECASE)
    return _SPELLING_RE.sub(repl, value)


def _fix_spelling_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.rename(columns=_fix_spelling)
    for col in df.columns[df.dtypes == object]:
        df[col] = df[col].map(_fix_spelling)
    return df


def _write_dataframe_sheet(ws: Worksheet, df: pd.DataFrame, title: str):
    ws.title = title[:31]

    if df is None or df.empty:
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        ws["A2"] = "No records found in this category."
        ws["A2"].font = Font(italic=True, color="808080")
        return

    columns = list(df.columns)

    # Header row
    for col_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    # Data rows
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        is_alt_row = (row_idx % 2 == 0)
        for col_idx, (col_name, value) in enumerate(zip(columns, row), start=1):
            # Parse currency and dates if they are in string format to display nicely
            if pd.notna(value):
                if _looks_like_date(col_name):
                    if not isinstance(value, (datetime.date, datetime.datetime, pd.Timestamp)):
                        try:
                            # Same parser as the engine: ISO year-first, dd/mm/yyyy day-first
                            parsed_date = normalize_date(value)
                            if pd.notna(parsed_date):
                                value = parsed_date.to_pydatetime()
                        except Exception:
                            pass
                elif _looks_like_currency(col_name):
                    if not isinstance(value, (int, float)):
                        try:
                            # clean string (strip currency symbols and commas)
                            cleaned_val = str(value).replace("₹", "").replace(",", "").strip()
                            value = float(cleaned_val)
                        except Exception:
                            pass

            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = BORDER
            if is_alt_row:
                cell.fill = ALT_ROW_FILL

            if _looks_like_date(col_name) and pd.notna(value) and isinstance(value, (datetime.date, datetime.datetime, pd.Timestamp)):
                cell.number_format = "dd-mmm-yyyy"
            elif _looks_like_currency(col_name) and pd.notna(value) and isinstance(value, (int, float)):
                cell.number_format = "#,##0.00"

    # Column widths
    for col_idx, col_name in enumerate(columns, start=1):
        max_len = max(
            [len(str(col_name))] + [len(str(v)) for v in df[col_name].astype(str).tolist()[:200]]
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 45)

    # Freeze header + autofilter
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(df) + 1}"


# Layout shared by MERGED / NOT IN BOOKS / NOT IN 2B / AMT MISMATCH, following
# the accountant's working file (TAXABLE..SGST in F..I so formulas line up).
STANDARD_COLUMNS = [
    "month", "DATE", "PARTICULARS", "INVOICE NO.", "GSTIN", "TAXABLE AMT",
    "IGST", "CGST", "SGST", "RATE", "SOURCE", "REMARK", "CESS", "NOTE",
]
AMOUNT_COLUMNS = ["TAXABLE AMT", "IGST", "CGST", "SGST", "CESS"]

REMARK_BY_STATUS = {
    "MATCHED": "MATCHED",
    "MISMATCH_PROBABLE": "AMT MISMATCH",
    "NOT_IN_BOOKS": "NOT IN BOOKS",
    "NOT_IN_GSTR2B": "NOT IN 2B",
    "OUT_OF_PERIOD": "LAST YEAR BILL",
    "INELIGIBLE": "INELIGIBLE",
}


def standard_rows(df: pd.DataFrame, source: str, sign: int = 1) -> pd.DataFrame:
    """
    Convert prepared engine rows (with final `status`) into the standard
    layout. `sign=-1` negates amounts, so in MERGED a matched Books row and
    its 2B row net to zero under a filter.
    """
    if df is None or df.empty:
        return pd.DataFrame(columns=STANDARD_COLUMNS)

    dates = pd.to_datetime(df["invoice_date"], errors="coerce")
    tax = df["igst"] + df["cgst"] + df["sgst"]
    remark = df["status"].map(REMARK_BY_STATUS).fillna(df["status"])
    if "gstin_mismatch" in df.columns:
        # Only the label changes; the row stays in its NOT IN 2B / NOT IN BOOKS bucket
        flagged = df["gstin_mismatch"].fillna("") != ""
        remark = remark.where(~flagged, df["gstin_mismatch"])
    out = pd.DataFrame({
        "month": dates.dt.strftime("%b,%y"),
        "DATE": dates,
        "PARTICULARS": df["party_name"],
        "INVOICE NO.": df["invoice_number"],
        "GSTIN": df["gstin"],
        "TAXABLE AMT": sign * df["taxable_value"],
        "IGST": sign * df["igst"],
        "CGST": sign * df["cgst"],
        "SGST": sign * df["sgst"],
        "RATE": (tax / df["taxable_value"].where(df["taxable_value"] != 0)).round(4).fillna(0),
        "SOURCE": source,
        "REMARK": remark,
        "CESS": sign * df["cess"],
        "NOTE": df["note"].fillna(""),
    })
    return out


def _write_standard_sheet(ws: Worksheet, df: pd.DataFrame, title: str):
    """
    Row 1: title. Row 2: SUBTOTAL per amount column (follows filters, like
    the manual working file). Row 3: header. Data from row 4.
    """
    ws.title = title[:31]
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=13)

    header_row, first = 3, 4
    last = max(first, first + len(df) - 1)

    for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        if col_name in AMOUNT_COLUMNS:
            letter = get_column_letter(col_idx)
            total = ws.cell(row=2, column=col_idx, value=f"=SUBTOTAL(9,{letter}{first}:{letter}{last})")
            total.font = Font(bold=True)
            total.number_format = "#,##0.00"

    for row_idx, row in enumerate(df.itertuples(index=False), start=first):
        for col_idx, (col_name, value) in enumerate(zip(STANDARD_COLUMNS, row), start=1):
            if isinstance(value, pd.Timestamp):
                value = value.to_pydatetime() if pd.notna(value) else None
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = BORDER
            if row_idx % 2 == 1:
                cell.fill = ALT_ROW_FILL
            if col_name == "DATE":
                cell.number_format = "dd-mm-yyyy"
            elif col_name in AMOUNT_COLUMNS:
                cell.number_format = "#,##0.00"

    widths = {"month": 9, "DATE": 12, "PARTICULARS": 34, "INVOICE NO.": 22, "GSTIN": 18,
              "RATE": 8, "SOURCE": 14, "REMARK": 30, "NOTE": 55}
    for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(col_name, 14)

    ws.freeze_panes = f"A{first}"
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(STANDARD_COLUMNS))}{last}"


def _amount_mismatch_rows(books_rows: pd.DataFrame, gstr_rows: pd.DataFrame) -> pd.DataFrame:
    """Each mismatched pair as two adjacent lines: Books (+) then 2B (-)."""
    b = books_rows[books_rows["status"] == "MISMATCH_PROBABLE"]
    g = gstr_rows[gstr_rows["status"] == "MISMATCH_PROBABLE"]
    parts = []
    for pair_id in sorted(b["pair_id"].unique()):
        parts.append(standard_rows(b[b["pair_id"] == pair_id], "AS PER BOOKS"))
        parts.append(standard_rows(g[g["pair_id"] == pair_id], "AS PER 2B", sign=-1))
    return pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(columns=STANDARD_COLUMNS)


def _write_summary_sheet(ws: Worksheet, summary: dict, title: str):
    ws.title = title[:31]

    # Show grid lines
    ws.views.sheetView[0].showGridLines = True

    # Column widths
    ws.column_dimensions["A"].width = 2.71
    ws.column_dimensions["B"].width = 40.71
    ws.column_dimensions["C"].width = 20.71
    ws.column_dimensions["D"].width = 35.71

    # Row Heights
    ws.row_dimensions[2].height = 35
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[6].height = 20
    ws.row_dimensions[7].height = 20
    ws.row_dimensions[8].height = 20
    ws.row_dimensions[9].height = 20
    ws.row_dimensions[11].height = 22
    ws.row_dimensions[13].height = 20
    for r in range(14, 20):
        ws.row_dimensions[r].height = 20

    # Fonts
    font_calibri_16_bold = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    font_calibri_12_bold = Font(name="Calibri", size=12, bold=True, color="1E3A8A")
    font_calibri_11_bold_dark = Font(name="Calibri", size=11, bold=True, color="334155")
    font_calibri_11_bold_black = Font(name="Calibri", size=11, bold=True, color="000000")
    font_calibri_11_bold_white = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_calibri_11_bold_green = Font(name="Calibri", size=11, bold=True, color="16A34A")
    font_calibri_10_reg_grey = Font(name="Calibri", size=10, bold=False, color="64748B")
    font_calibri_10_reg_black = Font(name="Calibri", size=10, bold=False, color="000000")
    font_calibri_9_reg_grey = Font(name="Calibri", size=9, bold=False, color="94A3B8")
    font_calibri_9_reg_footer = Font(name="Calibri", size=9, bold=False, color="64748B")

    # Fills
    fill_dark_blue = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_light_blue = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    fill_very_light_grey = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_light_grey_blue = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_light_green = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_slate = PatternFill(start_color="475569", end_color="475569", fill_type="solid")

    # Borders
    thin_side = Side(style="thin", color="D9D9D9")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Alignments
    align_center_center = Alignment(horizontal="center", vertical="center")
    align_left_center = Alignment(horizontal="left", vertical="center")
    align_right_center = Alignment(horizontal="right", vertical="center")

    # Helper function to write merged styled rows
    def write_merged_row(row_idx, val, font, fill, align, border):
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=4)
        for c in range(2, 5):
            cell = ws.cell(row=row_idx, column=c)
            if c == 2:
                cell.value = val
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if align:
                cell.alignment = align
            if border:
                cell.border = border

    # Row 2: Title Block
    period = summary.get("Period", "ALL PERIODS")
    write_merged_row(2, f"GST RECONCILIATION REPORT - {period}", font_calibri_16_bold, fill_dark_blue, align_center_center, thin_border)

    # Row 4: Financial Summary Header
    write_merged_row(4, "FINANCIAL SUMMARY (Including Cess)", font_calibri_12_bold, fill_light_blue, align_left_center, thin_border)

    # Row 6: Total Tax (GSTR-2B)
    cell_b6 = ws.cell(row=6, column=2, value="Total Tax (GSTR-2B)")
    cell_b6.font = font_calibri_11_bold_dark
    cell_b6.fill = fill_very_light_grey
    cell_b6.alignment = align_left_center
    cell_b6.border = thin_border

    cell_c6 = ws.cell(row=6, column=3, value=summary.get("Total GST (GSTR)", 0.0))
    cell_c6.font = font_calibri_11_bold_black
    cell_c6.fill = fill_very_light_grey
    cell_c6.alignment = align_right_center
    cell_c6.border = thin_border
    cell_c6.number_format = '"₹"#,##0.00'

    cell_d6 = ws.cell(row=6, column=4, value="Gross Total from GSTR-2B")
    cell_d6.font = font_calibri_9_reg_grey
    cell_d6.alignment = align_left_center
    cell_d6.border = thin_border

    # Row 7: Of which Credit Notes
    cell_b7 = ws.cell(row=7, column=2, value="Of which Credit Notes")
    cell_b7.font = font_calibri_10_reg_grey
    cell_b7.fill = fill_white
    cell_b7.alignment = align_left_center
    cell_b7.border = thin_border

    cell_c7 = ws.cell(row=7, column=3, value=summary.get("Credit Notes (GSTR)", 0.0))
    cell_c7.font = font_calibri_10_reg_grey
    cell_c7.fill = fill_white
    cell_c7.alignment = align_right_center
    cell_c7.border = thin_border
    cell_c7.number_format = '"₹"#,##0.00'

    cell_d7 = ws.cell(row=7, column=4, value="Not in above total (see CR DR sheet)")
    cell_d7.font = font_calibri_9_reg_grey
    cell_d7.alignment = align_left_center
    cell_d7.border = thin_border

    # Row 8: Total Tax (Books)
    cell_b8 = ws.cell(row=8, column=2, value="Total Tax (Books)")
    cell_b8.font = font_calibri_11_bold_dark
    cell_b8.fill = fill_very_light_grey
    cell_b8.alignment = align_left_center
    cell_b8.border = thin_border

    cell_c8 = ws.cell(row=8, column=3, value=summary.get("Total GST (Books)", 0.0))
    cell_c8.font = font_calibri_11_bold_black
    cell_c8.fill = fill_very_light_grey
    cell_c8.alignment = align_right_center
    cell_c8.border = thin_border
    cell_c8.number_format = '"₹"#,##0.00'

    cell_d8 = ws.cell(row=8, column=4, value="Gross Total from Ledger")
    cell_d8.font = font_calibri_9_reg_grey
    cell_d8.alignment = align_left_center
    cell_d8.border = thin_border

    # Row 9: Tax Difference (2B - Books)
    cell_b9 = ws.cell(row=9, column=2, value="Tax Difference (2B - Books)")
    cell_b9.font = font_calibri_11_bold_dark
    cell_b9.fill = fill_light_grey_blue
    cell_b9.alignment = align_left_center
    cell_b9.border = thin_border

    cell_c9 = ws.cell(row=9, column=3, value=summary.get("GST Difference", 0.0))
    cell_c9.font = font_calibri_11_bold_green
    cell_c9.fill = fill_light_green
    cell_c9.alignment = align_right_center
    cell_c9.border = thin_border
    cell_c9.number_format = '"₹"#,##0.00'

    cell_d9 = ws.cell(row=9, column=4, value="Positive = Excess in 2B")
    cell_d9.font = font_calibri_9_reg_grey
    cell_d9.alignment = align_left_center
    cell_d9.border = thin_border

    # Row 11: Reconciliation Statistics Header
    write_merged_row(11, "RECONCILIATION STATISTICS", font_calibri_12_bold, fill_light_blue, align_left_center, thin_border)

    # Row 13: Table Headers
    cols = [
        ("Category", align_center_center),
        ("Count", align_center_center),
        ("Recommended Action", align_center_center)
    ]
    for idx, (header_title, align) in enumerate(cols, start=2):
        cell = ws.cell(row=13, column=idx, value=header_title)
        cell.font = font_calibri_11_bold_white
        cell.fill = fill_slate
        cell.alignment = align
        cell.border = thin_border

    # Row 14-18: Statistics Data
    stats_data = [
        ("Matched", summary.get("Matched Count", 0), "No Action Required"),
        ("Mismatch / Probable", summary.get("Mismatch Probable Count", 0), "Verify Values & GSTIN"),
        ("Invoice Number Mismatch", summary.get("Invoice Mismatch Count", 0), "Correct Invoice Numbers"),
        ("Missing in Books (Only in 2B)", summary.get("Unreconciled (GSTR only)", 0), "Record Missing Invoices"),
        ("Missing in Portal (Only in Books)", summary.get("Unreconciled (Books only)", 0), "Follow Up with Supplier")
    ]

    for offset, (category, count, action) in enumerate(stats_data):
        r = 14 + offset
        
        cell_cat = ws.cell(row=r, column=2, value=category)
        cell_cat.font = font_calibri_10_reg_black
        cell_cat.alignment = align_left_center
        cell_cat.border = thin_border

        cell_cnt = ws.cell(row=r, column=3, value=count)
        cell_cnt.font = font_calibri_10_reg_black
        cell_cnt.alignment = align_center_center
        cell_cnt.border = thin_border

        cell_act = ws.cell(row=r, column=4, value=action)
        cell_act.font = font_calibri_10_reg_black
        cell_act.alignment = align_left_center
        cell_act.border = thin_border

    # Row 19: Footer
    date_str = summary.get("Reconciliation Date", "")
    write_merged_row(19, f"Generated: {date_str}", font_calibri_9_reg_footer, None, align_right_center, None)


def _write_itc_summary_sheet(ws: Worksheet, itc_summary: dict, title: str):
    ws.title = title[:31]

    # Show grid lines
    ws.views.sheetView[0].showGridLines = True

    # Column widths
    ws.column_dimensions["A"].width = 2.71
    ws.column_dimensions["B"].width = 40.71
    ws.column_dimensions["C"].width = 20.71
    ws.column_dimensions["D"].width = 20.71
    ws.column_dimensions["E"].width = 20.71
    ws.column_dimensions["F"].width = 20.71
    ws.column_dimensions["G"].width = 20.71

    # Fonts
    font_calibri_16_bold = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    font_calibri_12_bold = Font(name="Calibri", size=12, bold=True, color="1E3A8A")
    font_calibri_11_bold_dark = Font(name="Calibri", size=11, bold=True, color="334155")
    font_calibri_11_bold_black = Font(name="Calibri", size=11, bold=True, color="000000")
    font_calibri_11_bold_white = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_calibri_10_reg_black = Font(name="Calibri", size=10, bold=False, color="000000")

    # Fills
    fill_dark_blue = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_light_blue = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    fill_very_light_grey = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_light_grey_blue = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_slate = PatternFill(start_color="475569", end_color="475569", fill_type="solid")

    # Borders
    thin_side = Side(style="thin", color="D9D9D9")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Alignments
    align_center_center = Alignment(horizontal="center", vertical="center")
    align_left_center = Alignment(horizontal="left", vertical="center")
    align_right_center = Alignment(horizontal="right", vertical="center")

    # Merge row helper for titles and section headers
    def merge_row(row_idx, val, font, fill, align, border, col_end=7):
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=col_end)
        for c in range(2, col_end + 1):
            cell = ws.cell(row=row_idx, column=c)
            if c == 2:
                cell.value = val
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if align:
                cell.alignment = align
            if border:
                cell.border = border

    # Row 2: Title Block
    merge_row(2, "ITC RECONCILIATION SUMMARY", font_calibri_16_bold, fill_dark_blue, align_center_center, thin_border)
    ws.row_dimensions[2].height = 35

    # Row 4: Category Section Header
    merge_row(4, "ITC SUMMARY BY RECONCILIATION CATEGORY", font_calibri_12_bold, fill_light_blue, align_left_center, thin_border)
    ws.row_dimensions[4].height = 22

    # Row 6: Table Headers
    headers = ["Category", "IGST", "CGST", "SGST", "Cess", "Total GST"]
    ws.row_dimensions[6].height = 22
    for idx, name in enumerate(headers, start=2):
        cell = ws.cell(row=6, column=idx, value=name)
        cell.font = font_calibri_11_bold_white
        cell.fill = fill_slate
        cell.alignment = align_center_center
        cell.border = thin_border

    # Sections 1 to 7 Data Rows
    sections_map = [
        ("Section 1 — Portal Totals (GSTR2B)", "portal_totals"),
        ("Less: Credit Note", "credit_note"),
        ("Add: Debit Note", "debit_note"),
        ("Section 2 — Books Totals", "books_totals"),
        ("Section 3 — Matched ITC", "matched_itc"),
        ("Section 4 — Not in Books", "not_in_books"),
        ("Section 4a — Ineligible ITC (2B only)", "ineligible"),
        ("Section 5 — Not in GSTR2B", "not_in_gstr2b"),
        ("Section 6 — Amount Mismatch", "mismatch_probable"),
        ("Section 7 — Last Year Bill (2B only)", "last_year"),
    ]

    for offset, (label, key) in enumerate(sections_map):
        r = 7 + offset
        ws.row_dimensions[r].height = 20
        data = itc_summary.get(key, {})
        
        # Category label
        cell_cat = ws.cell(row=r, column=2, value=label)
        cell_cat.font = font_calibri_11_bold_dark if "Totals" in label else font_calibri_10_reg_black
        cell_cat.fill = fill_very_light_grey if r % 2 == 1 else fill_light_grey_blue
        cell_cat.alignment = align_left_center
        cell_cat.border = thin_border

        # Tax components
        fields = ["igst", "cgst", "sgst", "cess", "total"]
        for c_idx, field in enumerate(fields, start=3):
            val = data.get(field, 0.0)
            cell_val = ws.cell(row=r, column=c_idx, value=val)
            cell_val.font = font_calibri_11_bold_black if (field == "total" or "Totals" in label) else font_calibri_10_reg_black
            cell_val.fill = fill_very_light_grey if r % 2 == 1 else fill_light_grey_blue
            cell_val.alignment = align_right_center
            cell_val.border = thin_border
            cell_val.number_format = '"₹"#,##0.00'

    # Row 18: Final Reconciliation Section Header
    merge_row(18, "Section 8 — Final Reconciliation Summary (GST Totals)", font_calibri_12_bold, fill_light_blue, align_left_center, thin_border)
    ws.row_dimensions[18].height = 22

    # Section 8 items
    fs = itc_summary.get("final_summary", {})
    summary_items = [
        ("Total GST in GSTR2B (Portal)", fs.get("portal_total", 0.0)),
        ("Total GST in Books (Ledger)", fs.get("books_total", 0.0)),
        ("Difference (Portal - Books)", fs.get("difference", 0.0))
    ]

    for offset, (label, val) in enumerate(summary_items):
        r = 20 + offset
        ws.row_dimensions[r].height = 20

        # Label cell
        cell_lbl = ws.cell(row=r, column=2, value=label)
        cell_lbl.font = font_calibri_11_bold_dark if "Difference" in label or "Total" in label else font_calibri_10_reg_black
        cell_lbl.fill = fill_very_light_grey if r % 2 == 1 else fill_light_grey_blue
        cell_lbl.alignment = align_left_center
        cell_lbl.border = thin_border

        # Merge value cells across C-F for visual spacing
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        for col_idx in range(3, 8):
            cell_v = ws.cell(row=r, column=col_idx)
            cell_v.fill = fill_very_light_grey if r % 2 == 1 else fill_light_grey_blue
            cell_v.border = thin_border
            if col_idx == 3:
                cell_v.value = val
                cell_v.font = font_calibri_11_bold_black if "Difference" in label or "Total" in label else font_calibri_10_reg_black
                cell_v.alignment = align_right_center
                cell_v.number_format = '"₹"#,##0.00'

    # Freeze panes at row 1
    ws.freeze_panes = "A2"


_TAX_COLUMNS = [("IGST", "G"), ("CGST", "H"), ("SGST", "I"), ("CESS", "M")]
_BODY_FONT = Font(name="Calibri", size=10)
_BOLD_FONT = Font(name="Calibri", size=11, bold=True)
_NOTE_FONT = Font(name="Calibri", size=9, color="64748B")
_TOTAL_FILL = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")


def _write_cr_dr_sheet(ws: Worksheet, books_cn: pd.DataFrame, gstr_cn: pd.DataFrame) -> dict:
    """
    Two stacked blocks in the standard layout: credit notes as per Books, then
    as per 2B. Each block has its own SUBTOTAL row above its header, as in the
    manual working file. Returns {"books": subtotal_row, "gstr": subtotal_row}.
    """
    ws.title = "CR DR"
    subtotal_rows = {}
    top = 1
    for key, title, df, source in [
        ("books", "AS PER BOOKS CR", books_cn, "AS PER BOOKS CR"),
        ("gstr", "AS PER 2B CN", gstr_cn, "AS PER 2B CN"),
    ]:
        rows = standard_rows(df, source)
        subtotal_row, header_row, first = top + 1, top + 2, top + 3
        last = max(first, first + len(rows) - 1)

        ws.cell(row=top, column=5, value=title).font = Font(bold=True, size=13)
        for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=col_name)
            cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if col_name in AMOUNT_COLUMNS:
                letter = get_column_letter(col_idx)
                total = ws.cell(row=subtotal_row, column=col_idx,
                                value=f"=SUBTOTAL(9,{letter}{first}:{letter}{last})")
                total.font = Font(bold=True)
                total.number_format = "#,##0.00"

        for row_idx, row in enumerate(rows.itertuples(index=False), start=first):
            for col_idx, (col_name, value) in enumerate(zip(STANDARD_COLUMNS, row), start=1):
                if isinstance(value, pd.Timestamp):
                    value = value.to_pydatetime() if pd.notna(value) else None
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = BORDER
                if col_name == "DATE":
                    cell.number_format = "dd-mm-yyyy"
                elif col_name in AMOUNT_COLUMNS:
                    cell.number_format = "#,##0.00"

        subtotal_rows[key] = subtotal_row
        top = last + 3

    widths = {"month": 9, "DATE": 12, "PARTICULARS": 34, "INVOICE NO.": 22, "GSTIN": 18,
              "RATE": 8, "SOURCE": 18, "REMARK": 16, "NOTE": 30}
    for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(col_name, 14)
    return subtotal_rows


def _write_itc_sheet(ws: Worksheet, merged_last_row: int, cr_dr_rows: dict, fy_start_year: int, dn_totals: dict):
    """
    Formula-driven ITC reconciliation: starts from the tax on the portal (2B)
    and walks, line by line, to the tax in Books. Every figure links to a
    sheet total, so filters on those sheets flow through.
    """
    ws.title = "ITC"
    last = max(4, merged_last_row)

    def merged_sum(letter, source):
        return (f'SUMIFS(MERGED!${letter}$4:${letter}${last},'
                f'MERGED!$K$4:$K${last},"{source}")')

    cr_books, cr_gstr = cr_dr_rows["books"], cr_dr_rows["gstr"]

    # (key, label, formula(letter, sheet-total-letter) -> str, how-it's-calculated)
    lines = [
        ("portal", "Total ITC as per Portal (2B invoices)",
         lambda L, c: f"=-{merged_sum(L, 'AS PER 2B')}",
         "All 2B invoices uploaded (MERGED sheet, source AS PER 2B); credit notes are excluded"),
        ("cn2b", "Less : Credit Note (as per 2B)",
         lambda L, c: f"='CR DR'!{L}{cr_gstr}",
         "CR DR sheet, AS PER 2B CN block"),
        ("dn2b", "Add : Debit Note (as per 2B)",
         lambda L, c: f"={dn_totals[L]}", "Supplier debit notes in the 2B B2B-CDNR sheet (they add ITC)"),
        ("net2b", "Total ITC As Per 2B",
         lambda L, c: f"={c}{{portal}}-{c}{{cn2b}}+{c}{{dn2b}}", "Portal - credit notes + debit notes"),
        ("inel", "Less : Ineligible ITC",
         lambda L, c: f"=INELIGIBLE!{L}2",
         "2B invoices not in Books and tagged INELIGIBLE in the 2B REMARK column"),
        ("nib", "Less : Not In Books",
         lambda L, c: f"='NOT IN BOOKS'!{L}2", "2B invoices with no Books entry (excl. ineligible)"),
        ("ly", "Less : Last Year Bill",
         lambda L, c: f"='LAST YEAR BILL'!{L}2", "2B invoices dated outside the Books period"),
        ("ni2b", "Add : Not In 2B",
         lambda L, c: f"='NOT IN 2B'!{L}2", "Books invoices missing from 2B"),
        ("mism", "Add : Amount Mismatch (Books - 2B)",
         lambda L, c: f"='AMT MISMATCH'!{L}2", "Matched invoices whose tax differs; Books minus 2B"),
        ("cndiff", "Add : Credit Note Difference (2B - Books)",
         lambda L, c: f"={c}{{cn2b}}-'CR DR'!{L}{cr_books}",
         "2B credit notes less Books credit notes (unmatched notes)"),
        ("calc", "Total ITC As Per Books (calculated)",
         lambda L, c: f"={c}{{net2b}}-{c}{{inel}}-{c}{{nib}}-{c}{{ly}}+{c}{{ni2b}}+{c}{{mism}}+{c}{{cndiff}}",
         "Total ITC as per 2B, adjusted line by line"),
        ("ledger", "Total ITC As Per Books (ledger, net of credit notes)",
         lambda L, c: f"={merged_sum(L, 'AS PER BOOKS')}-'CR DR'!{L}{cr_books}",
         "Books uploaded (MERGED, source AS PER BOOKS) less Books credit notes"),
        ("diff", "Difference (calculated - ledger)",
         lambda L, c: f"={c}{{calc}}-{c}{{ledger}}",
         "Should be ~0 (matched-invoice rounding within Rs 1 tolerance)"),
    ]

    ws["A1"] = "ITC RECONCILIATION - 2B to Books"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Every line links to the sheet named in the last column; tax heads are shown separately."
    ws["A2"].font = _NOTE_FONT

    header_row = 4
    for col_idx, name in enumerate(["Particulars", "IGST", "CGST", "SGST", "CESS", "Total", "How it is calculated"], start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=name)
        cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    row_of = {key: header_row + 1 + i for i, (key, *_rest) in enumerate(lines)}
    totals = {"net2b", "calc", "ledger", "diff"}
    for key, label, formula, note in lines:
        r = row_of[key]
        ws.cell(row=r, column=1, value=label)
        for offset, (_head, src_letter) in enumerate(_TAX_COLUMNS):
            col_letter = get_column_letter(2 + offset)
            ws.cell(row=r, column=2 + offset,
                    value=formula(src_letter, col_letter).format(**row_of))
        ws.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})")
        ws.cell(row=r, column=7, value=note).font = _NOTE_FONT
        for col in range(1, 7):
            cell = ws.cell(row=r, column=col)
            cell.border = BORDER
            if col > 1:
                cell.number_format = "#,##0.00"
            if key in totals:
                cell.font, cell.fill = _BOLD_FONT, _TOTAL_FILL
            elif col <= 6:
                cell.font = _BODY_FONT

    # ITC claimed in GSTR-3B, month by month. These are the filed figures, so
    # they are typed in; the TOTAL row and the comparison below are formulas.
    t0 = row_of["diff"] + 3
    ws.cell(row=t0, column=1, value="ITC GSTR 3B (enter the ITC claimed in each month's return)").font = _BOLD_FONT
    for col_idx, name in enumerate(["MONTH", "IGST", "CGST", "SGST", "CESS", "Total"], start=1):
        cell = ws.cell(row=t0 + 1, column=col_idx, value=name)
        cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    first_m = t0 + 2
    for i in range(12):
        r = first_m + i
        month = datetime.datetime(fy_start_year + (3 + i) // 12, (3 + i) % 12 + 1, 1)
        ws.cell(row=r, column=1, value=month).number_format = "mmm-yy"
        for col in range(2, 6):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})").number_format = "#,##0.00"
        for col in range(1, 7):
            ws.cell(row=r, column=col).border = BORDER
    tr = first_m + 12
    ws.cell(row=tr, column=1, value="TOTAL")
    for col in range(2, 7):
        letter = get_column_letter(col)
        ws.cell(row=tr, column=col, value=f"=SUM({letter}{first_m}:{letter}{tr - 1})").number_format = "#,##0.00"
    for col in range(1, 7):
        cell = ws.cell(row=tr, column=col)
        cell.font, cell.fill, cell.border = _BOLD_FONT, _TOTAL_FILL, BORDER
    ws.cell(row=tr + 1, column=1, value="Difference (3B claimed - ITC as per Books)").font = _NOTE_FONT
    for col in range(2, 7):
        letter = get_column_letter(col)
        ws.cell(row=tr + 1, column=col,
                value=f"={letter}{tr}-{letter}{row_of['calc']}").number_format = "#,##0.00"

    ws.column_dimensions["A"].width = 52
    for letter in "BCDEF":
        ws.column_dimensions[letter].width = 16
    ws.column_dimensions["G"].width = 80
    ws.freeze_panes = "B5"


def tax_totals_dn(df) -> dict:
    """Debit-note tax by the ITC sheet's source column letters (G, H, I, M)."""
    cols = {"G": "igst", "H": "cgst", "I": "sgst", "M": "cess"}
    return {L: (round(float(pd.to_numeric(df[f], errors="coerce").fillna(0.0).sum()), 2)
                if df is not None and f in df.columns else 0.0) for L, f in cols.items()}


def build_workbook(summary: dict, gstr_rows: pd.DataFrame, books_rows: pd.DataFrame,
                   gstr2b_df=None, books_df=None, itc_summary=None,
                   gstr_cn=None, books_cn=None, gstr_dn=None) -> Workbook:
    """
    Sheets: ITC, ITC Summary, MERGED, NOT IN BOOKS, NOT IN 2B, INELIGIBLE,
    AMT MISMATCH, CR DR, LAST YEAR BILL, then the uploaded 2B and TALLY data
    as received (with common misspellings corrected).
    """
    wb = Workbook()
    wb.remove(wb.active)
    sheet = wb.create_sheet

    gstr_cn = gstr_cn if gstr_cn is not None else gstr_rows.iloc[0:0]
    books_cn = books_cn if books_cn is not None else books_rows.iloc[0:0]

    merged = pd.concat([
        standard_rows(books_rows, "AS PER BOOKS"),
        standard_rows(gstr_rows, "AS PER 2B", sign=-1),
    ], ignore_index=True)

    itc_ws = sheet("ITC")  # filled once CR DR rows are known
    if itc_summary is not None:
        _write_itc_summary_sheet(sheet("ITC Summary"), itc_summary, "ITC Summary")

    _write_standard_sheet(sheet("MERGED"), merged, "MERGED")

    not_in_books = gstr_rows[gstr_rows["status"] == "NOT_IN_BOOKS"]
    _write_standard_sheet(sheet("NOT IN BOOKS"), standard_rows(not_in_books, "AS PER 2B"), "NOT IN BOOKS")

    not_in_2b = books_rows[books_rows["status"] == "NOT_IN_GSTR2B"]
    _write_standard_sheet(sheet("NOT IN 2B"), standard_rows(not_in_2b, "AS PER BOOKS"), "NOT IN 2B")

    ineligible = gstr_rows[gstr_rows["status"] == "INELIGIBLE"]
    _write_standard_sheet(sheet("INELIGIBLE"), standard_rows(ineligible, "AS PER 2B"), "INELIGIBLE")

    _write_standard_sheet(sheet("AMT MISMATCH"), _amount_mismatch_rows(books_rows, gstr_rows), "AMT MISMATCH")

    cr_dr_rows = _write_cr_dr_sheet(sheet("CR DR"), books_cn, gstr_cn)

    out_of_period = gstr_rows[gstr_rows["status"] == "OUT_OF_PERIOD"]
    _write_standard_sheet(sheet("LAST YEAR BILL"), standard_rows(out_of_period, "AS PER 2B"), "LAST YEAR BILL")

    # latest date: the earliest can be a prior-year bill
    first_date = pd.to_datetime(merged["DATE"], errors="coerce").max()
    fy_start = (first_date.year if first_date.month >= 4 else first_date.year - 1) if pd.notna(first_date)         else datetime.date.today().year
    _dn = tax_totals_dn(gstr_dn)
    _write_itc_sheet(itc_ws, 3 + len(merged), cr_dr_rows, fy_start, _dn)

    # Uploaded data as received, without the engine's helper column
    if gstr2b_df is not None:
        _write_dataframe_sheet(sheet("2B"), _fix_spelling_df(gstr2b_df.drop(columns="source_row_num", errors="ignore")), "2B")
    if books_df is not None:
        _write_dataframe_sheet(sheet("TALLY"), _fix_spelling_df(books_df.drop(columns="source_row_num", errors="ignore")), "TALLY")

    return wb
