import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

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
                            parsed_date = pd.to_datetime(value, errors='raise')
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

    cell_d7 = ws.cell(row=7, column=4, value="Included in above total")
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
        ("Add: Credit Note", "debit_note"),
        ("Section 2 — Books Totals", "books_totals"),
        ("Section 3 — Matched ITC", "matched_itc"),
        ("Section 4 — Not in Books", "not_in_books"),
        ("Section 5 — Not in GSTR2B", "not_in_gstr2b"),
        ("Section 6 — Mismatch Probable", "mismatch_probable"),
        ("Section 7 — Invoice Mismatch", "invoice_mismatch")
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


def build_workbook(matched_df, mismatch_df, invoice_mismatch_df, duplicate_df, only_in_books_df, only_in_gstr_df, out_of_period_df, summary: dict, gstr2b_df=None, books_df=None, not_in_books_df=None, not_in_gstr_df=None, itc_summary=None) -> Workbook:
    wb = Workbook()

    ws_summary = wb.active
    #_write_summary_sheet(ws_summary, summary, "Executive Summary")
    
    if itc_summary is not None:
        ws_itc = wb.create_sheet("ITC Summary")
        _write_itc_summary_sheet(ws_itc, itc_summary, "ITC Summary")

    _write_dataframe_sheet(wb.create_sheet("Matched"), matched_df, "Matched")
    _write_dataframe_sheet(wb.create_sheet("Mismatch-Probable"), mismatch_df, "Mismatch-Probable")
    _write_dataframe_sheet(wb.create_sheet("Invoice Mismatch"), invoice_mismatch_df, "Invoice Mismatch")
    
    if not_in_books_df is not None:
        _write_dataframe_sheet(wb.create_sheet("(Not in Books)"), not_in_books_df, "(Not in Books)")
    if not_in_gstr_df is not None:
        _write_dataframe_sheet(wb.create_sheet("(Not in GSTR2B)"), not_in_gstr_df, "(Not in GSTR2B)")

    if gstr2b_df is not None:
        _write_dataframe_sheet(wb.create_sheet("GSTR2B"), gstr2b_df, "GSTR2B")
    if books_df is not None:
        _write_dataframe_sheet(wb.create_sheet("Books"), books_df, "Books")

    return wb
