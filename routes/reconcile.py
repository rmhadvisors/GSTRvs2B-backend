"""
routes/reconcile.py

POST /api/reconcile
    multipart/form-data:
        gstr_file  - GSTR-2B Excel file(s); repeat the field for one file per month
        books_file - Books / Purchase Register Excel file

    Returns: GST_Reconciliation.xlsx (binary download) on success,
             JSON { "error": "..." } with 400 status on validation failure.
"""

import io
import traceback

from flask import Blueprint, request, send_file, jsonify

from services.column_mapper import map_columns, ensure_required_columns, align_header_row
from services.normalizer import prepare_dataframe
from services.reconciliation import reconcile
from services.excel_writer import build_workbook
from services.itc_summary import build_itc_summary
from services.credit_notes import (
    split_credit_notes, reconcile_credit_notes, mark_ineligible, tax_totals,
)
from services.journal import attach_journal_rcm
from utils.file_utils import (
    read_excel_file, read_credit_note_sheet, read_debit_note_register, read_journal_rcm,
    read_books_period,
)

reconcile_bp = Blueprint("reconcile", __name__)


def drop_rate_read_as_cess(df):
    """
    Working files sometimes carry a hand-added RATE column (0.18, 0.05 ...)
    whose header is missing, so the Cess header lines up with the rates. A
    cess value that equals the invoice's tax rate is that rate, not cess.
    """
    if "cess" not in df.columns:
        return df
    num = lambda c: pd.to_numeric(df[c], errors="coerce").fillna(0.0) if c in df.columns else 0.0
    cess = num("cess")
    taxable = num("taxable_value")
    tax = num("igst") + num("cgst") + num("sgst")
    rate = (tax / taxable.where(taxable != 0)).fillna(0.0)
    looks_like_rate = (cess > 0) & (cess <= 1) & ((cess - rate).abs() < 0.005)
    if looks_like_rate.any():
        df = df.copy()
        df.loc[looks_like_rate, "cess"] = 0
    return df


def ensure_itc_column(df):
    """
    Some portal downloads lose the "ITC" header (column A), so the YES / NO /
    RCM flag comes through as an unnamed column. Rename it back by its values.
    """
    if "itc" in df.columns:
        return df
    for col in df.columns:
        if str(col).startswith("unnamed"):
            vals = set(df[col].dropna().astype(str).str.strip().str.upper()) - {""}
            if vals and vals <= {"YES", "NO", "RCM"}:
                return df.rename(columns={col: "itc"})
    return df

REQUIRED_FIELDS = ["gstin", "invoice_number", "invoice_date"]

import pandas as pd

@reconcile_bp.route("/api/reconcile", methods=["POST"])
def reconcile_endpoint():
    try:
        gstr_files = [f for f in request.files.getlist("gstr_file") if f and f.filename]
        books_file = request.files.get("books_file")
        if not gstr_files:
            raise ValueError("GSTR-2B file is missing.")

        # One 2B download per month: each is read and mapped on its own (every
        # file has its own header rows), then stacked.
        mapped_parts, aligned_parts, cdnr_parts = [], [], []
        gstr_dn = None
        for gstr_file in gstr_files:
            raw = read_excel_file(gstr_file, f"GSTR-2B ({gstr_file.filename})")
            mapped, _ = map_columns(raw, source_label="GSTR-2B")
            aligned, _ = align_header_row(raw)
            ensure_required_columns(mapped, REQUIRED_FIELDS, f"GSTR-2B ({gstr_file.filename})")
            mapped = ensure_itc_column(mapped)
            mapped = drop_rate_read_as_cess(mapped)
            # Portal files end with blank formatted rows
            real = ~(mapped["gstin"].isna() & mapped["invoice_number"].isna())
            mapped_parts.append(mapped[real.values])
            aligned_parts.append(aligned[real.values])

            # Portal downloads keep credit notes on their own sheet
            cdnr = read_credit_note_sheet(gstr_file)
            if cdnr is not None:
                cdnr_parts.append(drop_rate_read_as_cess(cdnr))

        gstr_mapped = pd.concat(mapped_parts, ignore_index=True)
        gstr_aligned = pd.concat(aligned_parts, ignore_index=True)

        books_raw = read_excel_file(books_file, "Books")
        books_aligned, _ = align_header_row(books_raw)
        books_mapped, _ = map_columns(books_raw, source_label="Books")
        ensure_required_columns(books_mapped, REQUIRED_FIELDS, "Books")

        # Tally's Debit Note Register = supplier credit notes; they are split
        # off as credit notes below by their voucher type.
        debit_notes = read_debit_note_register(books_file)
        if debit_notes is not None:
            dn_mapped, _ = map_columns(debit_notes, source_label="Books")
            books_mapped = pd.concat([books_mapped, dn_mapped], ignore_index=True)
            books_aligned = pd.concat([books_aligned, align_header_row(debit_notes)[0]], ignore_index=True)

        if cdnr_parts:
            cdnr = pd.concat(cdnr_parts, ignore_index=True)
            # Supplier debit notes add ITC and are not credit notes: kept apart
            # and shown on the ITC sheet's debit note line
            is_debit = cdnr["document_type"].astype(str).str.contains("debit", case=False, na=False)
            gstr_dn = cdnr[is_debit]
            cdnr = cdnr[~is_debit]
            gstr_mapped = pd.concat([gstr_mapped, cdnr], ignore_index=True)

        gstr_df = prepare_dataframe(gstr_mapped, source="GSTR")
        books_df = prepare_dataframe(books_mapped, source="BOOKS")

        # RCM journals join the Books side as invoices
        journal = read_journal_rcm(books_file)
        if journal is not None:
            journal_df = attach_journal_rcm(prepare_dataframe(journal, source="BOOKS"), gstr_df, books_df)
            journal_df["source_row_num"] = ""
            books_df = pd.concat([books_df, journal_df.reindex(columns=books_df.columns)], ignore_index=True)
            books_df["row_id"] = [f"BOOKS_{i}" for i in range(len(books_df))]

        # Credit notes are reconciled against each other (CR DR sheet), not as invoices
        gstr_df, gstr_cn = split_credit_notes(gstr_df, "GSTR")
        books_df, books_cn = split_credit_notes(books_df, "BOOKS")
        gstr_cn, books_cn = reconcile_credit_notes(gstr_cn, books_cn)

        result = reconcile(gstr_df, books_df, gstr_aligned, books_aligned, period=read_books_period(books_file))

        # Ineligible ITC: 2B invoices not in Books that the 2B REMARK tags INELIGIBLE
        ineligible_mask = mark_ineligible(result["gstr_rows"])
        ineligible_df = result["gstr_rows"][ineligible_mask]
        result["not_in_books"] = result["not_in_books"].drop(index=ineligible_df.index, errors="ignore")
        result["summary"]["Credit Notes (GSTR)"] = tax_totals(gstr_cn)["total"]

        # print(books_raw.columns.tolist())
        # print(books_mapped.columns.tolist())
        # print(books_raw.iloc[7])      # First actual data row
        # print(books_mapped.iloc[0])

        # print(books_mapping_report)

        gstr_dn_df = prepare_dataframe(gstr_dn, source="GSTR") if gstr_dn is not None and not gstr_dn.empty else None

        itc_summary = build_itc_summary(
            gstr_df=gstr_df,
            books_df=books_df,
            matched_df=result["matched"],
            mismatch_df=result["mismatch_probable"],
            invoice_mismatch_df=result["invoice_mismatch"],
            not_in_books_df=result["gstr_rows"][result["gstr_rows"]["status"] == "NOT_IN_BOOKS"],
            not_in_gstr_df=result["not_in_gstr"],
            gstr_cn_df=gstr_cn,
            ineligible_df=ineligible_df,
            out_of_period_df=result["gstr_rows"][result["gstr_rows"]["status"] == "OUT_OF_PERIOD"],
            gstr_dn_df=gstr_dn_df,
        )

        wb = build_workbook(
            result["summary"],
            gstr_rows=result["gstr_rows"],
            books_rows=result["books_rows"],
            gstr2b_df=gstr_aligned,
            books_df=books_aligned,
            itc_summary=itc_summary,
            gstr_cn=gstr_cn,
            gstr_dn=gstr_dn_df,
            books_cn=books_cn,
        )

        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)

        return send_file(
            buffer,
            as_attachment=True,
            download_name="GST_Reconciliation.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except ValueError as ve:
        return jsonify({"error": str(ve)}), 400
    except Exception:
        traceback.print_exc()
        return jsonify({"error": "An unexpected error occurred while processing the files."}), 500


@reconcile_bp.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})
