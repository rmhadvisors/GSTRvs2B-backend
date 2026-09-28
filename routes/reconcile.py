"""
routes/reconcile.py

POST /api/reconcile
    multipart/form-data:
        gstr_file  - GSTR-2B Excel file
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
from utils.file_utils import read_excel_file

reconcile_bp = Blueprint("reconcile", __name__)

REQUIRED_FIELDS = ["gstin", "invoice_number", "invoice_date", "gross_amount"]

import pandas as pd

@reconcile_bp.route("/api/reconcile", methods=["POST"])
def reconcile_endpoint():
    try:
        gstr_file = request.files.get("gstr_file")
        books_file = request.files.get("books_file")

        gstr_raw = read_excel_file(gstr_file, "GSTR-2B")
        books_raw = read_excel_file(books_file, "Books")

        # ================= DEBUG =================
        # print("Raw Gross Sum:", pd.to_numeric(
        #     books_raw.iloc[7:, 5],      # Gross Amount column
        #     errors="coerce"
        # ).sum())

        # print("Raw IGST Sum:", pd.to_numeric(
        #     books_raw.iloc[7:, 11],     # Input IGST 18%
        #     errors="coerce"
        # ).sum())

        # print("Raw CGST Sum:", pd.to_numeric(
        #     books_raw.iloc[7:, 8],      # Input CGST 9%
        #     errors="coerce"
        # ).sum())

        # print("Raw SGST Sum:", pd.to_numeric(
        #     books_raw.iloc[7:, 7],      # Input SGST 9%
        #     errors="coerce"
        # ).sum())

        gstr_aligned, _ = align_header_row(gstr_raw)
        books_aligned, _ = align_header_row(books_raw)

        gstr_mapped, gstr_mapping_report = map_columns(gstr_raw, source_label="GSTR-2B")
        books_mapped, books_mapping_report = map_columns(books_raw, source_label="Books")

        ensure_required_columns(gstr_mapped, REQUIRED_FIELDS, "GSTR-2B")
        ensure_required_columns(books_mapped, REQUIRED_FIELDS, "Books")

        gstr_df = prepare_dataframe(gstr_mapped, source="GSTR")
        books_df = prepare_dataframe(books_mapped, source="BOOKS")

        result = reconcile(gstr_df, books_df, gstr_aligned, books_aligned)

        # print(books_raw.columns.tolist())
        # print(books_mapped.columns.tolist())
        # print(books_raw.iloc[7])      # First actual data row
        # print(books_mapped.iloc[0])

        # print(books_mapping_report)

        itc_summary = build_itc_summary(
            gstr_df=gstr_df,
            books_df=books_aligned,
            matched_df=result["matched"],
            mismatch_df=result["mismatch_probable"],
            invoice_mismatch_df=result["invoice_mismatch"],
            not_in_books_df=result["not_in_books"],
            not_in_gstr_df=result["not_in_gstr"]
        )

        wb = build_workbook(
            result["matched"],
            result["mismatch_probable"],
            result["invoice_mismatch"],
            result["duplicate"],
            result["only_in_books"],
            result["only_in_gstr"],
            result["out_of_period"],
            result["summary"],
            gstr2b_df=gstr_aligned,
            books_df=books_aligned,
            not_in_books_df=result["not_in_books"],
            not_in_gstr_df=result["not_in_gstr"],
            itc_summary=itc_summary,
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
