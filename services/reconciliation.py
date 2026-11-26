"""
reconciliation.py

Core reconciliation engine implementing the 8-stage GSTIN/invoice matching,
financial validation, date validation, duplicate detection, and confidence scoring.
"""

import time
import datetime
import numpy as np
import pandas as pd
from rapidfuzz import fuzz

COMPARE_FIELDS = ["taxable_value", "cgst", "sgst", "igst", "cess", "gross_amount"]


class ReconciliationSettings:
    """Configurable tolerances and weights for reconciliation matching."""
    def __init__(self, amount_tolerance: float = 1.0, date_window_days: int = 7):
        self.amount_tolerance = amount_tolerance
        self.date_window_days = date_window_days
        # Weights for confidence scoring
        self.w_gstin = 40
        self.w_invoice = 35
        self.w_date = 10
        self.w_taxable = 5
        self.w_tax = 10


def compare_amounts(val1: float, val2: float, tolerance: float = 1.0) -> bool:
    """Check if two numeric values match within a given tolerance (treating blanks/NaN as 0)."""
    v1 = val1 if pd.notna(val1) else 0.0
    v2 = val2 if pd.notna(val2) else 0.0
    return abs(v1 - v2) <= tolerance


def calculate_match_confidence(g, b, settings: ReconciliationSettings) -> int:
    """
    Calculate the Match Confidence score (0 to 100) for a GSTR and Books record pair.
    Weights:
      - GSTIN Match = 40%
      - Invoice Match = 35%
      - Date Match = 10%
      - Taxable Match = 5%
      - Tax Match = 10%
    """
    score = 0

    # 1. GSTIN Match (40%)
    if g["gstin"] and b["gstin"] and g["gstin"] == b["gstin"]:
        score += settings.w_gstin

    # 2. Invoice Match (35%)
    norm_g = g.get("invoice_number_norm", "")
    norm_b = b.get("invoice_number_norm", "")

    if norm_g and norm_b and norm_g == norm_b:
        score += settings.w_invoice

    # 3. Date Match (10%)
    g_date = pd.to_datetime(g["invoice_date"]) if pd.notna(g["invoice_date"]) else pd.NaT
    b_date = pd.to_datetime(b["invoice_date"]) if pd.notna(b["invoice_date"]) else pd.NaT
    if pd.notna(g_date) and pd.notna(b_date) and g_date == b_date:
        score += settings.w_date
    elif pd.isna(g_date) and pd.isna(b_date):
        score += settings.w_date

    # 4. Taxable Match (5%)
    if compare_amounts(g["taxable_value"], b["taxable_value"], settings.amount_tolerance):
        score += settings.w_taxable

    # 5. Tax Match (10%)
    igst_ok = compare_amounts(g["igst"], b["igst"], settings.amount_tolerance)
    cgst_ok = compare_amounts(g["cgst"], b["cgst"], settings.amount_tolerance)
    sgst_ok = compare_amounts(g["sgst"], b["sgst"], settings.amount_tolerance)
    cess_ok = compare_amounts(g["cess"], b["cess"], settings.amount_tolerance)
    if igst_ok and cgst_ok and sgst_ok and cess_ok:
        score += settings.w_tax

    return score


def _greedy_pair_by_amount(gstr_rows, books_rows):
    """
    Pair up rows from two groups by nearest gross_amount.
    Returns a list of (gstr_row, books_row) tuples.
    """
    g_list = list(gstr_rows)
    b_list = list(books_rows)
    pairs = []

    while g_list and b_list:
        best_i, best_j, best_diff = None, None, None
        for i, g in enumerate(g_list):
            for j, b in enumerate(b_list):
                diff = abs(g["gross_amount"] - b["gross_amount"])
                if best_diff is None or diff < best_diff:
                    best_diff, best_i, best_j = diff, i, j
        pairs.append((g_list.pop(best_i), b_list.pop(best_j)))

    return pairs


def generate_invoice_key(gstin: str, invoice_number_norm: str, gross_amount: float) -> tuple:
    """
    Generate a standardized unique key for an invoice based on GSTIN, normalized invoice number, and gross amount.
    """
    gstin_clean = str(gstin or "").strip().upper()
    inv_clean = str(invoice_number_norm or "").strip().upper()
    try:
        amt_clean = round(float(gross_amount or 0.0), 2)
    except (ValueError, TypeError):
        amt_clean = 0.0
    return (gstin_clean, inv_clean, amt_clean)


def build_summary(gstr_df, books_df, matched_df, mismatch_probable_df, invoice_mismatch_df, duplicate_df,
                  matched_gstr_ids, matched_books_ids, elapsed_seconds):
    total_gstr = len(gstr_df)
    total_books = len(books_df)

    matched_count = len(matched_df)
    mismatch_probable_count = len(mismatch_probable_df)
    invoice_mismatch_count = len(invoice_mismatch_df)
    duplicate_count = len(duplicate_df)

    unreconciled_gstr = total_gstr - len(matched_gstr_ids)
    unreconciled_books = total_books - len(matched_books_ids)

    matched_pct = round(100 * matched_count / total_gstr, 2) if total_gstr else 0.0
    mismatch_pct = round(100 * (mismatch_probable_count + invoice_mismatch_count) / total_gstr, 2) if total_gstr else 0.0

    total_taxable_books = round(books_df["taxable_value"].sum(), 2)
    total_taxable_gstr = round(gstr_df["taxable_value"].sum(), 2)

    total_gst_books = round(books_df[["cgst", "sgst", "igst", "cess"]].sum().sum(), 2)
    total_gst_gstr = round(gstr_df[["cgst", "sgst", "igst", "cess"]].sum().sum(), 2)

    # Credit notes are split off before matching (services/credit_notes.py);
    # the caller fills this in from the CR DR reconciliation.
    credit_notes_gstr = 0.0

    # Get dynamic period string
    valid_books_dates = pd.to_datetime(books_df["invoice_date"], errors='coerce').dropna()
    if not valid_books_dates.empty:
        min_date = valid_books_dates.min()
        max_date = valid_books_dates.max()
        
        def get_fy(d):
            if d.month >= 4:
                return f"{d.year}-{d.year+1}"
            else:
                return f"{d.year-1}-{d.year}"
                
        fy_min = get_fy(min_date)
        fy_max = get_fy(max_date)
        
        def get_q(d):
            if 4 <= d.month <= 6:
                return 1, "Q1 (Apr-Jun)"
            elif 7 <= d.month <= 9:
                return 2, "Q2 (Jul-Sep)"
            elif 10 <= d.month <= 12:
                return 3, "Q3 (Oct-Dec)"
            else:
                return 4, "Q4 (Jan-Mar)"
                
        q_min, q_min_str = get_q(min_date)
        q_max, q_max_str = get_q(max_date)
        
        if fy_min == fy_max and q_min == q_max:
            period_str = f"{q_min_str} ({fy_min})"
        elif fy_min == fy_max:
            period_str = f"Q{q_min}-Q{q_max} ({fy_min})"
        else:
            period_str = f"{min_date.strftime('%b %Y')} - {max_date.strftime('%b %Y')}"
    else:
        period_str = "ALL PERIODS"

    summary = {
        "Total Invoices in GSTR-2B": total_gstr,
        "Total Invoices in Books": total_books,
        "Matched Count": matched_count,
        "Mismatch Probable Count": mismatch_probable_count,
        "Invoice Mismatch Count": invoice_mismatch_count,
        "Duplicate Count": duplicate_count,
        "Unreconciled (GSTR only)": unreconciled_gstr,
        "Unreconciled (Books only)": unreconciled_books,
        "Matched Percentage": f"{matched_pct}%",
        "Mismatch Percentage": f"{mismatch_pct}%",
        "Total Taxable Value (Books)": total_taxable_books,
        "Total Taxable Value (GSTR)": total_taxable_gstr,
        "Taxable Value Difference": round(total_taxable_books - total_taxable_gstr, 2),
        "Total GST (Books)": total_gst_books,
        "Total GST (GSTR)": total_gst_gstr,
        "GST Difference": round(total_gst_gstr - total_gst_books, 2),
        "Processing Time (seconds)": round(elapsed_seconds, 2),
        "Reconciliation Date": pd.Timestamp.now().strftime("%d-%b-%Y %I:%M %p"),
        "Credit Notes (GSTR)": credit_notes_gstr,
        "Period": period_str
    }
    return summary


def detect_duplicates(gstr_df: pd.DataFrame, books_df: pd.DataFrame) -> tuple[dict, dict]:
    """
    Pre-calculate counts of invoice keys to detect duplicates in raw data.
    """
    books_dup_counts = {}
    for idx, row in books_df.iterrows():
        key = generate_invoice_key(row["gstin"], row["invoice_number_norm"], row["gross_amount"])
        books_dup_counts[key] = books_dup_counts.get(key, 0) + 1

    gstr_dup_counts = {}
    for idx, row in gstr_df.iterrows():
        key = generate_invoice_key(row["gstin"], row["invoice_number_norm"], row["gross_amount"])
        gstr_dup_counts[key] = gstr_dup_counts.get(key, 0) + 1

    return gstr_dup_counts, books_dup_counts


def _get_in_period_data(gstr_df: pd.DataFrame, books_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Determine the valid date range from Books and split GSTR-2B into in-period and out-of-period sets.
    """
    valid_books_dates = books_df["invoice_date"].dropna()
    if not valid_books_dates.empty:
        min_date = valid_books_dates.min()
        max_date = valid_books_dates.max()
    else:
        min_date = pd.NaT
        max_date = pd.NaT

    if pd.notna(min_date) and pd.notna(max_date):
        gstr_in_period = gstr_df[(gstr_df["invoice_date"] >= min_date) & (gstr_df["invoice_date"] <= max_date)].copy()
        gstr_out_of_period = gstr_df[(gstr_df["invoice_date"] < min_date) | (gstr_df["invoice_date"] > max_date)].copy()
    else:
        gstr_in_period = gstr_df.copy()
        gstr_out_of_period = gstr_df.iloc[0:0].copy()

    return gstr_in_period, gstr_out_of_period


def perform_matching(gstr_in_period: pd.DataFrame, books_df: pd.DataFrame, settings: ReconciliationSettings) -> tuple[list, set, set]:
    """
    Score candidate pairs greedily using GSTIN, normalized invoice number, and financials.
    """
    matched_pairs = []
    matched_gstr_ids = set()
    matched_books_ids = set()

    gstr_by_gstin = dict(tuple(gstr_in_period.groupby("gstin")))
    books_by_gstin = dict(tuple(books_df.groupby("gstin")))

    all_gstins = set(gstr_by_gstin.keys()) | set(books_by_gstin.keys())
    all_gstins.discard("")

    for gstin in all_gstins:
        g_rows = gstr_by_gstin.get(gstin, pd.DataFrame()).to_dict("records")
        b_rows = books_by_gstin.get(gstin, pd.DataFrame()).to_dict("records")

        if not g_rows or not b_rows:
            continue

        # Precompute supplier-amount-date (SAD) match candidates for each GSTR row
        g_sad_candidates = []
        for g_idx, g in enumerate(g_rows):
            candidates_for_g = []
            for b_idx, b in enumerate(b_rows):
                amount_ok = compare_amounts(g["taxable_value"], b["taxable_value"], settings.amount_tolerance) and \
                            compare_amounts(g["gross_amount"], b["gross_amount"], settings.amount_tolerance)
                date_ok = True
                if pd.notna(g["invoice_date"]) and pd.notna(b["invoice_date"]):
                    gap = abs((g["invoice_date"] - b["invoice_date"]).days)
                    if gap > settings.date_window_days:
                        date_ok = False
                if amount_ok and date_ok:
                    candidates_for_g.append(b_idx)
            g_sad_candidates.append(candidates_for_g)

        # Precompute supplier-amount-date (SAD) match candidates for each Books row
        b_sad_candidates = []
        for b_idx, b in enumerate(b_rows):
            candidates_for_b = []
            for g_idx, g in enumerate(g_rows):
                amount_ok = compare_amounts(g["taxable_value"], b["taxable_value"], settings.amount_tolerance) and \
                            compare_amounts(g["gross_amount"], b["gross_amount"], settings.amount_tolerance)
                date_ok = True
                if pd.notna(g["invoice_date"]) and pd.notna(b["invoice_date"]):
                    gap = abs((g["invoice_date"] - b["invoice_date"]).days)
                    if gap > settings.date_window_days:
                        date_ok = False
                if amount_ok and date_ok:
                    candidates_for_b.append(g_idx)
            b_sad_candidates.append(candidates_for_b)

        # Build candidate pairs based on strict matching rules and priorities
        candidates = []
        for g_idx, g in enumerate(g_rows):
            norm_g = str(g.get("invoice_number_norm") or "").strip().upper()
            raw_g = str(g.get("invoice_number") or "").strip().upper()

            for b_idx, b in enumerate(b_rows):
                norm_b = str(b.get("invoice_number_norm") or "").strip().upper()
                raw_b = str(b.get("invoice_number") or "").strip().upper()

                is_inv_match = bool(norm_g and norm_b and norm_g == norm_b)
                is_sad_match = (b_idx in g_sad_candidates[g_idx])

                if is_inv_match:
                    # Priority 1: Same GSTIN + Same normalized invoice number
                    if is_sad_match:
                        pair_score = 100 if raw_g == raw_b else 90
                    else:
                        pair_score = 80 if raw_g == raw_b else 70
                elif is_sad_match:
                    # Priority 2: Same GSTIN + Supplier-Amount-Date match (different invoice number)
                    pair_score = 50
                else:
                    continue
                # Rupee-rounded gross difference, then invoice-number similarity,
                # break ties between equal-amount candidates (e.g. 96 vs 97)
                gross_diff = round(abs(g["gross_amount"] - b["gross_amount"]))
                similarity = fuzz.ratio(norm_g, norm_b)
                candidates.append((pair_score, -gross_diff, similarity, g_idx, b_idx, g, b))

        # Sort candidate pairs: higher score first, smaller gross difference, then closer invoice number
        candidates.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)

        used_g = set()
        used_b = set()
        for score, neg_diff, similarity, g_idx, b_idx, g, b in candidates:
            if g_idx in used_g or b_idx in used_b:
                continue
            used_g.add(g_idx)
            used_b.add(b_idx)
            matched_gstr_ids.add(g["row_id"])
            matched_books_ids.add(b["row_id"])

            conf = calculate_match_confidence(g, b, settings)
            num_g_sad = len(g_sad_candidates[g_idx])
            num_b_sad = len(b_sad_candidates[b_idx])
            matched_pairs.append((g, b, conf, num_g_sad, num_b_sad))

    return matched_pairs, matched_gstr_ids, matched_books_ids


def flag_gstin_mismatches(gstr_df: pd.DataFrame, books_df: pd.DataFrame,
                          settings: ReconciliationSettings, name_threshold: int = 85) -> int:
    """
    Annotate leftover rows (Not in Books / Not in 2B) that have a counterpart on
    the other side agreeing on party, invoice number, amount and date but not
    GSTIN. Status is NOT changed, only `gstin_mismatch` and `note` are set so
    the report can say "GSTIN mismatch" while the row stays in its sheet.
    """
    gstr_df["gstin_mismatch"] = ""
    books_df["gstin_mismatch"] = ""
    g_left = gstr_df[gstr_df["status"] == "NOT_IN_BOOKS"]
    b_left = books_df[books_df["status"] == "NOT_IN_GSTR2B"]
    used_b, count = set(), 0

    for g_idx, g in g_left.iterrows():
        norm_g = str(g.get("invoice_number_norm") or "").strip().upper()
        if not norm_g:
            continue
        for b_idx, b in b_left.iterrows():
            if b_idx in used_b:
                continue
            if norm_g != str(b.get("invoice_number_norm") or "").strip().upper():
                continue
            g_gstin = str(g.get("gstin") or "").strip().upper()
            b_gstin = str(b.get("gstin") or "").strip().upper()
            if g_gstin == b_gstin:
                continue
            if not (compare_amounts(g["taxable_value"], b["taxable_value"], settings.amount_tolerance)
                    and compare_amounts(g["gross_amount"], b["gross_amount"], settings.amount_tolerance)):
                continue
            if pd.notna(g["invoice_date"]) and pd.notna(b["invoice_date"]) and \
                    abs((g["invoice_date"] - b["invoice_date"]).days) > settings.date_window_days:
                continue
            if fuzz.token_set_ratio(str(g.get("party_name") or "").upper(),
                                    str(b.get("party_name") or "").upper()) < name_threshold:
                continue
            used_b.add(b_idx)
            detail = f"GSTIN mismatch (Books: {b_gstin or '-'}, 2B: {g_gstin or '-'})"
            gstr_df.at[g_idx, "gstin_mismatch"] = "GSTIN MISMATCH (NOT IN BOOKS)"
            books_df.at[b_idx, "gstin_mismatch"] = "GSTIN MISMATCH (NOT IN 2B)"
            gstr_df.at[g_idx, "note"] = detail
            books_df.at[b_idx, "note"] = detail
            count += 1
            break
    return count


def classify_matches(matched_pairs: list, gstr_df: pd.DataFrame, books_df: pd.DataFrame, gstr_dup_counts: dict, books_dup_counts: dict, settings: ReconciliationSettings) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Classify matched pairs into exact matches, invoice number formatting mismatches, and value mismatches.
    Updates the status in-place for matched rows in gstr_df and books_df.
    """
    matched_rows = []
    mismatch_probable_rows = []
    invoice_mismatch_rows = []
    duplicate_rows = []

    for g, b, conf, num_g_sad, num_b_sad in matched_pairs:
        # Check if duplicate exists in raw source files using the invoice key generator
        key = generate_invoice_key(g["gstin"], g["invoice_number_norm"], g["gross_amount"])
        is_duplicate = (books_dup_counts.get(key, 0) > 1) or (gstr_dup_counts.get(key, 0) > 1)

        mismatched_fields = [f for f in COMPARE_FIELDS if not compare_amounts(g[f], b[f], settings.amount_tolerance)]
        
        date_ok = True
        if pd.notna(g["invoice_date"]) and pd.notna(b["invoice_date"]):
            gap = abs((g["invoice_date"] - b["invoice_date"]).days)
            if gap > settings.date_window_days:
                date_ok = False
                mismatched_fields.append("invoice_date")

        supplier_matches = (g["gstin"] == b["gstin"])
        amount_matches = compare_amounts(g["taxable_value"], b["taxable_value"], settings.amount_tolerance) and \
                         compare_amounts(g["gross_amount"], b["gross_amount"], settings.amount_tolerance)

        raw_g = str(g["invoice_number"]).strip()
        raw_b = str(b["invoice_number"]).strip()
        norm_g = g["invoice_number_norm"]
        norm_b = b["invoice_number_norm"]
        
        invoice_match = (norm_g == norm_b)

        row = {
            "Source Row (Books)": b.get("source_row_num") or "",
            "Source Row (2B)": g.get("source_row_num") or "",
            "GSTIN": g["gstin"],
            "Matched GSTIN": g["gstin"],
            "Supplier Name (Books)": b.get("party_name") or "",
            "Supplier Name (2B)": g.get("party_name") or "",
            "Original Invoice (Books)": b["invoice_number"],
            "Original Invoice (2B)": g["invoice_number"],
            "Normalized Invoice": g["invoice_number_norm"],
            "Invoice Date (Books)": b["invoice_date"].strftime("%Y-%m-%d") if pd.notna(b["invoice_date"]) else "",
            "Invoice Date (2B)": g["invoice_date"].strftime("%Y-%m-%d") if pd.notna(g["invoice_date"]) else "",
            "Taxable Value (Books)": b["taxable_value"],
            "Taxable Value (2B)": g["taxable_value"],
            "IGST (Books)": b["igst"],
            "IGST (2B)": g["igst"],
            "CGST (Books)": b["cgst"],
            "CGST (2B)": g["cgst"],
            "SGST (Books)": b["sgst"],
            "SGST (2B)": g["sgst"],
            "Cess (Books)": b["cess"],
            "Cess (2B)": g["cess"],
            "Gross (Books)": b["gross_amount"],
            "Gross (2B)": g["gross_amount"],
            "Match Confidence (%)": f"{conf}%",
            "Matching Stage (Exact / Normalized / Near Match)": "Exact" if raw_g == raw_b else "Normalized",
            "Status": "",
            "Remarks": ""
        }

        # Notes carried on matched / mismatched pairs
        notes = []
        if not invoice_match:
            notes.append(f"Invoice mismatch (Books: {raw_b}, 2B: {raw_g})")
        if not date_ok:
            gap = abs((g["invoice_date"] - b["invoice_date"]).days)
            notes.append(f"Date differs by {gap} days")
        amount_fields = [f for f in mismatched_fields if f != "invoice_date"]

        # Classification: every amount equal -> Matched (any invoice-number or
        # date difference is only a note); any amount different, including
        # IGST booked against CGST+SGST -> Amount Mismatch.
        if supplier_matches and not amount_fields:
            status_val = "MATCHED"
            row["Status"] = "Matched"
            row["Remarks"] = "; ".join(notes) if notes else "Invoice number, date and amounts matched."
            matched_rows.append(row)
        else:
            status_val = "MISMATCH_PROBABLE"
            row["Status"] = "Amount Mismatch"
            row["Remarks"] = "; ".join(
                ["Mismatched values: " + ", ".join(f.replace("_", " ").title() for f in amount_fields)] + notes
            )
            mismatch_probable_rows.append(row)

        # Update statuses in the original DataFrames
        pair_id = len(matched_rows) + len(mismatch_probable_rows)
        for df, rec in ((gstr_df, g), (books_df, b)):
            df.loc[rec["orig_index"], "status"] = status_val
            df.loc[rec["orig_index"], "match_confidence"] = conf
            df.loc[rec["orig_index"], "pair_id"] = pair_id
            df.loc[rec["orig_index"], "note"] = "; ".join(notes)

    matched_df = pd.DataFrame(matched_rows) if matched_rows else pd.DataFrame(columns=[
        "Source Row (Books)", "Source Row (2B)", "GSTIN", "Matched GSTIN",
        "Supplier Name (Books)", "Supplier Name (2B)", "Original Invoice (Books)",
        "Original Invoice (2B)", "Normalized Invoice", "Invoice Date (Books)",
        "Invoice Date (2B)", "Taxable Value (Books)", "Taxable Value (2B)",
        "IGST (Books)", "IGST (2B)", "CGST (Books)", "CGST (2B)", "SGST (Books)",
        "SGST (2B)", "Cess (Books)", "Cess (2B)", "Gross (Books)", "Gross (2B)",
        "Match Confidence (%)", "Matching Stage (Exact / Normalized / Near Match)", "Status", "Remarks"
    ])
    mismatch_df = pd.DataFrame(mismatch_probable_rows) if mismatch_probable_rows else pd.DataFrame(columns=matched_df.columns)
    invoice_mismatch_df = pd.DataFrame(invoice_mismatch_rows) if invoice_mismatch_rows else pd.DataFrame(columns=matched_df.columns)
    duplicate_df = pd.DataFrame(duplicate_rows)

    return matched_df, mismatch_df, invoice_mismatch_df, duplicate_df


def build_unmatched(
    gstr_df: pd.DataFrame,
    books_df: pd.DataFrame,
    gstr_aligned: pd.DataFrame = None,
    books_aligned: pd.DataFrame = None
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Build unmatched datasets and extract original raw rows from final invoice statuses.
    """
    gstr_unmatched = gstr_df[gstr_df["status"] == "NOT_IN_BOOKS"]
    books_unmatched = books_df[books_df["status"] == "NOT_IN_GSTR2B"]
    gstr_out_of_period = gstr_df[gstr_df["status"] == "OUT_OF_PERIOD"]

    only_in_books_rows = []
    for b in books_unmatched.to_dict("records"):
        only_in_books_rows.append({
            "Source Row (Books)": b.get("source_row_num") or "",
            "GSTIN": b["gstin"],
            "Supplier Name": b.get("party_name") or "",
            "Invoice Number": b["invoice_number"],
            "Invoice Date": b["invoice_date"].strftime("%Y-%m-%d") if pd.notna(b["invoice_date"]) else "",
            "Taxable Value": b["taxable_value"],
            "IGST": b["igst"],
            "CGST": b["cgst"],
            "SGST": b["sgst"],
            "Cess": b["cess"],
            "Gross Amount": b["gross_amount"],
            "Status": "Only in Books",
            "Remarks": "Invoice is present in Books but missing from GSTR-2B."
        })

    only_in_gstr_rows = []
    for g in gstr_unmatched.to_dict("records"):
        only_in_gstr_rows.append({
            "Source Row (2B)": g.get("source_row_num") or "",
            "GSTIN": g["gstin"],
            "Supplier Name": g.get("party_name") or "",
            "Invoice Number": g["invoice_number"],
            "Invoice Date": g["invoice_date"].strftime("%Y-%m-%d") if pd.notna(g["invoice_date"]) else "",
            "Taxable Value": g["taxable_value"],
            "IGST": g["igst"],
            "CGST": g["cgst"],
            "SGST": g["sgst"],
            "Cess": g["cess"],
            "Gross Amount": g["gross_amount"],
            "Status": "Only in GSTR-2B",
            "Remarks": "Invoice is present in GSTR-2B but missing from Books."
        })

    out_of_period_rows = []
    for g in gstr_out_of_period.to_dict("records"):
        out_of_period_rows.append({
            "Source Row (2B)": g.get("source_row_num") or "",
            "GSTIN": g["gstin"],
            "Supplier Name": g.get("party_name") or "",
            "Invoice Number": g["invoice_number"],
            "Invoice Date": g["invoice_date"].strftime("%Y-%m-%d") if pd.notna(g["invoice_date"]) else "",
            "Taxable Value": g["taxable_value"],
            "IGST": g["igst"],
            "CGST": g["cgst"],
            "SGST": g["sgst"],
            "Cess": g["cess"],
            "Gross Amount": g["gross_amount"],
            "Status": "Out of Period",
            "Remarks": "Invoice date is outside the reconciliation period."
        })

    only_in_books_df = pd.DataFrame(only_in_books_rows) if only_in_books_rows else pd.DataFrame(columns=[
        "Source Row (Books)", "GSTIN", "Supplier Name", "Invoice Number",
        "Invoice Date", "Taxable Value", "IGST", "CGST", "SGST", "Cess",
        "Gross Amount", "Status", "Remarks"
    ])
    only_in_gstr_df = pd.DataFrame(only_in_gstr_rows) if only_in_gstr_rows else pd.DataFrame(columns=[
        "Source Row (2B)", "GSTIN", "Supplier Name", "Invoice Number",
        "Invoice Date", "Taxable Value", "IGST", "CGST", "SGST", "Cess",
        "Gross Amount", "Status", "Remarks"
    ])
    out_of_period_df = pd.DataFrame(out_of_period_rows) if out_of_period_rows else pd.DataFrame(columns=only_in_gstr_df.columns)

    if gstr_aligned is not None:
        not_in_books_df = gstr_aligned.loc[gstr_unmatched.index].copy()
    else:
        not_in_books_df = gstr_unmatched.copy()

    # Prepared rows, not the raw sheet: Tally's tax columns are named per rate
    # ("Input IGST @ 18%", ...) and RCM journals have no row in the raw sheet
    not_in_gstr_df = books_unmatched.copy()

    return only_in_books_df, only_in_gstr_df, out_of_period_df, not_in_books_df, not_in_gstr_df


def validate_results(
    total_gstr: int,
    total_books: int,
    c_matched: int,
    c_inv_mismatch: int,
    c_mismatch_probable_gstr: int,
    c_mismatch_probable_books: int,
    c_not_in_books: int,
    c_out_of_period: int,
    c_not_in_gstr: int
):
    """
    Validate that the sum of classifications matches the total counts.
    Raises ValueError on failure with a clear diagnosis of discrepancy.
    """
    sum_gstr = c_matched + c_inv_mismatch + c_mismatch_probable_gstr + c_not_in_books + c_out_of_period
    sum_books = c_matched + c_inv_mismatch + c_mismatch_probable_books + c_not_in_gstr

    validation_failed = False
    error_lines = []

    if sum_gstr != total_gstr:
        validation_failed = True
        missing = total_gstr - sum_gstr
        error_lines.append(
            f"GSTR-2B validation failed: Total ({total_gstr}) != Sum of categories ({sum_gstr}). "
            f"Category counts -> Matched: {c_matched}, Invoice Mismatch: {c_inv_mismatch}, "
            f"Mismatch Probable: {c_mismatch_probable_gstr}, Not in Books: {c_not_in_books}, "
            f"Out of Period: {c_out_of_period}. Difference: {missing} invoices."
        )

    if sum_books != total_books:
        validation_failed = True
        missing = total_books - sum_books
        error_lines.append(
            f"Books validation failed: Total ({total_books}) != Sum of categories ({sum_books}). "
            f"Category counts -> Matched: {c_matched}, Invoice Mismatch: {c_inv_mismatch}, "
            f"Mismatch Probable: {c_mismatch_probable_books}, Not in GSTR-2B: {c_not_in_gstr}. "
            f"Difference: {missing} invoices."
        )

    if validation_failed:
        raise ValueError("\n".join(error_lines))


def propagate_gstins(gstr_df: pd.DataFrame, books_df: pd.DataFrame):
    """
    Propagate GSTINs to rows with missing GSTINs based on matching party_name,
    or matching invoice numbers.
    """
    name_to_gstin = {}
    
    # Collect known name -> gstin mappings
    for _, row in gstr_df.iterrows():
        name = str(row.get("party_name") or "").strip().upper()
        gstin = str(row.get("gstin") or "").strip().upper()
        if name and gstin and gstin != "NAN":
            name_to_gstin[name] = gstin
            
    for _, row in books_df.iterrows():
        name = str(row.get("party_name") or "").strip().upper()
        gstin = str(row.get("gstin") or "").strip().upper()
        if name and gstin and gstin != "NAN":
            name_to_gstin[name] = gstin
            
    # Propagate GSTINs to Books rows with empty/NaN gstin
    filled_books_count = 0
    for idx, row in books_df.iterrows():
        gstin = str(row.get("gstin") or "").strip()
        if not gstin or gstin.upper() == "NAN":
            name = str(row.get("party_name") or "").strip().upper()
            if name in name_to_gstin:
                books_df.at[idx, "gstin"] = name_to_gstin[name]
                filled_books_count += 1
                
    # Propagate GSTINs to GSTR rows with empty/NaN gstin (as a fallback)
    filled_gstr_count = 0
    for idx, row in gstr_df.iterrows():
        gstin = str(row.get("gstin") or "").strip()
        if not gstin or gstin.upper() == "NAN":
            name = str(row.get("party_name") or "").strip().upper()
            if name in name_to_gstin:
                gstr_df.at[idx, "gstin"] = name_to_gstin[name]
                filled_gstr_count += 1

    # print(f"GSTIN Propagation: Filled {filled_books_count} missing GSTINs in Books and {filled_gstr_count} in GSTR.")


def reconcile(gstr_df: pd.DataFrame, books_df: pd.DataFrame, gstr_aligned: pd.DataFrame = None, books_aligned: pd.DataFrame = None,
              period=None):
    """
    Run the full reconciliation pipeline using Refined Greedy Row-by-Row Matching.
    """
    start = time.time()
    settings = ReconciliationSettings()

    # Initialize status and match confidence columns
    gstr_df = gstr_df.copy()
    books_df = books_df.copy()
    gstr_df["status"] = "UNPROCESSED"
    books_df["status"] = "UNPROCESSED"
    gstr_df["match_confidence"] = 0
    books_df["match_confidence"] = 0
    for df in (gstr_df, books_df):
        df["pair_id"] = 0
        df["note"] = ""

    # Propagate GSTINs from known name-GSTIN mappings before matching
    propagate_gstins(gstr_df, books_df)

    # Pre-calculate duplicate counts
    gstr_dup_counts, books_dup_counts = detect_duplicates(gstr_df, books_df)

    # Determine date range and assign OUT_OF_PERIOD status
    # The register's printed period wins; otherwise the span of Books dates
    valid_books_dates = books_df["invoice_date"].dropna()
    if period is not None:
        min_date, max_date = period
    elif not valid_books_dates.empty:
        min_date = valid_books_dates.min()
        max_date = valid_books_dates.max()
    else:
        min_date = pd.NaT
        max_date = pd.NaT

    if pd.notna(min_date) and pd.notna(max_date):
        out_of_period_mask = (gstr_df["invoice_date"] < min_date) | (gstr_df["invoice_date"] > max_date)
        gstr_df.loc[out_of_period_mask, "status"] = "OUT_OF_PERIOD"

    # Filter in-period/out-of-period datasets
    gstr_in_period = gstr_df[gstr_df["status"] == "UNPROCESSED"].copy()
    gstr_out_of_period = gstr_df[gstr_df["status"] == "OUT_OF_PERIOD"].copy()

    # Pass the original index to record dicts to update statuses later
    gstr_in_period["orig_index"] = gstr_in_period.index
    books_df["orig_index"] = books_df.index

    # 2. Perform greedy matching
    matched_pairs, matched_gstr_ids, matched_books_ids = perform_matching(gstr_in_period, books_df, settings)

    # 3. Classify matches and update statuses in gstr_df & books_df
    matched_df, mismatch_df, invoice_mismatch_df, duplicate_df = classify_matches(
        matched_pairs, gstr_df, books_df, gstr_dup_counts, books_dup_counts, settings
    )

    # Every row left unpaired is missing from the other side. (A second copy
    # of an invoice number that was already paired also lands here, so it is
    # listed instead of silently dropped.)
    gstr_df.loc[gstr_df["status"] == "UNPROCESSED", "status"] = "NOT_IN_BOOKS"
    books_df.loc[books_df["status"] == "UNPROCESSED", "status"] = "NOT_IN_GSTR2B"

    # Label (only) leftover pairs that agree on everything except GSTIN
    flag_gstin_mismatches(gstr_df, books_df, settings)

    # 5. Diagnostic Logging for every invoice (commented out)
    # print("=== DIAGNOSTIC LOGGING FOR ALL INVOICES ===")
    # for idx, row in gstr_df.iterrows():
    #     match_found = "Yes" if row["status"] in ["MATCHED", "INVOICE_MISMATCH", "MISMATCH_PROBABLE"] else "No"
    #     conf = row.get("match_confidence", 0)
    #     print(f"GSTR Invoice: {row['invoice_number']} | GSTIN: {row['gstin']} | Match Found: {match_found} | Match Confidence: {conf}% | Final Status: {row['status']}")
    #     
    # for idx, row in books_df.iterrows():
    #     match_found = "Yes" if row["status"] in ["MATCHED", "INVOICE_MISMATCH", "MISMATCH_PROBABLE"] else "No"
    #     conf = row.get("match_confidence", 0)
    #     print(f"Books Invoice: {row['invoice_number']} | GSTIN: {row['gstin']} | Match Found: {match_found} | Match Confidence: {conf}% | Final Status: {row['status']}")
    # print("==========================================")

    # Assertions check
    # 1. GSTR: Matched vs Not in Books
    matched_gstr_rows = gstr_df[gstr_df["status"].isin(["MATCHED", "INVOICE_MISMATCH", "MISMATCH_PROBABLE"])]
    not_in_books_rows = gstr_df[gstr_df["status"] == "NOT_IN_BOOKS"]
    
    matched_gstr_ids_set = set(matched_gstr_rows["row_id"])
    not_in_books_ids_set = set(not_in_books_rows["row_id"])
    
    intersect_gstr = matched_gstr_ids_set.intersection(not_in_books_ids_set)
    if intersect_gstr:
        samples = list(intersect_gstr)[:5]
        sample_invoices = gstr_df[gstr_df["row_id"].isin(samples)]["invoice_number"].tolist()
        raise ValueError(f"Reconciliation integrity violation: GSTR invoice(s) {sample_invoices} classified as both Matched and Not in Books.")

    # 2. Books: Matched vs Not in GSTR2B
    matched_books_rows = books_df[books_df["status"].isin(["MATCHED", "INVOICE_MISMATCH", "MISMATCH_PROBABLE"])]
    not_in_gstr_rows = books_df[books_df["status"] == "NOT_IN_GSTR2B"]
    
    matched_books_ids_set = set(matched_books_rows["row_id"])
    not_in_gstr_ids_set = set(not_in_gstr_rows["row_id"])
    
    intersect_books = matched_books_ids_set.intersection(not_in_gstr_ids_set)
    if intersect_books:
        samples = list(intersect_books)[:5]
        sample_invoices = books_df[books_df["row_id"].isin(samples)]["invoice_number"].tolist()
        raise ValueError(f"Reconciliation integrity violation: Books invoice(s) {sample_invoices} classified as both Matched and Not in GSTR-2B.")

    # Assert that no UNPROCESSED rows remain in either GSTR or Books dataframes
    unprocessed_gstr_count = len(gstr_df[gstr_df["status"] == "UNPROCESSED"])
    unprocessed_books_count = len(books_df[books_df["status"] == "UNPROCESSED"])
    if unprocessed_gstr_count > 0 or unprocessed_books_count > 0:
        raise ValueError(
            f"Reconciliation Bug: {unprocessed_gstr_count} unprocessed GSTR rows and "
            f"{unprocessed_books_count} unprocessed Books rows remain after reconciliation."
        )

    # 4. Build unmatched datasets from statuses
    only_in_books_df, only_in_gstr_df, out_of_period_df, not_in_books_df, not_in_gstr_df = build_unmatched(
        gstr_df, books_df, gstr_aligned, books_aligned
    )

    # 5. Build summary
    elapsed = time.time() - start
    summary = build_summary(
        gstr_df[gstr_df["status"] != "OUT_OF_PERIOD"], books_df, matched_df, mismatch_df, invoice_mismatch_df, duplicate_df,
        matched_gstr_ids, matched_books_ids, elapsed
    )

    # 6. Validate results using status counts
    validate_results(
        len(gstr_df),
        len(books_df),
        len(gstr_df[gstr_df["status"] == "MATCHED"]),
        len(gstr_df[gstr_df["status"] == "INVOICE_MISMATCH"]),
        len(gstr_df[gstr_df["status"] == "MISMATCH_PROBABLE"]),
        len(books_df[books_df["status"] == "MISMATCH_PROBABLE"]),
        len(gstr_df[gstr_df["status"] == "NOT_IN_BOOKS"]),
        len(gstr_df[gstr_df["status"] == "OUT_OF_PERIOD"]),
        len(books_df[books_df["status"] == "NOT_IN_GSTR2B"])
    )

    return {
        "matched": matched_df,
        "mismatch_probable": mismatch_df,
        "invoice_mismatch": invoice_mismatch_df,
        "duplicate": duplicate_df,
        "only_in_books": only_in_books_df,
        "only_in_gstr": only_in_gstr_df,
        "out_of_period": out_of_period_df,
        "not_in_books": not_in_books_df,
        "not_in_gstr": not_in_gstr_df,
        "summary": summary,
        "gstr_rows": gstr_df,
        "books_rows": books_df,
    }

