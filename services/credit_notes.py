"""
credit_notes.py

Credit notes and ineligible ITC, handled outside the invoice-matching engine.

* Credit notes (2B "Credit note" / Books "Debit Note" or "Purchase Return"
  vouchers, or any row with negative amounts) are split off before invoice
  matching and reconciled against each other here, producing the CR DR sheet.
* Ineligible ITC is not derivable from the data; it is read from the REMARK
  column of the 2B file (the accountant's "INELIGIBLE" tag) and applied to
  2B invoices that are not in Books.
"""

import pandas as pd

TAX_FIELDS = ["igst", "cgst", "sgst", "cess"]
AMOUNT_FIELDS = ["taxable_value"] + TAX_FIELDS + ["gross_amount"]

# Document-type / voucher-type text that marks a credit note.
# 2B: a note of type "Credit note". Books (Tally): a "Debit Note" voucher or
# "Purchase Return" is the supplier's credit note for us.
_GSTR_CN_TYPE = r"credit|\bcdn\b|\bcn\b|\bcrn\b"
_BOOKS_CN_TYPE = r"credit|debit\s*note|purchase\s*return|return|\bcdn\b|\bcn\b|\bdn\b"

NOT_IN_BOOKS = "NOT_IN_BOOKS"
NOT_IN_GSTR2B = "NOT_IN_GSTR2B"
MATCHED = "MATCHED"

CN_DATE_WINDOW_DAYS = 7
CN_AMOUNT_TOLERANCE = 1.0
INELIGIBLE = "INELIGIBLE"


def credit_note_mask(df: pd.DataFrame, source: str) -> pd.Series:
    """Rows that are credit notes: by document/voucher type, or negative amounts."""
    mask = pd.Series(False, index=df.index)
    if df.empty:
        return mask

    pattern = _GSTR_CN_TYPE if source == "GSTR" else _BOOKS_CN_TYPE
    if "document_type" in df.columns:
        mask |= df["document_type"].astype(str).str.contains(pattern, case=False, regex=True, na=False)

    for col in ["taxable_value", "igst", "cgst", "sgst", "cess"]:
        if col in df.columns:
            mask |= pd.to_numeric(df[col], errors="coerce").fillna(0.0) < 0
    return mask


def split_credit_notes(df: pd.DataFrame, source: str):
    """Returns (invoices, credit_notes). Credit notes carry positive amounts."""
    mask = credit_note_mask(df, source)
    notes = df[mask].copy()
    for col in AMOUNT_FIELDS:
        if col in notes.columns:
            notes[col] = notes[col].abs()
    return df[~mask], notes


def _tax_total(row) -> float:
    return sum(float(row[f] or 0.0) for f in TAX_FIELDS)


def _is_pair(g, b) -> bool:
    if g["gstin"] != b["gstin"]:
        return False
    if abs(_tax_total(g) - _tax_total(b)) > CN_AMOUNT_TOLERANCE:
        return False
    if abs(float(g["taxable_value"]) - float(b["taxable_value"])) > CN_AMOUNT_TOLERANCE:
        return False
    if pd.notna(g["invoice_date"]) and pd.notna(b["invoice_date"]):
        return abs((g["invoice_date"] - b["invoice_date"]).days) <= CN_DATE_WINDOW_DAYS
    return True


def reconcile_credit_notes(gstr_cn: pd.DataFrame, books_cn: pd.DataFrame):
    """
    Pair 2B credit notes with Books credit notes on GSTIN + amounts + date
    (note numbers differ between the supplier and the ledger, so they are not
    used). Returns the two frames with `status` set to MATCHED, NOT_IN_BOOKS
    (2B only) or NOT_IN_GSTR2B (Books only).
    """
    gstr_cn = gstr_cn.copy()
    books_cn = books_cn.copy()
    gstr_cn["status"] = NOT_IN_BOOKS
    books_cn["status"] = NOT_IN_GSTR2B
    for df in (gstr_cn, books_cn):
        df["note"] = ""
        df["pair_id"] = 0

    free_books = dict(books_cn.to_dict("index"))
    pair_id = 0
    for g_idx, g in gstr_cn.to_dict("index").items():
        hit = next((b_idx for b_idx, b in free_books.items() if _is_pair(g, b)), None)
        if hit is None:
            continue
        pair_id += 1
        del free_books[hit]
        gstr_cn.at[g_idx, "status"] = MATCHED
        books_cn.at[hit, "status"] = MATCHED
        gstr_cn.at[g_idx, "pair_id"] = pair_id
        books_cn.at[hit, "pair_id"] = pair_id

    sort_cols = [c for c in ["invoice_date", "gstin"] if c in gstr_cn.columns]
    return gstr_cn.sort_values(sort_cols), books_cn.sort_values(sort_cols)


def mark_ineligible(gstr_rows: pd.DataFrame) -> pd.Series:
    """
    Tag 2B invoices that are not in Books and are not claimable. Not claimable
    means either the accountant's REMARK says so ("INELIGIBLE", the misspelling
    "INELIGBLE", "NOT ELIGIBLE", "BLOCKED" or a bare "NO"), or, when the file
    has no such remark, the portal's own ITC flag is "NO". Mutates `gstr_rows`
    and returns the boolean mask of rows that were re-tagged.
    """
    flagged = gstr_rows["status"] == NOT_IN_BOOKS
    not_claimable = pd.Series(False, index=gstr_rows.index)
    if "remark" in gstr_rows.columns:
        not_claimable |= gstr_rows["remark"].astype(str).str.contains(
            r"inelig|not\s*elig|blocked|^\s*no\s*$", case=False, regex=True, na=False
        )
    if "itc" in gstr_rows.columns:
        not_claimable |= gstr_rows["itc"].astype(str).str.strip().str.upper().eq("NO")
    flagged &= not_claimable
    gstr_rows.loc[flagged, "status"] = INELIGIBLE
    return flagged


def tax_totals(df: pd.DataFrame) -> dict:
    out = {f: round(float(pd.to_numeric(df[f], errors="coerce").fillna(0.0).sum()), 2)
           if (df is not None and f in df.columns) else 0.0 for f in TAX_FIELDS}
    out["total"] = round(sum(out[f] for f in TAX_FIELDS), 2)
    return out
