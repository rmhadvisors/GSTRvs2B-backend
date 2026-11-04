"""
journal.py

Reverse-charge (RCM) input tax booked by Tally journal vouchers. A journal has
no supplier invoice number, so each one is paired with the 2B invoice from the
same supplier, month and tax amount, and takes that invoice's number and
values so the normal matching engine can match them. Journals with no 2B
partner stay as Books-only rows ("JV-<voucher no>").
"""

import pandas as pd

TAX_TOLERANCE = 1.0


def attach_journal_rcm(journal_df: pd.DataFrame, gstr_df: pd.DataFrame, books_df: pd.DataFrame) -> pd.DataFrame:
    """
    `journal_df` and `gstr_df` must already be through prepare_dataframe.
    Returns journal rows ready to be appended to `books_df`.
    """
    if journal_df is None or journal_df.empty:
        return journal_df

    journal_df = journal_df.copy()
    taken = set(zip(books_df["gstin"], books_df["invoice_number_norm"]))
    free = {
        i: g for i, g in gstr_df.to_dict("index").items()
        if (g["gstin"], g["invoice_number_norm"]) not in taken
    }

    for j_idx, j in journal_df.to_dict("index").items():
        best, best_diff = None, None
        for g_idx, g in free.items():
            if g["gstin"] != j["gstin"] or pd.isna(g["invoice_date"]) or pd.isna(j["invoice_date"]):
                continue
            if (g["invoice_date"].year, g["invoice_date"].month) != (j["invoice_date"].year, j["invoice_date"].month):
                continue
            diffs = [abs(g[f] - j[f]) for f in ("igst", "cgst", "sgst")]
            if max(diffs) > TAX_TOLERANCE:
                continue
            if best_diff is None or sum(diffs) < best_diff:
                best, best_diff = g_idx, sum(diffs)

        if best is None:
            journal_df.at[j_idx, "invoice_number"] = f"JV-{j['voucher_no']}"
            journal_df.at[j_idx, "invoice_number_norm"] = f"JV{j['voucher_no']}"
            continue

        g = free.pop(best)
        for field in ("invoice_number", "invoice_number_norm", "invoice_date", "invoice_date_str",
                      "taxable_value", "gross_amount"):
            journal_df.at[j_idx, field] = g[field]

    journal_df["document_type"] = "Journal"
    return journal_df
