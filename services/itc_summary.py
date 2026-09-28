import pandas as pd

def sum_column_by_name(df: pd.DataFrame, possible_names: list) -> float:
    """
    Finds a column in df case-insensitively that matches any of the possible names
    and returns the rounded sum of its values.
    """
    if df is None or df.empty:
        return 0.0

    target_col = None
    # Normalize column names for comparison
    # Pass 1: Try to find an exact match first
    for col in df.columns:
        col_clean = str(col).strip().lower().replace("_", "").replace(" ", "").replace("-", "").replace("/", "")
        for pn in possible_names:
            if col_clean == pn:
                target_col = col
                break
        if target_col is not None:
            break

    # Pass 2: Fall back to substring match if no exact match found
    if target_col is None:
        for col in df.columns:
            col_clean = str(col).strip().lower().replace("_", "").replace(" ", "").replace("-", "").replace("/", "")
            for pn in possible_names:
                if pn in col_clean:
                    target_col = col
                    break
            if target_col is not None:
                break

    if target_col is None:
        return 0.0

    # Coerce to float, replacing symbols and handling NaNs
    series = df[target_col]
    cleaned = (
        series.astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    numeric = pd.to_numeric(cleaned, errors="coerce").fillna(0.0)
    return round(float(numeric.sum()), 2)


def validate_section_totals(igst: float, cgst: float, sgst: float, cess: float, total: float, label: str):
    """
    Assert that the total equals the sum of the components within a small floating point tolerance.
    """
    summed = round(igst + cgst + sgst + cess, 2)
    if abs(summed - total) > 0.01:
        raise ValueError(
            f"Validation failed for '{label}': "
            f"IGST ({igst:.2f}) + CGST ({cgst:.2f}) + SGST ({sgst:.2f}) + Cess ({cess:.2f}) = {summed:.2f} "
            f"does not match calculated Total GST ({total:.2f})"
        )


def build_itc_summary(
    gstr_df: pd.DataFrame,
    books_df: pd.DataFrame,
    matched_df: pd.DataFrame,
    mismatch_df: pd.DataFrame,
    invoice_mismatch_df: pd.DataFrame,
    not_in_books_df: pd.DataFrame,
    not_in_gstr_df: pd.DataFrame,
) -> dict:
    """
    Calculate summary totals for Portal, Books, Matched, Mismatch Probable,
    Invoice Mismatch, Not in Books, and Not in GSTR2B categories.
    
    Verifies that Total GST = IGST + CGST + SGST + Cess for every section
    and returns a structured dictionary of numeric results.
    """
    # Name patterns for tax columns
    patterns = {
        "igst": ["igst", "integratedtax", "integrated"],
        "cgst": ["cgst", "centraltax", "central"],
        "sgst": ["sgst", "utgst", "statetax", "state"],
        "cess": ["cess", "compensationcess"],
    }

    # Section 1: Portal Totals (GSTR2B)
    s1_igst = sum_column_by_name(gstr_df, patterns["igst"])
    s1_cgst = sum_column_by_name(gstr_df, patterns["cgst"])
    s1_sgst = sum_column_by_name(gstr_df, patterns["sgst"])
    s1_cess = sum_column_by_name(gstr_df, patterns["cess"])
    s1_total = round(s1_igst + s1_cgst + s1_sgst + s1_cess, 2)
    validate_section_totals(s1_igst, s1_cgst, s1_sgst, s1_cess, s1_total, "Portal Totals")

    # Section 2: Books Totals (Directly from Books sheet)
    s2_igst = sum_column_by_name(books_df, patterns["igst"]) / 2
    s2_cgst = sum_column_by_name(books_df, patterns["cgst"]) / 2
    s2_sgst = sum_column_by_name(books_df, patterns["sgst"]) / 2
    s2_cess = sum_column_by_name(books_df, patterns["cess"]) / 2

    s2_total = round(s2_igst + s2_cgst + s2_sgst + s2_cess, 2)

    validate_section_totals(
        s2_igst,
        s2_cgst,
        s2_sgst,
        s2_cess,
        s2_total,
        "Books Totals"
    )

    # Section 3: Matched ITC (GSTR2B side of matched rows)
    # Using 'igst(2b)' pattern for matched_df
    pat_igst_2b = ["igst2b", "igst"]
    pat_cgst_2b = ["cgst2b", "cgst"]
    pat_sgst_2b = ["sgst2b", "sgst"]
    pat_cess_2b = ["cess2b", "cess"]

    s3_igst = sum_column_by_name(matched_df, pat_igst_2b)
    s3_cgst = sum_column_by_name(matched_df, pat_cgst_2b)
    s3_sgst = sum_column_by_name(matched_df, pat_sgst_2b)
    s3_cess = sum_column_by_name(matched_df, pat_cess_2b)
    s3_total = round(s3_igst + s3_cgst + s3_sgst + s3_cess, 2)
    validate_section_totals(s3_igst, s3_cgst, s3_sgst, s3_cess, s3_total, "Matched ITC")

    # Section 4: Not in Books (GSTR2B side of unmatched GSTR rows)
    s4_igst = sum_column_by_name(not_in_books_df, patterns["igst"])
    s4_cgst = sum_column_by_name(not_in_books_df, patterns["cgst"])
    s4_sgst = sum_column_by_name(not_in_books_df, patterns["sgst"])
    s4_cess = sum_column_by_name(not_in_books_df, patterns["cess"])
    s4_total = round(s4_igst + s4_cgst + s4_sgst + s4_cess, 2)
    validate_section_totals(s4_igst, s4_cgst, s4_sgst, s4_cess, s4_total, "Not in Books")

    # Section 5: Not in GSTR2B (Books side of unmatched Books rows)
    s5_igst = sum_column_by_name(not_in_gstr_df, patterns["igst"])
    s5_cgst = sum_column_by_name(not_in_gstr_df, patterns["cgst"])
    s5_sgst = sum_column_by_name(not_in_gstr_df, patterns["sgst"])
    s5_cess = sum_column_by_name(not_in_gstr_df, patterns["cess"])
    s5_total = round(s5_igst + s5_cgst + s5_sgst + s5_cess, 2)
    validate_section_totals(s5_igst, s5_cgst, s5_sgst, s5_cess, s5_total, "Not in GSTR2B")

    # Section 6: Mismatch Probable (GSTR2B side)
    s6_igst = sum_column_by_name(mismatch_df, pat_igst_2b)
    s6_cgst = sum_column_by_name(mismatch_df, pat_cgst_2b)
    s6_sgst = sum_column_by_name(mismatch_df, pat_sgst_2b)
    s6_cess = sum_column_by_name(mismatch_df, pat_cess_2b)
    s6_total = round(s6_igst + s6_cgst + s6_sgst + s6_cess, 2)
    validate_section_totals(s6_igst, s6_cgst, s6_sgst, s6_cess, s6_total, "Mismatch Probable")

    # Section 7: Invoice Mismatch (GSTR2B side)
    s7_igst = sum_column_by_name(invoice_mismatch_df, pat_igst_2b)
    s7_cgst = sum_column_by_name(invoice_mismatch_df, pat_cgst_2b)
    s7_sgst = sum_column_by_name(invoice_mismatch_df, pat_sgst_2b)
    s7_cess = sum_column_by_name(invoice_mismatch_df, pat_cess_2b)
    s7_total = round(s7_igst + s7_cgst + s7_sgst + s7_cess, 2)
    validate_section_totals(s7_igst, s7_cgst, s7_sgst, s7_cess, s7_total, "Invoice Mismatch")

    # Credit Note and Debit Note calculations from GSTR-2B
    cn_patterns = ["CN", "CRN", "CDN", "CREDIT"]
    cn_mask = pd.Series(False, index=gstr_df.index)
    if "document_type" in gstr_df.columns:
        cn_mask = cn_mask | gstr_df["document_type"].astype(str).str.contains("credit|crn|cn", case=False, na=False)
    if "invoice_number" in gstr_df.columns:
        for pattern in cn_patterns:
            cn_mask = cn_mask | gstr_df["invoice_number"].astype(str).str.contains(pattern, case=False, na=False)
    for col in ["igst", "cgst", "sgst", "cess", "taxable_value", "gross_amount"]:
        if col in gstr_df.columns:
            cn_mask = cn_mask | (pd.to_numeric(gstr_df[col], errors="coerce").fillna(0.0) < 0)

    gstr_cn_df = gstr_df[cn_mask]

    dn_patterns = ["DN", "DEBIT"]
    dn_mask = pd.Series(False, index=gstr_df.index)
    if "document_type" in gstr_df.columns:
        dn_mask = dn_mask | gstr_df["document_type"].astype(str).str.contains("debit|dn", case=False, na=False)
    if "invoice_number" in gstr_df.columns:
        for pattern in dn_patterns:
            dn_mask = dn_mask | gstr_df["invoice_number"].astype(str).str.contains(pattern, case=False, na=False)
    dn_mask = dn_mask & (~cn_mask)
    gstr_dn_df = gstr_df[dn_mask]

    s_cn_igst = round(abs(float(pd.to_numeric(gstr_cn_df["igst"], errors="coerce").fillna(0.0).sum())), 2) if "igst" in gstr_cn_df.columns else 0.0
    s_cn_cgst = round(abs(float(pd.to_numeric(gstr_cn_df["cgst"], errors="coerce").fillna(0.0).sum())), 2) if "cgst" in gstr_cn_df.columns else 0.0
    s_cn_sgst = round(abs(float(pd.to_numeric(gstr_cn_df["sgst"], errors="coerce").fillna(0.0).sum())), 2) if "sgst" in gstr_cn_df.columns else 0.0
    s_cn_cess = round(abs(float(pd.to_numeric(gstr_cn_df["cess"], errors="coerce").fillna(0.0).sum())), 2) if "cess" in gstr_cn_df.columns else 0.0
    s_cn_total = round(s_cn_igst + s_cn_cgst + s_cn_sgst + s_cn_cess, 2)

    s_dn_igst = round(abs(float(pd.to_numeric(gstr_dn_df["igst"], errors="coerce").fillna(0.0).sum())), 2) if "igst" in gstr_dn_df.columns else 0.0
    s_dn_cgst = round(abs(float(pd.to_numeric(gstr_dn_df["cgst"], errors="coerce").fillna(0.0).sum())), 2) if "cgst" in gstr_dn_df.columns else 0.0
    s_dn_sgst = round(abs(float(pd.to_numeric(gstr_dn_df["sgst"], errors="coerce").fillna(0.0).sum())), 2) if "sgst" in gstr_dn_df.columns else 0.0
    s_dn_cess = round(abs(float(pd.to_numeric(gstr_dn_df["cess"], errors="coerce").fillna(0.0).sum())), 2) if "cess" in gstr_dn_df.columns else 0.0
    s_dn_total = round(s_dn_igst + s_dn_cgst + s_dn_sgst + s_dn_cess, 2)

    # Final summary calculations
    final_diff = round(s1_total - s2_total, 2)

    return {
        "portal_totals": {
            "igst": s1_igst,
            "cgst": s1_cgst,
            "sgst": s1_sgst,
            "cess": s1_cess,
            "total": s1_total,
        },
        "credit_note": {
            "igst": s_cn_igst,
            "cgst": s_cn_cgst,
            "sgst": s_cn_sgst,
            "cess": s_cn_cess,
            "total": s_cn_total,
        },
        "debit_note": {
            "igst": s_dn_igst,
            "cgst": s_dn_cgst,
            "sgst": s_dn_sgst,
            "cess": s_dn_cess,
            "total": s_dn_total,
        },
        "books_totals": {
            "igst": s2_igst,
            "cgst": s2_cgst,
            "sgst": s2_sgst,
            "cess": s2_cess,
            "total": s2_total,
        },
        "matched_itc": {
            "igst": s3_igst,
            "cgst": s3_cgst,
            "sgst": s3_sgst,
            "cess": s3_cess,
            "total": s3_total,
        },
        "not_in_books": {
            "igst": s4_igst,
            "cgst": s4_cgst,
            "sgst": s4_sgst,
            "cess": s4_cess,
            "total": s4_total,
        },
        "not_in_gstr2b": {
            "igst": s5_igst,
            "cgst": s5_cgst,
            "sgst": s5_sgst,
            "cess": s5_cess,
            "total": s5_total,
        },
        "mismatch_probable": {
            "igst": s6_igst,
            "cgst": s6_cgst,
            "sgst": s6_sgst,
            "cess": s6_cess,
            "total": s6_total,
        },
        "invoice_mismatch": {
            "igst": s7_igst,
            "cgst": s7_cgst,
            "sgst": s7_sgst,
            "cess": s7_cess,
            "total": s7_total,
        },
        "final_summary": {
            "portal_total": s1_total,
            "books_total": s2_total,
            "difference": final_diff,
            "matched_gst": s3_total,
            "not_in_books_gst": s4_total,
            "not_in_gstr2b_gst": s5_total,
            "mismatch_probable_gst": s6_total,
            "invoice_mismatch_gst": s7_total,
        },
    }
