"""
column_mapper.py

Maps arbitrary/varied Excel column headers (from GSTR-2B or Books files)
onto a fixed set of standard internal field names, so the rest of the
pipeline never has to care what the source file called a column.

Uses exact alias matching first, then falls back to fuzzy header matching
(RapidFuzz) for headers that don't exactly match a known alias.
"""

import re
import pandas as pd
from rapidfuzz import fuzz, process

from services.normalizer import normalize_amount_series

# Standard internal field name -> list of header aliases we expect to see
# in real-world GSTR-2B exports and purchase-register / books exports.
# Aliases are matched case-insensitively after stripping punctuation.
PRIMARY_COLUMN_ALIASES = {
    "gstin": [
        "gstin", "gstin uin", "supplier gstin", "vendor gstin", "ctin", "ctin uin",
        "party gstin", "supplier's gstin", "vendor's gstin", "supplier gst",
        "vendor gst", "party gst", "supplier_gstin", "vendor_gstin", "customer gstin",
        "gstin of supplier",
    ],
    "party_name": [
        "supplier name", "vendor name", "party name", "trade name", "legal name", "trade/legal name",
        "name of supplier", "name of vendor", "customer name", "supplier_name", "vendor_name",
    ],
    "invoice_number": [
        "invoice number", "invoice no", "invoice no.", "inv no", "inv no.",
        "invoice #", "invoice num", "invoice id", "invoice_id", "bill_num",
        "supplier invoice no", "supplier invoice number",
        "note number", "note no", "credit note number", "credit note no",
    ],
    "invoice_date": [
        "invoice date", "inv date", "bill date", "voucher date", "doc date",
        "document date", "invoice dt", "inv dt", "bill dt", "voucher dt", "doc dt",
        "invoice_date", "voucher_date", "bill_date", "note date",
    ],
    "taxable_value": [
        "taxable value", "taxable amount", "taxable amt", "taxable val",
        "assessable value", "taxable_amount", "taxable_value", "taxable amount (rs.)",
        "taxable val (rs.)", "purchase a/c", "purchase account", "purchase value",
        "purchase amt", "purchase", "taxable value (rs.)",
    ],
    "cgst": [
        "cgst", "cgst amount", "cgst amt", "cgst_amount", "cgst_amt", "cgst amount (rs.)", "cgst_amount_(rs.)",
        "input cgst", "cgst tax", "input cgst 9", "input cgst 14", "input cgst 6", "input cgst 2.5", "input cgst 1.5",
        "cgst 9", "cgst 14", "cgst 6", "cgst 2.5", "cgst 1.5",
    ],
    "sgst": [
        "sgst", "sgst amount", "sgst amt", "utgst", "state/ut tax", "sgst_amount", "sgst_amt", "sgst amount (rs.)", "sgst_amount_(rs.)",
        "input sgst", "sgst tax", "input sgst 9", "input sgst 14", "input sgst 6", "input sgst 2.5", "input sgst 1.5",
        "sgst 9", "sgst 14", "sgst 6", "sgst 2.5", "sgst 1.5",
    ],
    "igst": [
        "igst", "igst amount", "igst amt", "igst_amount", "igst_amt", "igst amount (rs.)", "igst_amount_(rs.)",
        "input igst", "igst tax", "input igst 18", "input igst 28", "input igst 12", "input igst 5", "input igst 3",
        "igst 18", "igst 28", "igst 12", "igst 5", "igst 3",
    ],
    "cess": [
        "cess", "cess amount", "cess amt", "cess_amount", "cess_amt", "cess amount (rs.)", "cess_amount_(rs.)",
        "input cess", "cess tax",
    ],
    "gross_amount": [
        "gross amount", "invoice value", "invoice total", "total invoice value",
        "total value", "total amount", "invoice amount", "gross value",
        "bill amount", "invoice value (rs.)", "gross amount (rs.)", "total amount (rs.)",
        "invoice_value_(rs.)", "gross_amount_(rs.)", "total_amount_(rs.)", "gross total",
        "note value",
    ],
    "document_type": [
        "document type", "doc type", "invoice type", "type of document",
        "voucher type", "vch type", "note type",
    ],
}

SECONDARY_COLUMN_ALIASES = {
    "gstin": ["gst no", "gst number", "gstin of supplier", "gstin 2b", "gstin books", "gst"],
    "party_name": ["supplier", "vendor", "name", "party", "particulars", "particular", "partaclur"],
    "invoice_number": [
        "bill no", "bill number", "voucher no", "doc no", "document no", "document number",
        "voucher number", "doc number", "ref no", "reference no", "reference number",
        "doc_no", "voucher_no", "invoice 2b", "invoice books",
    ],
    "invoice_date": ["date", "date 2b", "date books"],
    "taxable_value": ["taxable", "taxable 2b", "taxable books"],
    "cgst": ["central tax", "cgst 2b", "cgst books"],
    "sgst": ["state tax", "sgst 2b", "sgst books"],
    "igst": ["integrated tax", "igst 2b", "igst books"],
    "cess": ["compensation cess", "cess 2b", "cess books"],
    "gross_amount": ["total", "gross 2b", "gross books"],
    "document_type": [],
}

def _clean_header(header: str) -> str:
    """Lowercase, strip, and collapse whitespace/punctuation/slashes for matching."""
    text = str(header).strip().lower()
    # Currency markers like "(₹)" / "(rs.)" carry no meaning for mapping
    text = re.sub(r"\(\s*(₹|rs\.?)\s*\)|₹", " ", text)
    text = re.sub(r"[_\-\.\/\\#@%()']+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


# Build flat lookup dictionaries, keyed by the cleaned alias so that lookups
# with _clean_header(column) hit regardless of the alias's punctuation.
_PRIMARY_ALIAS_LOOKUP = {}
for _field, _aliases in PRIMARY_COLUMN_ALIASES.items():
    for _alias in _aliases:
        _PRIMARY_ALIAS_LOOKUP[_clean_header(_alias)] = _field

_SECONDARY_ALIAS_LOOKUP = {}
for _field, _aliases in SECONDARY_COLUMN_ALIASES.items():
    for _alias in _aliases:
        _SECONDARY_ALIAS_LOOKUP[_clean_header(_alias)] = _field

_ALIAS_LOOKUP = {**_PRIMARY_ALIAS_LOOKUP, **_SECONDARY_ALIAS_LOOKUP}


def count_header_matches(headers, fuzzy_threshold: int = 82) -> int:
    """Count how many of `headers` look like a known column alias."""
    match_count = 0
    all_alias_texts = list(_ALIAS_LOOKUP.keys())
    for col in headers:
        if pd.isna(col) or not str(col).strip():
            continue
        cleaned = _clean_header(str(col))
        if cleaned in _ALIAS_LOOKUP:
            match_count += 1
            continue
        best = process.extractOne(cleaned, all_alias_texts, scorer=fuzz.token_sort_ratio)
        if best and best[1] >= fuzzy_threshold:
            match_count += 1
    return match_count


def _combine_header_rows(upper, lower) -> list:
    """
    Merge a two-row header (e.g. GSTR-2B portal: "Invoice Details" above
    "Invoice number"): the lower row's label wins where present, otherwise
    the upper row's label is kept.
    """
    return [
        lo if not pd.isna(lo) and str(lo).strip() else up
        for up, lo in zip(upper, lower)
    ]


_TALLY_TAX_RE = re.compile(r"\b(igst|cgst|sgst|utgst|cess)\b")


def collapse_tally_ledgers(df):
    """
    Tally purchase registers list one column per ledger after "Gross Total"
    (Purchase A/c (18%), Freight Charges, Input CGST @ 9%, Input CGST @ 6%,
    Round Off, ...). Sum them into single Taxable Value / IGST / CGST / SGST /
    Cess columns so mapping sees one column per field.

    Taxable value = every ledger column that is not a tax, round-off or
    TDS/TCS column. Single-letter helper columns (T / I / C / S / R) that
    are sometimes added by hand are dropped.
    """
    cleaned = [_clean_header(c) for c in df.columns]
    if "gross total" not in cleaned:
        return df

    start = cleaned.index("gross total") + 1
    taxable_cols, drop_cols = [], []
    tax_cols = {"igst": [], "cgst": [], "sgst": [], "cess": []}

    for col, clean in zip(df.columns[start:], cleaned[start:]):
        if col == "source_row_num":
            continue
        drop_cols.append(col)
        match = _TALLY_TAX_RE.search(clean)
        if len(clean) <= 1 or "round" in clean or re.search(r"\b(tds|tcs)\b", clean):
            continue
        if match:
            head = "sgst" if match.group(1) == "utgst" else match.group(1)
            tax_cols[head].append(col)
        else:
            taxable_cols.append(col)

    def total(cols):
        if not cols:
            return pd.Series(0.0, index=df.index)
        return sum(normalize_amount_series(df[c]) for c in cols).round(2)

    out = df.drop(columns=drop_cols)
    out["Taxable Value"] = total(taxable_cols)
    out["IGST"] = total(tax_cols["igst"])
    out["CGST"] = total(tax_cols["cgst"])
    out["SGST"] = total(tax_cols["sgst"])
    out["Cess"] = total(tax_cols["cess"])
    return out


def align_header_row(df, fuzzy_threshold: int = 82):
    """
    Check if the current df.columns or one of the first few rows of df
    contains the actual header columns (by counting alias matches).

    Returns (aligned_df, header_row_index_or_none)
    """
    def count_matches(headers) -> int:
        return count_header_matches(headers, fuzzy_threshold)

    best_row_idx = -1
    best_matches = count_matches(df.columns)

    # Check the first 25 rows to see if any has more matching columns
    for idx in range(min(25, len(df))):
        matches = count_matches(df.iloc[idx])
        if matches > best_matches:
            best_matches = matches
            best_row_idx = idx

    if best_row_idx != -1:
        # Promote row best_row_idx to columns, merging in the row above or
        # below when the header is split over two rows
        new_cols = df.iloc[best_row_idx].tolist()
        data_start = best_row_idx + 1
        if best_row_idx > 0:
            combined = _combine_header_rows(df.iloc[best_row_idx - 1].tolist(), new_cols)
            if count_matches(combined) > best_matches:
                new_cols, best_matches = combined, count_matches(combined)
        if best_row_idx + 1 < len(df):
            combined = _combine_header_rows(new_cols, df.iloc[best_row_idx + 1].tolist())
            if count_matches(combined) > best_matches:
                new_cols, data_start = combined, best_row_idx + 2

        # Ensure column names are strings and handle empty/NaNs
        new_cols = [str(c).strip() if not pd.isna(c) else f"unnamed_{i}" for i, c in enumerate(new_cols)]

        # Slice DataFrame
        new_df = df.iloc[data_start:].copy()
        new_df.columns = new_cols
        # DataFrame index i corresponds to Excel row i + 2 (since row 1 is DataFrame columns)
        new_df["source_row_num"] = new_df.index + 2
        return new_df.reset_index(drop=True), best_row_idx

    df_copy = df.copy()
    df_copy["source_row_num"] = df_copy.index + 2
    return df_copy, None



def map_columns(df, fuzzy_threshold: int = 82, source_label: str = None):
    """
    Rename the columns of `df` to standard internal field names wherever
    a confident mapping can be found. Columns that can't be mapped are
    left as-is (with a cleaned name) so no data is silently dropped.

    Returns (renamed_df, mapping_report) where mapping_report is a dict
    of original_header -> matched_standard_field (or None).
    """
    df, _ = align_header_row(df, fuzzy_threshold)
    df = collapse_tally_ledgers(df)

    rename_map = {}
    mapping_report = {}
    used_fields = set()

    all_alias_texts = list(_ALIAS_LOOKUP.keys())

    # Pass 1: Match strong/primary aliases first
    for original_col in df.columns:
        cleaned = _clean_header(original_col)

        # Skip cross-source columns if we have a source label
        if source_label == "GSTR-2B" and ("books" in cleaned or "book" in cleaned):
            continue
        if source_label == "Books" and ("2b" in cleaned or "2 b" in cleaned):
            continue

        if cleaned in _PRIMARY_ALIAS_LOOKUP:
            field = _PRIMARY_ALIAS_LOOKUP[cleaned]
            if field not in used_fields:
                rename_map[original_col] = field
                mapping_report[original_col] = field
                used_fields.add(field)

    # Pass 2: Match secondary aliases and fuzzy match for any unmapped fields
    for original_col in df.columns:
        if original_col in rename_map:
            continue
        cleaned = _clean_header(original_col)

        # Skip cross-source columns if we have a source label
        if source_label == "GSTR-2B" and ("books" in cleaned or "book" in cleaned):
            continue
        if source_label == "Books" and ("2b" in cleaned or "2 b" in cleaned):
            continue

        # Secondary match
        if cleaned in _SECONDARY_ALIAS_LOOKUP:
            field = _SECONDARY_ALIAS_LOOKUP[cleaned]
            if field not in used_fields:
                rename_map[original_col] = field
                mapping_report[original_col] = field
                used_fields.add(field)
                continue

        # Fuzzy match
        best = process.extractOne(cleaned, all_alias_texts, scorer=fuzz.token_sort_ratio)
        if best and best[1] >= fuzzy_threshold:
            field = _ALIAS_LOOKUP[best[0]]
            if field not in used_fields:
                rename_map[original_col] = field
                mapping_report[original_col] = field
                used_fields.add(field)
                continue

    # Pass 3: Fallback and unique-ify all final names to prevent duplicate name errors
    final_rename_map = {}
    existing_names = set()
    for original_col in df.columns:
        if original_col in rename_map:
            val = rename_map[original_col]
        else:
            cleaned = _clean_header(original_col)
            val = cleaned.replace(" ", "_")
            mapping_report[original_col] = None

        base_val = val
        counter = 1
        while val in existing_names:
            val = f"{base_val}_{counter}"
            counter += 1
        final_rename_map[original_col] = val
        existing_names.add(val)

    renamed_df = df.rename(columns=final_rename_map)
    return renamed_df, mapping_report


def ensure_required_columns(df, required_fields, source_label):
    """
    Raise a clear, actionable error if required standard fields are
    missing after mapping, instead of failing deep in the pipeline.
    """
    missing = [f for f in required_fields if f not in df.columns]
    if missing:
        raise ValueError(
            f"Could not identify the following required columns in the "
            f"{source_label} file: {', '.join(missing)}. "
            f"Please check the column headers in your Excel file."
        )
