"""
normalizer.py

Data cleaning utilities applied to both GSTR-2B and Books dataframes before
reconciliation: trimming, casing, invoice-number normalization, date
parsing, and numeric coercion. All operations are vectorized (pandas
string / numeric ops) so this stays fast for tens of thousands of rows.
"""

import re
import datetime
import pandas as pd
# pyrefly: ignore [missing-import]
import numpy as np

NUMERIC_FIELDS = ["taxable_value", "cgst", "sgst", "igst", "cess", "gross_amount"]

# Characters to strip when producing the "normalized" invoice number used
# for fuzzy/exact key matching (spaces, hyphens, slashes, dots, other punctuation).
_INVOICE_STRIP_RE = re.compile(r"[\s\-\/\.\_\\#]+")
_INVOICE_SPECIAL_RE = re.compile(r"[^A-Z0-9]")


def normalize_gstin(val) -> str:
    """Normalize GSTIN: uppercase, remove spaces/punctuation, strip hidden chars."""
    if pd.isna(val) or str(val).strip().lower() in ["nan", "none", ""]:
        return ""
    return "".join(c for c in str(val).strip().upper() if c.isalnum())


# "2026-2027", "2026-27" and "26-27" all name the same financial year
_FY_RE = re.compile(r"(?<!\d)20(\d{2})\s*[-/]\s*(?:20)?(\d{2})(?!\d)")
# Leading zeros of a number part ("027" == "27", "ILL/005" == "ILL/5")
_LEADING_ZERO_RE = re.compile(r"(?<!\d)0+(?=\d)")


def normalize_invoice(val) -> str:
    """
    Normalize invoice number: uppercase, unify financial-year tokens, drop
    leading zeros of number parts, remove spaces, /, -, ., and _.
    """
    if pd.isna(val) or str(val).strip().lower() in ["nan", "none", ""]:
        return ""
    s = str(val).strip().upper()
    s = _FY_RE.sub(r"\1-\2", s)
    s = _LEADING_ZERO_RE.sub("", s)
    for c in [" ", "/", "-", ".", "_"]:
        s = s.replace(c, "")
    return s


def normalize_date(val) -> pd.Timestamp:
    """Convert date to a standard pandas Timestamp object."""
    if pd.isna(val):
        return pd.NaT
    if isinstance(val, (pd.Timestamp, datetime.date, datetime.datetime)):
        return pd.to_datetime(val)
    s = pd.Series([val])
    parsed = normalize_date_series(s)
    return parsed.iloc[0]


def normalize_invoice_series(series: pd.Series) -> pd.Series:
    """Uppercase and strip only spaces, /, -, ., and _ for key matching."""
    s = series.astype(str).str.strip().str.upper()
    for c in [" ", "/", "-", ".", "_"]:
        s = s.str.replace(c, "", regex=False)
    return s


def normalize_invoice_display(series: pd.Series) -> pd.Series:
    """Trim + uppercase only, for human-readable display (keeps separators)."""
    return series.astype(str).str.strip().str.upper()


def normalize_gstin_series(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper().replace({"NAN": ""})


def normalize_name_series(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper().str.replace(r"\s+", " ", regex=True)


_ISO_DATE_RE = re.compile(r"^\d{4}[\-\/]\d{1,2}[\-\/]\d{1,2}")
_DMY_DATE_RE = re.compile(r"^\d{1,2}[\-\/]\d{1,2}[\-\/]\d{4}")


def normalize_date_series(series: pd.Series) -> pd.Series:
    """
    Parse dates robustly, handling both ISO (yyyy-mm-dd, year-first,
    unambiguous) and Indian-style (dd/mm/yyyy or dd-mm-yyyy, day-first)
    formats that may both appear across a workbook or between the two
    input files.

    A naive single dayfirst flag gets one of these two conventions wrong
    (e.g. "2025-04-10" misread as day-first becomes Oct 4 instead of
    Apr 10; "10/04/2025" misread as month-first becomes Oct 4 instead of
    Apr 10). So each value is routed to the correct parser based on
    whether the year appears first or last in the string.
    """
    text = series.astype(str).str.strip()
    parsed = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

    iso_mask = text.str.match(_ISO_DATE_RE)
    if iso_mask.any():
        parsed.loc[iso_mask] = pd.to_datetime(text[iso_mask], dayfirst=False, errors="coerce")

    dmy_mask = (~iso_mask) & text.str.match(_DMY_DATE_RE)
    if dmy_mask.any():
        parsed.loc[dmy_mask] = pd.to_datetime(text[dmy_mask], dayfirst=True, errors="coerce")

    # Anything left (Excel serials, "10 Apr 2025" style, etc.) — general fallback
    remaining_mask = parsed.isna() & series.notna() & (text != "") & (text.str.lower() != "nan")
    if remaining_mask.any():
        parsed.loc[remaining_mask] = pd.to_datetime(series[remaining_mask], errors="coerce", dayfirst=True)

    return parsed


def normalize_amount_series(series: pd.Series) -> pd.Series:
    """Strip currency symbols/commas and coerce to float, defaulting to 0."""
    cleaned = (
        series.astype(str)
        .str.replace(r"[₹,]", "", regex=True)
        .str.replace(r"\s+", "", regex=True)
        .str.strip()
    )
    numeric = pd.to_numeric(cleaned, errors="coerce")
    return numeric.fillna(0.0)


def prepare_dataframe(df: pd.DataFrame, source: str) -> pd.DataFrame:
    """
    Apply full normalization pass to a mapped dataframe. Adds helper
    columns used internally by the reconciliation engine:
      - invoice_number_norm : fully stripped, for key/fuzzy matching
      - invoice_date_str    : yyyy-mm-dd string (NaT-safe) for keys
      - row_id              : stable unique id per row within this source
      - source              : 'GSTR' or 'BOOKS'
    """
    df = df.copy()

    # Strip Excel carriage return escapes (_x000D_ / _X000D_) and whitespace from string fields
    for col in df.columns:
        if df[col].dtype == object or str(df[col].dtype) == "string":
            df[col] = df[col].astype(str).str.replace(r"_x000d_", "", case=False, regex=True).str.strip()
            df[col] = df[col].replace({"nan": "", "None": "", "NAN": "", "NONE": ""})

    if "gstin" in df.columns:
        df["gstin"] = df["gstin"].apply(normalize_gstin)
    else:
        df["gstin"] = ""

    if "party_name" in df.columns:
        df["party_name"] = normalize_name_series(df["party_name"])
    else:
        df["party_name"] = ""

    if "invoice_number" in df.columns:
        df["invoice_number"] = normalize_invoice_display(df["invoice_number"])
        df["invoice_number_norm"] = df["invoice_number"].apply(normalize_invoice)
    else:
        df["invoice_number"] = ""
        df["invoice_number_norm"] = ""

    if "invoice_date" in df.columns:
        df["invoice_date"] = normalize_date_series(df["invoice_date"])
    else:
        df["invoice_date"] = pd.NaT
    df["invoice_date_str"] = df["invoice_date"].dt.strftime("%Y-%m-%d").fillna("")

    for field in NUMERIC_FIELDS:
        if field in df.columns:
            df[field] = normalize_amount_series(df[field])
        else:
            df[field] = 0.0

    # Files without an invoice-value column (or with blank cells) fall back
    # to taxable value + taxes
    derived_gross = df[["taxable_value", "igst", "cgst", "sgst", "cess"]].sum(axis=1).round(2)
    df["gross_amount"] = df["gross_amount"].where(df["gross_amount"] != 0, derived_gross)

    if "document_type" not in df.columns:
        df["document_type"] = ""

    df["row_id"] = [f"{source}_{i}" for i in range(len(df))]
    df["source"] = source

    return df
