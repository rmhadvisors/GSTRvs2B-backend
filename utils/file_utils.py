"""
file_utils.py

Small shared helpers: file-type validation and reading uploaded Excel
files into pandas DataFrames with clear error messages.
"""

import pandas as pd

ALLOWED_EXTENSIONS = {".xlsx", ".xls"}


def allowed_file(filename: str) -> bool:
    if not filename or "." not in filename:
        return False
    ext = filename[filename.rfind("."):].lower()
    return ext in ALLOWED_EXTENSIONS


def read_excel_file(file_storage, label: str) -> pd.DataFrame:
    """
    Read an uploaded Werkzeug FileStorage object into a DataFrame,
    raising a friendly ValueError on failure instead of a raw exception.
    """
    if file_storage is None or file_storage.filename == "":
        raise ValueError(f"{label} file is missing.")

    if not allowed_file(file_storage.filename):
        raise ValueError(f"{label} file must be an Excel file (.xlsx or .xls).")

    try:
        df = pd.read_excel(file_storage, dtype=str)
    except Exception as exc:
        raise ValueError(f"Could not read {label} file: {exc}") from exc

    if df.empty:
        raise ValueError(f"{label} file has no data rows.")

    # Drop fully-empty columns/rows that sometimes appear from Excel exports
    df = df.dropna(axis=1, how="all")
    df = df.dropna(axis=0, how="all")

    return df
