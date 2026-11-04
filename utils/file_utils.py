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


def read_excel_file(file_storage, label: str, sheet_name=None) -> pd.DataFrame:
    """
    Read an uploaded Werkzeug FileStorage object into a DataFrame,
    raising a friendly ValueError on failure instead of a raw exception.
    """
    if file_storage is None or file_storage.filename == "":
        raise ValueError(f"{label} file is missing.")

    if not allowed_file(file_storage.filename):
        raise ValueError(f"{label} file must be an Excel file (.xlsx or .xls).")

    try:
        xls = pd.ExcelFile(file_storage)
        df = pd.read_excel(xls, sheet_name=sheet_name or pick_data_sheet(xls), dtype=str)
    except Exception as exc:
        raise ValueError(f"Could not read {label} file: {exc}") from exc

    if df.empty:
        raise ValueError(f"{label} file has no data rows.")

    # Drop fully-empty columns/rows that sometimes appear from Excel exports
    df = df.dropna(axis=1, how="all")
    df = df.dropna(axis=0, how="all")

    # Drop "Grand Total" / "Total" footer rows (Tally registers end with one)
    is_total = df.apply(lambda col: col.astype(str).str.strip().str.lower().isin(["grand total", "total"]))
    df = df[~is_total.any(axis=1)]

    return df


def read_credit_note_sheet(file_storage):
    """
    Portal GSTR-2B downloads keep credit/debit notes on a separate "B2B-CDNR"
    sheet. Returns its credit notes as a DataFrame with the standard field
    names (gstin, party_name, invoice_number, document_type, invoice_date,
    gross_amount, taxable_value, igst, cgst, sgst, cess), or None if the file
    has no such sheet or it holds no notes.

    The sheet has a two-row header and repeats the tax columns in a second
    "amount declared by taxpayer for ITC reduction" group, so columns are
    located by position (first occurrence) instead of by header mapping.
    Never raises: an odd sheet just means there are no credit notes to add.
    """
    try:
        file_storage.seek(0)
        xls = pd.ExcelFile(file_storage)
        name = next((s for s in xls.sheet_names if s.strip().upper() == "B2B-CDNR"), None)
        if name is None:
            return None
        raw = pd.read_excel(xls, sheet_name=name, header=None, dtype=str)

        def norm(v):
            return str(v).strip().lower() if pd.notna(v) else ""

        sub = next((i for i in range(len(raw)) if "note number" in map(norm, raw.iloc[i])), None)
        if sub is None or sub == 0:
            return None
        group = [norm(v) for v in raw.iloc[sub - 1]]
        lower = [norm(v) for v in raw.iloc[sub]]

        def first(row, text, start=0):
            return next((i for i in range(start, len(row)) if row[i].startswith(text)), None)

        cols = {
            "gstin": first(group, "gstin of supplier"),
            "party_name": first(group, "trade/legal name"),
            "invoice_number": first(lower, "note number"),
            "document_type": first(lower, "note type"),
            "invoice_date": first(lower, "note date"),
            "gross_amount": first(lower, "note value"),
            "taxable_value": first(group, "taxable value"),
        }
        tax_start = first(lower, "integrated tax", cols["taxable_value"] or 0)
        if tax_start is None or None in cols.values():
            return None
        for offset, field in enumerate(["igst", "cgst", "sgst", "cess"]):
            cols[field] = tax_start + offset

        body = raw.iloc[sub + 1:]

        # Headers can sit one column left of the data when the unnamed "ITC"
        # column A is missing from the header; realign on the GSTIN values.
        gstin_re = r"^\d{2}[A-Z]{5}\d{4}[A-Z][A-Z0-9]Z[A-Z0-9]$"
        probe = body.iloc[:, :].apply(lambda c: c.astype(str).str.strip().str.upper().str.match(gstin_re).sum())
        if probe.max() > 0 and int(probe.idxmax()) != cols["gstin"]:
            shift = int(probe.idxmax()) - cols["gstin"]
            cols = {k: v + shift for k, v in cols.items()}
        body = body[body.iloc[:, cols["gstin"]].notna()]
        if body.empty:
            return None
        df = pd.DataFrame({field: body.iloc[:, idx].values for field, idx in cols.items()})
        df["source_row_num"] = (body.index + 2).values
        return df
    except Exception:
        return None
    finally:
        try:
            file_storage.seek(0)
        except Exception:
            pass


def pick_data_sheet(xls: pd.ExcelFile):
    """
    Return the first sheet whose header maps GSTIN, invoice number and
    invoice date. Portal GSTR-2B downloads open with a "Read me" sheet and
    keep invoices on "B2B", so the first sheet is not always the data.
    Falls back to the first sheet so the caller reports the missing columns.
    """
    from services.column_mapper import map_columns

    if len(xls.sheet_names) == 1:
        return xls.sheet_names[0]

    for sheet in xls.sheet_names:
        preview = pd.read_excel(xls, sheet_name=sheet, dtype=str, nrows=30)
        preview = preview.dropna(axis=1, how="all").dropna(axis=0, how="all")
        if preview.empty:
            continue
        mapped, _ = map_columns(preview)
        if {"gstin", "invoice_number", "invoice_date"}.issubset(mapped.columns):
            return sheet

    return xls.sheet_names[0]


def _find_sheet(xls: pd.ExcelFile, wanted: str):
    return next((s for s in xls.sheet_names if s.strip().lower() == wanted), None)


def read_debit_note_register(file_storage):
    """
    Tally's "Debit Note Register" sheet (our debit notes to suppliers = the
    supplier's credit notes). Returned raw, like the main Books sheet, so it
    goes through the same column mapping; None if the file has no such sheet.
    Never raises.
    """
    try:
        file_storage.seek(0)
        xls = pd.ExcelFile(file_storage)
        name = _find_sheet(xls, "debit note register")
        if name is None:
            return None
        df = pd.read_excel(xls, sheet_name=name, dtype=str)
        df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
        is_total = df.apply(lambda col: col.astype(str).str.strip().str.lower().isin(["grand total", "total"]))
        df = df[~is_total.any(axis=1)]
        return None if df.empty else df
    except Exception:
        return None
    finally:
        try:
            file_storage.seek(0)
        except Exception:
            pass


def read_journal_rcm(file_storage):
    """
    Tally's "Journal Register" sheet holds reverse-charge (RCM) entries whose
    input tax is booked by journal (no purchase voucher). Returns only the
    journals that carry input tax, with standard field names (gstin,
    party_name, invoice_number, invoice_date, igst, cgst, sgst, cess,
    taxable_value, voucher_no); None if there is no such sheet or no such
    journal. Taxable value is not in the journal, so it is back-calculated
    from the tax at the 5% RCM rate and replaced by the 2B figure when the
    entry is paired with a 2B invoice. Never raises.
    """
    try:
        file_storage.seek(0)
        xls = pd.ExcelFile(file_storage)
        name = _find_sheet(xls, "journal register")
        if name is None:
            return None
        raw = pd.read_excel(xls, sheet_name=name, header=None, dtype=str)
        hdr = next((i for i in range(min(len(raw), 30))
                    if "particulars" in [str(v).strip().lower() for v in raw.iloc[i]]), None)
        if hdr is None:
            return None
        head = [str(v).strip().lower() if pd.notna(v) else "" for v in raw.iloc[hdr]]
        body = raw.iloc[hdr + 1:]

        def col(text):
            return next((i for i, h in enumerate(head) if h == text), None)

        def tax(prefix):
            idx = [i for i, h in enumerate(head) if h.startswith(prefix)]
            if not idx:
                return pd.Series(0.0, index=body.index)
            return sum(pd.to_numeric(body.iloc[:, i].astype(str).str.replace(",", ""), errors="coerce").fillna(0.0)
                       for i in idx)

        cgst, sgst, igst = tax("input cgst"), tax("input sgst"), tax("input igst")
        keep = (cgst > 0) | (sgst > 0) | (igst > 0)
        # Drop the register's "Grand Total" footer
        keep &= ~body.apply(lambda r: r.astype(str).str.strip().str.lower().isin(["grand total", "total"]).any(), axis=1)
        gstin_col = next((i for i, h in enumerate(head) if h.startswith("gstin")), None)
        if gstin_col is None or not keep.any():
            return None
        body, cgst, sgst, igst = body[keep], cgst[keep], sgst[keep], igst[keep]

        def pick(i):
            return body.iloc[:, i].values if i is not None else [""] * len(body)

        df = pd.DataFrame({
            "gstin": pick(gstin_col),
            "party_name": pick(col("particulars")),
            "invoice_number": pick(col("voucher ref. no.")),
            "voucher_no": pick(col("voucher no.")),
            "invoice_date": pick(col("date")),
            "igst": igst.values, "cgst": cgst.values, "sgst": sgst.values, "cess": 0.0,
        })
        df["taxable_value"] = ((df["igst"] + df["cgst"] + df["sgst"]) / 0.05).round(2)
        return df.reset_index(drop=True)
    except Exception:
        return None
    finally:
        try:
            file_storage.seek(0)
        except Exception:
            pass


_PERIOD_RE = r"(\d{1,2}[-\s/][A-Za-z]{3}[-\s/]\d{2,4})\s+to\s+(\d{1,2}[-\s/][A-Za-z]{3}[-\s/]\d{2,4})"


def read_books_period(file_storage):
    """
    Tally registers print their period under the title ("1-Apr-26 to
    30-Sep-26"). Returns (start, end) Timestamps, or None if not found. Used to
    decide which 2B invoices fall outside the period even when Books has no
    entry on the first or last day. Never raises.
    """
    import re
    try:
        file_storage.seek(0)
        xls = pd.ExcelFile(file_storage)
        name = next((s for s in xls.sheet_names if s.strip().lower() == "purchase register"), xls.sheet_names[0])
        top = pd.read_excel(xls, sheet_name=name, header=None, dtype=str, nrows=15)
        for text in top.stack().astype(str):
            m = re.search(_PERIOD_RE, text)
            if m:
                start = pd.to_datetime(m.group(1), dayfirst=True, errors="coerce")
                end = pd.to_datetime(m.group(2), dayfirst=True, errors="coerce")
                if pd.notna(start) and pd.notna(end) and start <= end:
                    return start, end
        return None
    except Exception:
        return None
    finally:
        try:
            file_storage.seek(0)
        except Exception:
            pass
