from __future__ import annotations

import getpass
import os
from pathlib import Path
import pdfplumber
from .common import clean_table, completed_only


def parse_mpesa_pdf(path: str | Path, password: str | None = None):
    # Streamlit passes the password directly. The CLI reads it from the environment
    # or asks with a hidden prompt. The password is never written or logged.
    if password is None:
        password = os.environ.get("MPESA_PDF_PASSWORD")
        if not password:
            password = getpass.getpass("M-Pesa PDF password (input is hidden): ")
    tables = []
    try:
        with pdfplumber.open(path, password=password) as pdf:
            for page in pdf.pages:
                page_tables = page.extract_tables() or []
                for table in page_tables:
                    tables.extend(table)
    except Exception as exc:
        message = str(exc).lower()
        if "password" in message or "decrypt" in message:
            raise ValueError("Could not open the PDF. Check the password and try again.") from None
        raise ValueError("The PDF could not be read. Check that it is a valid statement PDF.") from None
    if not tables:
        raise ValueError("No tables were found. The statement layout may differ; try the XLSX/CSV export or review the PDF layout.")
    all_rows = clean_table(tables, "mpesa")
    if all_rows.empty:
        raise ValueError("No transaction rows were found in the PDF tables.")
    return completed_only(all_rows)
