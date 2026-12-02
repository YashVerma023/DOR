"""Shared, Streamlit-free helpers for the nifty/sensex/banknifty-per-sheet
workbook shape that volume_fetcher.py's and premium_fetcher.py's downloads
both use, plus premium_fetcher.py's older per-index "sep=," CSV shape.

Pulled out of app.py so backfill_upload.py (a plain CLI script) can parse
the exact same file shapes without importing app.py itself — importing
app.py would execute the whole Streamlit page top-to-bottom as a side
effect of the `import`, which is not something a batch script should ever
trigger.
"""

from __future__ import annotations

import csv
import io

INDEXES = ("NIFTY", "SENSEX", "BANKNIFTY",
          "CRUDEOIL", "GOLD", "GOLDM", "NATURALGAS", "SILVER", "SILVERM")


def read_index_sheets(workbook_bytes: bytes) -> dict[str, list]:
    """{index: [[time_cell, value], ...]} from a workbook with one sheet per
    index (nifty/sensex/banknifty), each `time | <value>`. A sheet with no
    data rows (a failed fetch that day) is simply absent from the result,
    same as if that index had never been asked for."""
    from openpyxl import load_workbook

    book = load_workbook(io.BytesIO(workbook_bytes), read_only=True, data_only=True)
    out = {}
    for index in INDEXES:
        sheet_name = index.lower()
        if sheet_name not in book.sheetnames:
            continue
        sheet = book[sheet_name]
        rows = [[t, v] for t, v in sheet.iter_rows(min_row=2, max_col=2, values_only=True)
                if t is not None and v is not None]
        if rows:
            out[index] = rows
    return out


def detect_workbook_kind(workbook_bytes: bytes) -> str | None:
    """'volume' / 'premium' / None — peeks the header row (`time | <this>`)
    of whichever nifty/sensex/banknifty sheet is present first, without
    reading the data rows. Used to tell an index_vol workbook apart from an
    index_premium workbook when a filename alone does not say which."""
    from openpyxl import load_workbook

    try:
        book = load_workbook(io.BytesIO(workbook_bytes), read_only=True, data_only=True)
    except Exception:
        return None
    for index in INDEXES:
        sheet_name = index.lower()
        if sheet_name not in book.sheetnames:
            continue
        header = next(book[sheet_name].iter_rows(min_row=1, max_row=1, max_col=2,
                                                   values_only=True), None)
        if not header or len(header) < 2 or header[1] is None:
            continue
        label = str(header[1]).strip().lower()
        if label.startswith("volume"):
            return "volume"
        if label.startswith("premium"):
            return "premium"
    return None


def looks_like_sep_premium_csv(raw_bytes: bytes) -> bool:
    """True for premium_fetcher.py's own CSV shape — an optional `sep=,`
    Excel hint line, then a bare `"time","Premium"` header. Checked on the
    header alone so this never depends on how many data rows follow."""
    header = _premium_csv_header_line(raw_bytes)
    if header is None:
        return False
    cells = [c.strip().strip('"').lower() for c in header.split(",")]
    return cells[:2] == ["time", "premium"]


def read_sep_premium_csv(raw_bytes: bytes) -> list:
    """[[time_text, value], ...] from premium_fetcher.py's CSV shape. The
    leading `sep=,` line (an Excel hint, not data) is dropped if present —
    pandas/csv would otherwise read it as the real header and shift every
    column one row down. `time_text` stays the on-disk string
    ("YYYY-MM-DD HH:MM:SS"); db_writer.save_index_premium already normalises
    that shape."""
    text = raw_bytes.decode("utf-8-sig", errors="replace")
    lines = text.splitlines()
    if lines and lines[0].strip().lower().startswith("sep="):
        lines = lines[1:]
    reader = csv.reader(lines)
    rows = list(reader)
    if not rows:
        return []
    body = rows[1:] if rows and [c.strip().lower() for c in rows[0][:2]] == ["time", "premium"] else rows
    out = []
    for row in body:
        if len(row) < 2 or not row[0]:
            continue
        try:
            value = float(row[1])
        except (TypeError, ValueError):
            continue
        out.append([row[0], value])
    return out


def _premium_csv_header_line(raw_bytes: bytes) -> str | None:
    try:
        text = raw_bytes.decode("utf-8-sig", errors="replace")
    except Exception:
        return None
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.lower().startswith("sep="):
            continue
        return stripped
    return None
