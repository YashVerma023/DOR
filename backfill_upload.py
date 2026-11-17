"""Bulk-upload already-produced DOR day-folders into the `dor` MySQL
database, so a backlog of past days does not have to be re-run through
Streamlit's Process button one day at a time.

    python backfill_upload.py "D:\\...\\OCT2026\\01OCT26"   # one day
    python backfill_upload.py "D:\\...\\OCT2026"            # every day inside
    python backfill_upload.py "D:\\...\\OCT2026" --dry-run  # scan + parse only,
                                                              # no DB writes

Auto-detects whether the given path IS a day-folder (holds the files
itself) or a PARENT folder holding one subfolder per day — so the same
command works for a single day or a whole month.

Matches each file to one of the save_*() tables in db_writer.py by name and,
where a name alone is ambiguous (the index_vol / index_premium workbooks
share the same nifty/sensex/banknifty-sheet shape), by peeking the sheet
header. Every file is read through the SAME project readers app.py's own
Process button uses (summary.read_all_users/read_compiled,
tradevalue.read_orderbook, portfolio.read_mlob, index_io.read_index_sheets)
so a backfilled day and a live-uploaded day are parsed identically.

The report date for a whole day-folder is read from the FOLDER'S OWN NAME
(e.g. 01OCT26, 08SEP26) — never from the files inside it, whose own date
strings use several different, inconsistent formats across the old and new
pipelines. A folder name that cannot be parsed as a date is skipped with a
warning rather than guessed at.

Which DTE scope (0DTE/1DTE/4DTE) that date's DOR was run with is read ONLY
from the DOR_<dte>_<date>.html/.xlsx *output* filename already sitting in
that day's folder (the same file app.py itself names when you download a
report) — never inferred from any sheet's own data. A folder with no such
output file gets a NULL/unknown report_dte row, logged as a warning; it
does not stop that day's other tables from uploading.

A table whose source file is simply absent from a day's folder is left
alone for that date — its save_*() call is skipped entirely, NOT called
with empty data, so a day that is missing (say) the volume workbook never
wipes out volume rows already saved for that date by an earlier run. Per
the "skip and continue" choice, one bad day/file is logged and the run
moves on; nothing here stops a whole month over one bad folder.
"""

from __future__ import annotations

import argparse
import io
import logging
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd

import db_writer
import index_io
import marketdata  # noqa: F401 — forces _load config/credentials errors up front, not mid-run
import premium_fetcher
import summary as seg
from portfolio import read_mlob
from tradevalue import read_orderbook

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s")
logger = logging.getLogger("dor.backfill_upload")

# index_io.INDEXES ("NIFTY","SENSEX","BANKNIFTY") plus every abbreviation
# premium_fetcher.py's own filenames use ("NF","SX","BNF") — reversed once,
# longest tokens first so a loose match never shadows an exact one.
_INDEX_TOKENS = {name: name for name in index_io.INDEXES}
_INDEX_TOKENS.update({abbr: full for full, abbr in premium_fetcher.ABBR.items()})


def _index_from_filename(path: Path) -> "str | None":
    """NIFTY / SENSEX / BANKNIFTY from a filename token — never a loose
    substring match, so e.g. a stray "SX" elsewhere in a path never
    mislabels a file. None if no recognised token is found at all."""
    tokens = re.split(r"[^A-Za-z0-9]+", path.stem.upper())
    for token in tokens:
        if token in _INDEX_TOKENS:
            return _INDEX_TOKENS[token]
    return None


def _parse_day_folder_name(name: str) -> "date | None":
    """"01OCT26" / "08SEP26" -> a date. None if the name is not that shape —
    callers treat that as "not a day-folder", not an error."""
    try:
        return datetime.strptime(name.strip().upper(), "%d%b%y").date()
    except ValueError:
        return None


# app.py's own download names its file "DOR_{dte}_{report_date}" (see
# app.py's `_file_stem`) — {dte} is always one of seg.DTE_OPTIONS
# ("0DTE"/"1DTE"/"4DTE"), e.g. "DOR_0DTE_01-10-2026.html"/".xlsx". This is
# the ONLY source backfill reads the DTE from — never a sheet's own data —
# per the user's explicit instruction.
_DOR_OUTPUT_RE = re.compile(r"^DOR_([0-9]+DTE)_", re.IGNORECASE)


def _dte_from_dor_output_filename(path: Path) -> "str | None":
    """"0DTE" from "DOR_0DTE_01-10-2026.html" / ".xlsx" — the DTE scope that
    date's DOR was actually run with, already in the output filename app.py
    itself names the download as. None if the name doesn't match that
    shape, or the matched token isn't one of seg.DTE_OPTIONS."""
    m = _DOR_OUTPUT_RE.match(path.stem)
    if not m:
        return None
    token = m.group(1).upper()
    return token if token in seg.DTE_OPTIONS else None


# ---------------------------------------------------------------------------
# File classification
# ---------------------------------------------------------------------------
def classify_file(path: Path) -> "str | None":
    """One of "all_user" / "orderbook" / "user_mtm" / "multileg_orders" /
    "index_vol" / "index_premium", or None for anything not recognised
    (the HTML/xlsx DOR *outputs* already sitting in the same folder, a
    stray .DS_Store, etc. — these are silently ignored, not warned about:
    an output file next to the inputs is completely normal)."""
    name = path.name.lower()
    suffix = path.suffix.lower()

    if suffix not in (".xlsx", ".xlsm", ".xls", ".csv"):
        return None
    if "all user details" in name and suffix in (".xlsx", ".xlsm", ".xls"):
        return "all_user"
    if name.startswith("compiled_orderbook"):
        return "orderbook"
    if name.startswith("compiled_user_mtm"):
        return "user_mtm"
    if name.startswith("compiled_multileg_orders") or "multileg" in name:
        return "multileg_orders"
    if suffix in (".xlsx", ".xlsm"):
        try:
            kind = index_io.detect_workbook_kind(path.read_bytes())
        except Exception:
            kind = None
        if kind == "volume":
            return "index_vol"
        if kind == "premium":
            return "index_premium"
        return None
    if suffix == ".csv":
        try:
            if index_io.looks_like_sep_premium_csv(path.read_bytes()):
                return "index_premium"
        except Exception:
            pass
    return None


@dataclass
class DayFiles:
    all_user: "Path | None" = None
    orderbook: "Path | None" = None
    user_mtm: list = field(default_factory=list)
    multileg_orders: list = field(default_factory=list)
    index_vol_workbooks: list = field(default_factory=list)
    index_premium_workbooks: list = field(default_factory=list)
    index_premium_csvs: list = field(default_factory=list)
    unidentified: list = field(default_factory=list)
    dte: "str | None" = None  # from this day's own DOR_<dte>_<date> output filename


def _collect_day_files(folder: Path) -> DayFiles:
    out = DayFiles()
    for path in sorted(folder.iterdir()):
        if not path.is_file():
            continue

        # DOR's own output file (.html or .xlsx) is checked for every file,
        # regardless of extension/kind below — it's an OUTPUT sitting next
        # to the inputs, not one of the input kinds classify_file() knows.
        dte_token = _dte_from_dor_output_filename(path)
        if dte_token is not None:
            if out.dte is not None and out.dte != dte_token:
                logger.warning("%s: found more than one DOR output DTE in "
                               "this folder (%s and %s from %r) — keeping %s",
                               folder.name, out.dte, dte_token, path.name, out.dte)
            elif out.dte is None:
                out.dte = dte_token

        kind = classify_file(path)
        if kind == "all_user":
            if out.all_user is not None:
                logger.warning("%s: more than one All User Details file — "
                               "keeping %r, ignoring %r",
                               folder.name, out.all_user.name, path.name)
            else:
                out.all_user = path
        elif kind == "orderbook":
            if out.orderbook is not None:
                logger.warning("%s: more than one orderbook file — "
                               "keeping %r, ignoring %r",
                               folder.name, out.orderbook.name, path.name)
            else:
                out.orderbook = path
        elif kind == "user_mtm":
            out.user_mtm.append(path)
        elif kind == "multileg_orders":
            out.multileg_orders.append(path)
        elif kind == "index_vol":
            out.index_vol_workbooks.append(path)
        elif kind == "index_premium":
            if path.suffix.lower() == ".csv":
                out.index_premium_csvs.append(path)
            else:
                out.index_premium_workbooks.append(path)
        elif path.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv"):
            out.unidentified.append(path)
    return out


def _is_day_folder(folder: Path) -> bool:
    files = _collect_day_files(folder)
    return any([files.all_user, files.orderbook, files.user_mtm,
               files.multileg_orders, files.index_vol_workbooks,
               files.index_premium_workbooks, files.index_premium_csvs])


def discover_day_folders(root: Path) -> list:
    """[(date, Path), ...], sorted by date. `root` can be a single
    day-folder (its own name parses as a date and it holds recognised
    files) or a parent folder of many — in which case every immediate
    subfolder is checked the same way, independently."""
    own_date = _parse_day_folder_name(root.name)
    if own_date is not None and _is_day_folder(root):
        return [(own_date, root)]

    found = []
    for child in sorted(p for p in root.iterdir() if p.is_dir()):
        day = _parse_day_folder_name(child.name)
        if day is None:
            logger.info("skipping %r — folder name is not a DDMMMYY date", child.name)
            continue
        if not _is_day_folder(child):
            logger.warning("skipping %s (%s) — no recognised DOR files inside",
                           child.name, day.isoformat())
            continue
        found.append((day, child))
    return found


# ---------------------------------------------------------------------------
# Per-day upload
# ---------------------------------------------------------------------------
def _read_premium_points(files: DayFiles) -> dict:
    """{index: [[time, value], ...]}, merged from however many premium
    sources this day actually has — one combined new-format workbook, or
    one old-format CSV per index, or (on a transition day) a bit of both.
    A later source overwrites an earlier one for the SAME index, logged as
    a warning since that should not normally happen."""
    points: dict = {}

    def _add(index_name, rows, source_name):
        if index_name in points:
            logger.warning("two premium sources both claim %s — using %r, "
                           "ignoring the earlier one", index_name, source_name)
        points[index_name] = rows

    for wb_path in files.index_premium_workbooks:
        try:
            by_index = index_io.read_index_sheets(wb_path.read_bytes())
        except Exception as exc:
            logger.warning("could not read %r: %s", wb_path.name, exc)
            continue
        for index_name, rows in by_index.items():
            _add(index_name, rows, wb_path.name)

    for csv_path in files.index_premium_csvs:
        index_name = _index_from_filename(csv_path)
        if index_name is None:
            logger.warning("%r: could not tell which index this premium CSV "
                           "is for (no NIFTY/SENSEX/BANKNIFTY/NF/SX/BNF token "
                           "in the filename) — skipped", csv_path.name)
            continue
        try:
            rows = index_io.read_sep_premium_csv(csv_path.read_bytes())
        except Exception as exc:
            logger.warning("could not read %r: %s", csv_path.name, exc)
            continue
        if rows:
            _add(index_name, rows, csv_path.name)
    return points


def _read_volume_points(files: DayFiles) -> dict:
    points: dict = {}
    for wb_path in files.index_vol_workbooks:
        try:
            by_index = index_io.read_index_sheets(wb_path.read_bytes())
        except Exception as exc:
            logger.warning("could not read %r: %s", wb_path.name, exc)
            continue
        for index_name, rows in by_index.items():
            if index_name in points:
                logger.warning("two volume workbooks both claim %s — using "
                               "%r, ignoring the earlier one",
                               index_name, wb_path.name)
            points[index_name] = rows
    return points


@dataclass
class DayResult:
    day: date
    saved: dict = field(default_factory=dict)   # table -> row count / {index: n}
    skipped: list = field(default_factory=list) # tables with no source file
    errors: list = field(default_factory=list)  # (table, message)


def process_day(day: date, folder: Path, dry_run: bool) -> DayResult:
    result = DayResult(day=day)
    files = _collect_day_files(folder)

    if files.unidentified:
        logger.info("%s: %d file(s) in the folder were not recognised as "
                    "any DOR input and were ignored: %s", folder.name,
                    len(files.unidentified),
                    ", ".join(p.name for p in files.unidentified))

    # --- report_dte (which DTE scope this date's DOR was run with) -----
    # Read ONLY from the DOR_<dte>_<date>.html/.xlsx output filename
    # already sitting in this folder — never inferred from any sheet's
    # data. Missing/unparseable -> leave NULL, warn, keep going (does not
    # count as a table "error" that fails the day).
    if files.dte is None:
        logger.warning("%s: no DOR_<dte>_<date> output file found — this "
                       "date's DTE scope will be left NULL/unknown in "
                       "report_dte", folder.name)
    try:
        if not dry_run:
            db_writer.save_report_dte(day, files.dte)
        result.saved["report_dte"] = files.dte or "unknown"
    except Exception as exc:
        result.errors.append(("report_dte", f"{type(exc).__name__}: {exc}"))

    # --- all_user -----------------------------------------------------
    if files.all_user is None:
        result.skipped.append("all_user")
    else:
        try:
            all_users = seg.read_all_users(io.BytesIO(files.all_user.read_bytes()),
                                           files.all_user.name)
            n = db_writer.save_all_user(day, all_users) if not dry_run else len(all_users)
            result.saved["all_user"] = n
        except Exception as exc:
            result.errors.append(("all_user", f"{type(exc).__name__}: {exc}"))

    # --- orderbook ------------------------------------------------------
    if files.orderbook is None:
        result.skipped.append("orderbook")
    else:
        try:
            all_orders = read_orderbook(io.BytesIO(files.orderbook.read_bytes()),
                                        files.orderbook.name, all_statuses=True)
            n = len(all_orders)
            if not dry_run:
                n = db_writer.save_orderbook(day, all_orders)
            result.saved["orderbook"] = n
        except Exception as exc:
            result.errors.append(("orderbook", f"{type(exc).__name__}: {exc}"))

    # --- user_mtm (every Compiled_User_MTM* file that day, together) ----
    if not files.user_mtm:
        result.skipped.append("user_mtm")
    else:
        try:
            frames = [seg.read_compiled(io.BytesIO(p.read_bytes()), p.name)
                     for p in files.user_mtm]
            total_rows = sum(len(f) for f in frames)
            n = total_rows
            if not dry_run:
                n = db_writer.save_user_mtm(day, *frames)
            result.saved["user_mtm"] = n
            if len(files.user_mtm) > 1:
                logger.info("%s: user_mtm saved from %d files (%s)", folder.name,
                           len(files.user_mtm), ", ".join(p.name for p in files.user_mtm))
        except Exception as exc:
            result.errors.append(("user_mtm", f"{type(exc).__name__}: {exc}"))

    # --- multileg_orders (concatenate if more than one that day) --------
    if not files.multileg_orders:
        result.skipped.append("multileg_orders")
    else:
        try:
            parts = []
            for p in files.multileg_orders:
                mlob_raw, _dupes = read_mlob(io.BytesIO(p.read_bytes()), p.name,
                                             keep_key_cols=True)
                parts.append(mlob_raw)
            mlob_all = parts[0] if len(parts) == 1 else pd.concat(parts, ignore_index=True)
            n = len(mlob_all)
            if not dry_run:
                n = db_writer.save_multileg_orders(day, mlob_all)
            result.saved["multileg_orders"] = n
            if len(parts) > 1:
                logger.info("%s: multileg_orders concatenated from %d files",
                           folder.name, len(parts))
        except Exception as exc:
            result.errors.append(("multileg_orders", f"{type(exc).__name__}: {exc}"))

    # --- index_vol --------------------------------------------------------
    vol_points = _read_volume_points(files)
    if not vol_points:
        result.skipped.append("index_vol")
    else:
        try:
            if dry_run:
                result.saved["index_vol"] = {i: len(r) for i, r in vol_points.items()}
            else:
                result.saved["index_vol"] = db_writer.save_index_vol(day, vol_points)
        except Exception as exc:
            result.errors.append(("index_vol", f"{type(exc).__name__}: {exc}"))

    # --- index_premium ------------------------------------------------
    prem_points = _read_premium_points(files)
    if not prem_points:
        result.skipped.append("index_premium")
    else:
        try:
            if dry_run:
                result.saved["index_premium"] = {i: len(r) for i, r in prem_points.items()}
            else:
                result.saved["index_premium"] = db_writer.save_index_premium(day, prem_points)
        except Exception as exc:
            result.errors.append(("index_premium", f"{type(exc).__name__}: {exc}"))

    return result


def _format_saved(value) -> str:
    if isinstance(value, dict):
        return ", ".join(f"{k} {v}" for k, v in sorted(value.items()))
    return str(value)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("path", help="a single day-folder, or a parent folder of many")
    ap.add_argument("--dry-run", action="store_true",
                    help="parse and report row counts, but write nothing to the database")
    args = ap.parse_args(argv)

    root = Path(args.path)
    if not root.is_dir():
        logger.error("not a folder: %s", root)
        return 2

    days = discover_day_folders(root)
    if not days:
        logger.error("no day-folders with recognised DOR files found under %s", root)
        return 2

    logger.info("found %d day(s) to process%s", len(days),
               " (DRY RUN — no database writes)" if args.dry_run else "")

    ok_days, warn_days, failed_days = 0, 0, 0
    for day, folder in days:
        logger.info("--- %s (%s) ---", day.isoformat(), folder.name)
        try:
            result = process_day(day, folder, args.dry_run)
        except Exception as exc:  # a day must never take the whole run down
            logger.error("%s: unexpected failure, skipping this day: %s: %s",
                         folder.name, type(exc).__name__, exc)
            failed_days += 1
            continue

        for table, n in result.saved.items():
            logger.info("  %-18s saved %s", table, _format_saved(n))
        for table in result.skipped:
            logger.info("  %-18s skipped — no source file this day (existing "
                        "rows for this date, if any, left untouched)", table)
        for table, msg in result.errors:
            logger.error("  %-18s FAILED: %s", table, msg)

        if result.errors:
            failed_days += 1
        elif len(result.skipped) == 6:
            logger.warning("%s: nothing recognised was actually saved", folder.name)
            warn_days += 1
        else:
            ok_days += 1

    logger.info("=== done: %d day(s) clean, %d with nothing to save, "
               "%d with at least one failed table ===",
               ok_days, warn_days, failed_days)
    return 1 if failed_days else 0


if __name__ == "__main__":
    sys.exit(main())
