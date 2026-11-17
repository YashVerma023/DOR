"""Writes one day's processed DOR data into the `dor` MySQL database
(tables created once by setup_database.py): all_user, orderbook, user_mtm,
multileg_orders, index_vol, index_premium.

Every save_*() function OVERWRITES its scope — deletes whatever rows
already exist there, then inserts the new ones, both inside ONE
transaction, so a re-run for a corrected day replaces it cleanly rather
than duplicating rows, and a failure partway through leaves the OLD data
intact rather than a half-deleted table.

Called from app.py right after a successful Process — deliberately OUTSIDE
_process_all(), which is @st.cache_data: a database write placed inside a
cached function would simply not run on a cache hit (an identical re-run of
the same inputs), silently skipping the save. Everything these functions
need is passed in explicitly rather than read from Streamlit state, so this
module has no dependency on Streamlit and can be unit-tested on its own.

Table/column names below are always one of this module's own fixed
literals, never derived from uploaded data or user input — the one place
raw string formatting touches SQL at all, since bind parameters can only
stand in for VALUES, not identifiers. Every actual VALUE goes through a
parameterized query.
"""

from __future__ import annotations

import logging
import math
from datetime import date
from typing import Any, Iterable, Mapping, Sequence

import pandas as pd
from sqlalchemy import text
from sqlalchemy.engine import Engine

import db_config

logger = logging.getLogger("dor.db_writer")


def _clean(value: Any) -> Any:
    """NaN / NaT / pandas.NA -> None; a numpy scalar -> a plain Python
    value; everything else passed through unchanged. MySQL has no concept
    of NaN — handing one to the driver raises a confusing error deep
    inside pymysql, so every value is normalised here once rather than at
    every call site."""
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(value, "item"):  # numpy int64/float64/bool_, pandas Timestamp, …
        try:
            return value.item()
        except (TypeError, ValueError):
            pass
    return value


def _overwrite(table: str, scope: Mapping[str, Any],
               rows: Sequence[Mapping[str, Any]], engine: Engine | None = None) -> int:
    """DELETE FROM {table} WHERE <scope>, then INSERT `rows` — one
    transaction.

    `scope` decides exactly what gets replaced: {"date": d} for a whole
    day's upload (the four account-level tables); {"date": d, "index_name":
    idx} for index_vol/index_premium, so re-saving just NIFTY's refetch
    does not wipe SENSEX's existing rows for the same date. Every row dict
    in `rows` must share the same set of keys (they all come from the same
    save_*() function, built off the same fixed column list, so this
    always holds in practice)."""
    engine = engine or db_config.get_engine()
    where_sql = " AND ".join(f"{col} = :{col}" for col in scope)
    with engine.begin() as conn:
        conn.execute(text(f"DELETE FROM {table} WHERE {where_sql}"), dict(scope))
        if rows:
            columns = list(rows[0].keys())
            col_list = ", ".join(columns)
            placeholders = ", ".join(f":{c}" for c in columns)
            conn.execute(
                text(f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})"),
                [dict(r) for r in rows],
            )
    logger.info("%s: overwrote %s with %d row(s)", table, dict(scope), len(rows))
    return len(rows)


# ---------------------------------------------------------------------------
# all_user — ALL_USER_COLS in summary.py: userId, server, algo, max_loss,
# "Running Type", "Running Days". read_all_users() guarantees these exist.
# ---------------------------------------------------------------------------
def save_all_user(report_date: date, all_users: "pd.DataFrame | None",
                  engine: Engine | None = None) -> int:
    rows = []
    if all_users is not None and len(all_users):
        for rec in all_users.to_dict("records"):
            rows.append({
                "date": report_date,
                "user_id": _clean(rec.get("userId")),
                "server": _clean(rec.get("server")),
                "algo": _clean(rec.get("algo")),
                "max_loss": _clean(rec.get("max_loss")),
                "running_type": _clean(rec.get("Running Type")),
                "running_days": _clean(rec.get("Running Days")),
            })
    return _overwrite("all_user", {"date": report_date}, rows, engine)


# ---------------------------------------------------------------------------
# orderbook — the Order namedtuple read_orderbook() already parses (every
# status, not just COMPLETE, so the Orders summary can be rebuilt later).
# ---------------------------------------------------------------------------
def save_orderbook(report_date: date, orders: "Iterable | None",
                   engine: Engine | None = None) -> int:
    rows = []
    for o in (orders or []):
        rows.append({
            "date": report_date,
            "row_id": _clean(o.rowid),
            "server": _clean(o.server),
            "user_id": _clean(o.user_id),
            "segment": _clean(o.segment),
            "symbol": _clean(o.symbol),
            "qty": _clean(o.qty),
            "avg_price": _clean(o.avg_price),
            "order_id": _clean(o.order_id),
            "exch_order_id": _clean(o.exch_order_id),
            "category": _clean(o.category),
            "status": _clean(o.status),
            "trade_minute": _clean(o.minute),
            "order_time": _clean(o.order_time),
            "exchange_time": _clean(o.exchange_time),
            "tag": _clean(o.tag),
            "status_message": _clean(o.status_message),
        })
    return _overwrite("orderbook", {"date": report_date}, rows, engine)


# ---------------------------------------------------------------------------
# user_mtm — the RAW Compiled User MTM sheet (before summary.py's own
# prepare_comp() enrichment). Column NAMES have drifted across the real
# sheets seen in the wild — e.g. "Sq off Time" in some exports, bare
# "last_order_time" in others; a sheet's own "P&L" column (where present) is
# the same unreliable self-reported total summary.py's prepare_comp() already
# distrusts and recomputes as "MTM" instead — so each db column tries every
# known source-name variant in order, first one present wins. Read
# defensively either way: a compiled sheet missing a column (REMARK,
# OPERATOR, Category, … are not always present) gets that field written as
# NULL rather than failing the whole save, matching summary.py's own
# "blank rather than failing" convention for the same sheet.
# ---------------------------------------------------------------------------
USER_MTM_SOURCE_COLUMNS = [
    ("sno", ("SNO",)), ("enabled", ("Enabled",)), ("user_id", ("UserID",)),
    ("alias", ("Alias",)), ("logged_in", ("LoggedIn",)),
    ("sqoff_done", ("SqOff Done",)), ("broker", ("Broker",)),
    ("qty_multiplier", ("Qty Multiplier",)),
    ("realized_pnl", ("Realized P&L",)), ("allocation", ("ALLOCATION",)),
    ("max_loss", ("MAX LOSS",)), ("available_margin", ("Available Margin",)),
    ("total_orders", ("Total Orders",)), ("total_lots", ("Total Lots",)),
    ("server", ("SERVER",)), ("algo", ("ALGO",)), ("remark", ("REMARK",)),
    ("operator", ("OPERATOR",)), ("expiry", ("EXPIRY",)),
    ("month_label", ("Month",)), ("day_label", ("Day",)),
    # "Sq off Time" is the documented name; "last_order_time" is what the
    # same slot is actually called in at least one real export (01-Oct-2026)
    ("sqoff_time", ("Sq off Time", "last_order_time")),
    ("index_name", ("INDEX",)), ("category", ("Category",)),
    ("subcategory", ("SubCategory",)),
    # same story as sqoff_time: "P&L" is the documented name, "MTM" is what
    # at least one real export calls the sheet's own (unreliable) total —
    # see the module docstring above
    ("pnl", ("P&L", "MTM")),
    # "SL HIT/NOT" — stored as NULL, not defaulted to 0, when the raw sheet
    # simply didn't carry the column that day (this is the RAW sheet,
    # saved before summary.py's own prepare_comp() enrichment, which is
    # what actually applies the "absent -> 0" default). Confirmed with the
    # desk: a stored NULL means the same thing as a stored 0 for reporting
    # — "not hit". NULL is kept distinct here anyway (rather than written
    # as 0 directly) so the raw table still shows, at a glance, which days
    # actually carried the column.
    ("sl_hit", ("SL HIT/NOT",)),
]


def _first_present(rec: Mapping[str, Any], names: "tuple[str, ...]") -> Any:
    """The first of `names` actually present as a key in `rec`, else None —
    "present" so an explicit None/blank value in an earlier-choice column
    is kept rather than papered over by a later fallback column that
    happens to be non-blank."""
    for name in names:
        if name in rec:
            return rec[name]
    return None


def save_user_mtm(report_date: date, *compiled_frames: "pd.DataFrame | None",
                  engine: Engine | None = None) -> int:
    """One or more RAW compiled frames for the same date (the primary MTM,
    plus the optional secondary MTM when two indexes ran on different
    servers) — all saved under the same date scope. If the two files ever
    shared a UserID the UNIQUE(date, user_id) key raises loudly rather than
    silently merging or dropping one — that would be a real data problem to
    look at, not something to paper over here."""
    rows = []
    for frame in compiled_frames:
        if frame is None or not len(frame):
            continue
        for rec in frame.to_dict("records"):
            row = {"date": report_date}
            for db_col, src_names in USER_MTM_SOURCE_COLUMNS:
                row[db_col] = _clean(_first_present(rec, src_names))
            rows.append(row)
    return _overwrite("user_mtm", {"date": report_date}, rows, engine)


# ---------------------------------------------------------------------------
# multileg_orders — MLOB_COLS + the key-only columns portfolio.read_mlob()
# normally drops; pass keep_key_cols=True when reading for this.
# ---------------------------------------------------------------------------
MLOB_SOURCE_COLUMNS = [
    ("user_id", "User ID"), ("order_id", "Order ID"), ("symbol", "Symbol"),
    ("portfolio_name", "Portfolio Name"), ("transaction_side", "Transaction"),
    ("avg_price", "Avg Price"), ("filled_quantity", "Filled Quantity"),
    ("status", "Status"), ("server", "Server"),
]


def save_multileg_orders(report_date: date, mlob_raw: "pd.DataFrame | None",
                         engine: Engine | None = None) -> int:
    rows = []
    if mlob_raw is not None and len(mlob_raw):
        for rec in mlob_raw.to_dict("records"):
            row = {"date": report_date}
            for db_col, src_col in MLOB_SOURCE_COLUMNS:
                row[db_col] = _clean(rec.get(src_col))
            rows.append(row)
    return _overwrite("multileg_orders", {"date": report_date}, rows, engine)


# ---------------------------------------------------------------------------
# index_vol / index_premium — one sheet per index (nifty/sensex/banknifty)
# flattened into one table each, keyed (date, index_name). Scoped per index
# so saving one index's refetch never wipes another index's existing rows
# for the same date — an index simply absent from the input dict is left
# untouched; an index present with an empty point list explicitly clears
# today's rows for it (a failed refetch should not leave a stale old one).
# ---------------------------------------------------------------------------
def save_index_vol(report_date: date, points_by_index: "Mapping[str, Sequence] | None",
                   engine: Engine | None = None) -> dict[str, int]:
    """`points_by_index`: {index: [[minute("HH:MM"), volume], ...]}."""
    saved = {}
    for index_name, points in (points_by_index or {}).items():
        rows = [{"date": report_date, "index_name": index_name,
                 "trade_minute": str(minute), "volume": _clean(volume)}
                for minute, volume in (points or [])]
        saved[index_name] = _overwrite(
            "index_vol", {"date": report_date, "index_name": index_name},
            rows, engine)
    return saved


def save_index_premium(report_date: date, points_by_index: "Mapping[str, Sequence] | None",
                       engine: Engine | None = None) -> dict[str, int]:
    """`points_by_index`: {index: [[time, premium], ...]}, where `time` is
    either a datetime (the live fetch's own shape) or a plain string read
    back from an uploaded workbook cell — which may be bare "HH:MM:SS" or
    carry a redundant "YYYY-MM-DD HH:MM:SS" date prefix (the shape
    _write_premium_workbook's own cells round-trip as). Both are
    normalised to bare "HH:MM:SS" — `date` is already its own column, so a
    date prefix here would just be duplicate, inconsistent-looking data."""
    saved = {}
    for index_name, points in (points_by_index or {}).items():
        rows = []
        for when, value in (points or []):
            if hasattr(when, "strftime"):
                minute = when.strftime("%H:%M:%S")
            else:
                text = str(when).strip()
                minute = text.split(" ")[-1] if " " in text else text
            rows.append({"date": report_date, "index_name": index_name,
                        "trade_minute": minute, "premium": _clean(value)})
        saved[index_name] = _overwrite(
            "index_premium", {"date": report_date, "index_name": index_name},
            rows, engine)
    return saved


# ---------------------------------------------------------------------------
# report_dte — one row per date: which DTE scope (0DTE/1DTE/4DTE) that
# date's DOR was actually run with. Live Process saves pass the sidebar's
# own selection directly; backfill_upload.py reads it back out of the
# DOR_<dte>_<date> output filename when one is present in the day-folder.
# ---------------------------------------------------------------------------
def save_report_dte(report_date: date, dte: "str | None",
                    engine: Engine | None = None) -> int:
    """A `dte` of None clears that date's row rather than writing a NULL
    row — e.g. backfill_upload.py found no DOR_<dte>_<date> file to read
    it from, so there's nothing to say rather than something to leave as
    "unknown but present."."""
    rows = [{"date": report_date, "dte": dte}] if dte else []
    return _overwrite("report_dte", {"date": report_date}, rows, engine)
