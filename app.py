"""Daily Operations Report (DOR) — Streamlit UI.

Run with:  streamlit run app.py

All inputs sit in one block at the top: the compiled orderbook, the compiled
user MTM, the All User Details sheet and the outlier deviation; the DTE the
report covers is picked in the sidebar. One "Process" click computes BOTH
reports — the trade value analysis and the Int / Pos+Int segregation pivot —
and offers exactly two downloads:

  * DOR_<date>.xlsx — all data sheets in one workbook (tradevalue, summary,
    Strikes, Portfolio QS when the MLOB is given, Summary, MTM Data,
    Slippage)
  * DOR_<date>.html — the styled, client-shareable summary report
"""

import csv
import importlib.util
import io
import json
import logging
import os
from datetime import date
from decimal import Decimal

import pandas as pd
import streamlit as st
from openpyxl import Workbook

import index_io
import marketdata
import summary as seg
import tradevalue as tv
from dor import build_dor_html
from portfolio import (
    DEFAULT_PORTFOLIO_PATTERN,
    PORTFOLIO_SUMMARY_HEADER,
    add_portfolio_sheet,
    portfolio_groups,
    portfolio_report,
    read_mlob,
)
from tradevalue import (
    ORDER_SERVER_HEADER,
    ORDER_SUMMARY_HEADER,
    REPORT_HEADER,
    STRIKE_ALGO_HEADER,
    STRIKE_CHAIN_HEADER,
    SUMMARY_HEADER,
    INDIAN_XLSX_FMT,
    add_orders_sheet,
    add_report_sheets,
    add_strikes_sheet,
    add_user_aliases,
    drop_unmatched,
    aggregate,
    algo_summary,
    dedup_orders,
    dedup_orders_with_report,
    format_crore,
    lots_timeline,
    format_indian,
    format_order_row,
    format_row,
    fill_missing_servers,
    format_summary_row,
    indexes_in_orderbook,
    reference_bands_from_symbols,
    strike_bands,
    order_summary,
    order_summary_totals,
    read_allocations,
    read_orderbook,
    report_totals,
    trade_value_pivot,
    multi_index_users,
    split_rows_by_segment,
    strike_chain,
    strike_report,
    volume_timeline,
    user_lot_observations,
)
from tradevalue import _server_key as tv_server_key
from tradevalue import _user_key as tv_user_key

# Shape marker for the cached/processed result. BUMP THIS whenever the dict
# returned by _process_all gains, loses or renames a field: it both busts the
# st.cache_data entry and invalidates any session_state result an older build
# left behind, so a shape change asks for a re-Process instead of crashing.
STATE_VERSION = "yfinance-and-uploaded-volume-v28-db-raw"

# One-time logging setup. Streamlit re-runs this module on every interaction,
# so guard against stacking a handler per rerun.
if not logging.getLogger().handlers:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)-8s %(name)s | %(message)s",
    )
logger = logging.getLogger("dor.app")

st.set_page_config(page_title="Daily Operations Report", layout="wide")

st.title("Daily Operations Report")
st.caption(
    "Pick the DTE in the sidebar, upload the three inputs (plus the optional MLOB for the "
    "Portfolio Analysis and the optional secondary MTM), set the outlier deviation, and "
    "click **Process** — the Trade Value analysis, the Portfolio Analysis and the "
    "Int / Pos+Int Segregation are computed in one go, with a single Excel workbook and a "
    "shareable DOR.html as output."
)

# ---------------------------------------------------------------------------
# Fyers token — auth itself stays a separate, manual step (`python
# fyers_auth.py`, outside this app, since it's a browser login flow). This
# only points marketdata at whatever token that produced, wherever the file
# lives, so the automated expiry lookup and volume fetch below need no login
# of their own. fyer_code/ is gitignored (holds the token), so both paths are
# checked and a missing file just means those two features fall back to
# manual, same as everything else in AUTOMATED mode.
_APP_DIR = os.path.dirname(os.path.abspath(__file__))
for _cred_path in (os.path.join(_APP_DIR, "fyer_code", "fyers_credentials.json"),
                   os.path.join(_APP_DIR, "fyers_credentials.json")):
    if os.path.exists(_cred_path):
        try:
            with open(_cred_path, encoding="utf-8") as _fh:
                _fyers_creds = json.load(_fh)
            marketdata.set_fyers_credentials(
                _fyers_creds.get("client_id"), _fyers_creds.get("access_token"))
        except (OSError, ValueError):
            pass
        break


@st.cache_resource(show_spinner=False)
def _load_volume_fetcher():
    """The fetch()/write_workbook() functions from fyer_code/volume_fetcher.py,
    or None if that (gitignored, optional) file is not present. Loaded by
    path rather than a package import — fyer_code/ has no __init__.py, it's
    just where the Fyers-auth scripts happen to live."""
    path = os.path.join(_APP_DIR, "fyer_code", "volume_fetcher.py")
    if not os.path.exists(path):
        return None
    spec = importlib.util.spec_from_file_location("volume_fetcher", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _write_premium_workbook(results, buf):
    """One sheet per index ATTEMPTED (not only the ones that succeeded) —
    `time | Premium`, same note-on-failure convention as volume_fetcher's
    write_workbook, so both downloads read the same way.

    `results` is {index: (rows, reason)}: reason is None on success, or the
    real cause — Grafana is MegaServe's own local, live-fetched dashboard,
    not a public API, so a failure here almost always means a specific,
    checkable thing (no instance currently running that index, the Grafana
    host being unreachable, a non-trading day) rather than a generic
    timeout — and that reason is worth keeping next to the data, not just
    shown once on screen and lost on the next rerun."""
    from openpyxl.styles import Font as _PremFont

    book = Workbook()
    book.remove(book.active)
    # Iterates the RESULTS' own keys (whichever indexes were actually
    # attempted), not a hardcoded NIFTY/SENSEX/BANKNIFTY tuple — this same
    # function now also writes MCX commodity sheets (CRUDEOIL/GOLD/GOLDM/
    # NATURALGAS/SILVER/SILVERM) when the report scope is MCX.
    for index in results:
        rows, reason = results[index]
        sheet = book.create_sheet(index.lower())
        sheet.append(["time", "Premium"])
        for cell in sheet[1]:
            cell.font = _PremFont(bold=True)
        for when, value in rows:
            sheet.append([when.strftime("%Y-%m-%d %H:%M:%S"), float(value)])
        sheet.column_dimensions["A"].width = 20
        sheet.column_dimensions["B"].width = 12
        sheet.freeze_panes = "A2"
        for row in sheet.iter_rows(min_row=2, min_col=2, max_col=2):
            row[0].number_format = "#,##0"
        # naming the real reason is the point — see the docstring above
        note = (f"no data: {reason}" if reason
                else f"{len(rows):,} rows" if rows else "")
        if note:
            cell = sheet.cell(row=1, column=4, value=note)
            cell.font = _PremFont(italic=True, color="B00000" if reason else "555555")
    book.save(buf)
    return buf


# The actual parsing lives in index_io.py (no Streamlit import), so
# backfill_upload.py can read the exact same file shapes without importing
# this whole page. Kept as a local name since every call site below was
# already written against `_read_index_sheets`.
_read_index_sheets = index_io.read_index_sheets


def _split_premium_workbook(workbook_bytes):
    """({index: _Fetched}, {index: rows}) from the combined premium
    workbook "Fetch index premium now" already produces for download — so
    Manual mode uploads ONE file instead of one per index. `rows` (plain
    [[time, value], ...]) is returned alongside the _Fetched objects so a
    database save can reuse the same parse rather than re-opening the
    workbook a second time."""
    by_index = _read_index_sheets(workbook_bytes)
    files = {}
    for index, rows in by_index.items():
        buf = io.StringIO()
        writer = csv.writer(buf)
        writer.writerow(["time", "Premium"])
        writer.writerows(rows)
        files[index] = _Fetched(buf.getvalue().encode("utf-8-sig"),
                                f"{index} premium (from uploaded workbook).csv")
    return files, by_index


# ---------------------------------------------------------------------------
# Report scope — Stocks (NIFTY/SENSEX/BANKNIFTY, NFO/BFO orders, 09:15-15:40
# session) vs MCX (CRUDEOIL/GOLD/GOLDM/NATURALGAS/SILVER/SILVERM, MCX-exchange
# orders only, 15:30-23:55 session). Everything downstream — orderbook/MLOB
# exchange & symbol filtering, lot sizes, out-of-market window, which index
# cards get built — follows this one switch (tradevalue.set_report_scope()).
# ---------------------------------------------------------------------------
report_scope = st.sidebar.radio(
    "Report scope", ("Stocks", "MCX"),
    help="**Stocks** — NIFTY/SENSEX/BANKNIFTY. Orderbook/MLOB rows are scoped "
         "to NFO/BFO exchange orders; market session 09:15–15:40.\n\n"
         "**MCX** — CRUDEOIL/GOLD/GOLDM/NATURALGAS/SILVER/SILVERM. Orderbook/"
         "MLOB rows are scoped to MCX-exchange orders only (NFO/BFO rows in "
         "the same uploaded files are dropped); market session 15:30–23:55 "
         "(same day, through 11:55 PM).",
).upper()

# ---------------------------------------------------------------------------
# DTE — decides which All User accounts are in scope for the report
# ---------------------------------------------------------------------------
dte = st.sidebar.radio(
    "DTE", seg.DTE_OPTIONS,
    help="Which accounts the report covers, read from the All User sheet's "
         "Running Days column. Running Days states the days an account RUNS "
         "ON, so the scopes are cumulative — a DAILY account trades on every "
         "one of them.\n\n"
         "0DTE — every running account (0DTE + 1DTE/0DTE + DAILY).\n\n"
         "1DTE — 1DTE/0DTE + DAILY.\n\n"
         "4DTE — DAILY only.\n\n"
         "Dealer and stopped accounts (DLR ACC / NOT RUNNING) are dropped for "
         "every DTE. An in-scope account is typed by its Running Type: "
         "INT → Int, POS → Pos+Int.",
)
_DTE_CAPTION = {
    "0DTE": "**0DTE** — every running account: `0DTE` + `1DTE/0DTE` + `DAILY`.",
    "1DTE": "**1DTE** — `1DTE/0DTE` **+ `DAILY`**, since a DAILY account trades "
            "on a 1DTE day too.",
    "4DTE": "**4DTE** — `DAILY` only; those are the accounts running that far out.",
}
st.sidebar.caption(
    _DTE_CAPTION[dte]
    + "\n\nRows reading `DLR ACC` or `NOT RUNNING` in **server**, **Running Type** "
      "or **Running Days** are dropped on upload, whatever the DTE. A compiled "
      "account outside the scope is reported as **Unclassified** at the bottom "
      "of the pivot."
)

# ---------------------------------------------------------------------------
# Data source — Automated pulls what it can from its own system; Manual is the
# upload path that has always existed. Manual is a FALLBACK, not a second code
# path: an automated fetch produces exactly the CSV the uploader accepts, so
# everything downstream — column detection, bucketing, the chart — is identical
# either way, and a bad automated day costs one radio click to work around.
#
# Premium only today. Fields move behind this switch one at a time; the option
# volume workbook stays outside it, generated by volume_fetcher.py.
# ---------------------------------------------------------------------------
data_source = st.sidebar.radio(
    "Data source", ("Automated", "Manual"),
    help="**Automated** — ATM premium (Grafana), index option volume and the "
         "nearest expiry are all fetched instead of uploaded/typed, for the "
         "**Fetch date** below.\n\n"
         "**Manual** — every upload field is shown instead. Use this when "
         "Grafana/Fyers are down, or when fetched data looks wrong.",
)
AUTOMATED = data_source == "Automated"
st.sidebar.caption(
    "🔗 Premium fetched from Grafana." if AUTOMATED
    else "📄 Premium uploaded by hand — the fallback path."
)

# Per-index gate on the automated fetch. Whatever index an instance is running
# gets found automatically (grafana_probe.resolve reads it off the instance,
# not a config file — the instances rotate). This is a SEPARATE control: does
# the report even try, for THIS index. On by default for every index now that
# all three (NIFTY, SENSEX, BANKNIFTY) have a Grafana instance configured —
# flip one off here if its instance is down, rather than eating the guaranteed
# "no instance is running it" error every run.
# Which symbol universe the fetch controls below offer — Stocks' 3 indexes
# or MCX's 6 commodities — follows the Report scope radio above. Read as
# plain tuples/dicts here (not tv.current_scope_segments()): that reads the
# tradevalue module's mutable switch, which set_report_scope() only sets
# inside _process_all() on a Process click — nothing has run it yet this
# far up the page, so the scope the user just picked in the sidebar is what
# must drive these widgets, not whatever an earlier run last set.
_fetch_symbols = marketdata.INDEX_SYMBOLS if report_scope == "STOCKS" else marketdata.MCX_SYMBOLS
_fetch_abbr = marketdata.INDEX_ABBR if report_scope == "STOCKS" else marketdata.MCX_ABBR

fetch_enabled = {}
if AUTOMATED:
    st.sidebar.caption("Fetch premium for:")
    for _idx in _fetch_symbols:
        fetch_enabled[_idx] = st.sidebar.checkbox(
            _fetch_abbr.get(_idx, _idx), value=True,
            key=f"fetch_on_{_idx}",
            help=f"When on, {_idx} premium is fetched from Grafana if the "
                 f"report charts it. When off, {_idx} gets no premium "
                 "line and Grafana is not queried for it at all.",
        )

# The single date every automated fetch below (volume, nearest expiry,
# Grafana premium) runs against — default today, editable for testing or for
# generating a past day's report without switching to Manual. The premium
# fetch's own "Market date" input, further down, still starts from this same
# date but stays independently editable once the upload reveals the report's
# actual date.
fetch_date = date.today()
if AUTOMATED:
    fetch_date = st.sidebar.date_input(
        "Fetch date", value=date.today(), format="DD-MM-YYYY",
        help="The trading day every automated fetch above runs against. "
             "Today by default — change it to test, or to generate a past "
             "day's report. Nearest-expiry lookup is always today's live "
             "listing though (Fyers does not expose a past day's listing), "
             "so for a past date type the expiry by hand below instead.",
    )
    if fetch_date != date.today():
        st.sidebar.caption(f"⏰ Fetching as of **{fetch_date:%d-%b-%Y}**, not today.")

# ---------------------------------------------------------------------------
# Inputs — everything at the top
# ---------------------------------------------------------------------------
in1, in2 = st.columns(2)
with in1:
    orderbook_file = st.file_uploader("Orderbook (CSV / Excel)", type=["csv", "xlsx", "xlsm", "xls"])
with in2:
    summary_file = st.file_uploader("Compiled User MTM (CSV / Excel)", type=["csv", "xlsx", "xlsm", "xls"])

au1, au2 = st.columns([2, 1])
with au1:
    all_user_file = st.file_uploader(
        f"All User Details — tab \"{seg.ALL_USER_SHEET}\" (required)",
        type=["xlsx", "xlsm", "xls", "csv"],
        help="The account master. Columns read: userId, server, algo, max_loss, "
             "Running Type, Running Days. It supplies the Int / Pos+Int "
             "classification; MAX LOSS still comes from the User MTM, and the "
             "sheet's max_loss is carried through as a reference column only.",
    )
with au2:
    st.caption("User alias map (optional override)")
    if "user_aliases" not in st.session_state:
        st.session_state.user_aliases = {}  # {All User sheet id: MTM id}
    with st.expander(f"Add alias ({len(st.session_state.user_aliases)} added)"):
        st.caption(
            "Accounts the two files name differently — the MTM's XLDH142 is "
            "the All User sheet's CC04. Rare, so add them one at a time here "
            "instead of uploading a file. Leave empty to use aliases.json "
            "from the app folder."
        )
        _na1, _na2, _na3 = st.columns([2, 2, 1])
        with _na1:
            _new_au_id = st.text_input("All User sheet id", key="alias_au_id")
        with _na2:
            _new_mtm_id = st.text_input("MTM id", key="alias_mtm_id")
        with _na3:
            st.write("")
            st.write("")
            if st.button("Add", key="alias_add_btn"):
                if _new_au_id.strip() and _new_mtm_id.strip():
                    st.session_state.user_aliases[_new_au_id.strip()] = _new_mtm_id.strip()
                    st.session_state.alias_au_id = ""
                    st.session_state.alias_mtm_id = ""
                    st.rerun()
        for _au, _mtm in list(st.session_state.user_aliases.items()):
            _r1, _r2 = st.columns([5, 1])
            _r1.caption(f"`{_au}` → `{_mtm}`")
            if _r2.button("✕", key=f"alias_del_{_au}"):
                del st.session_state.user_aliases[_au]
                st.rerun()

alias_bytes = (json.dumps(st.session_state.get("user_aliases", {})).encode("utf-8")
               if st.session_state.get("user_aliases") else None)
alias_name = "manual-alias-map.json" if alias_bytes else None

in5, in6 = st.columns(2)
with in5:
    mlob_file = st.file_uploader(
        "Multileg Orders — MLOB (optional, enables the Portfolio Analysis)",
        type=["xlsx", "xlsm", "xls", "csv"],
    )
# One ATM premium file per index, each optional — only the charted index's
# file is read, so uploading all three costs nothing. In Automated mode, the
# chart still fetches lazily on its own (one Grafana call, only the charted
# index) if this button is never pressed — but pressing it walks every
# enabled index up front, same shape as the volume fetch above, and offers a
# downloadable workbook; the chart then reuses this result instead of
# calling Grafana a second time for the same index/date.
premium_files = {}
if AUTOMATED:
    st.caption("**ATM premium** — fetched from Grafana, per index, for the "
               "**Fetch date** set in the sidebar. Switch **Data source** to "
               "**Manual** there to upload the files instead.")
    # Carry forward whatever this SAME date already succeeded on, across
    # repeated presses of the button below — a different date means a fresh
    # start, since none of that data applies here.
    _prem_prev_results = (st.session_state.get("premium_fetch_results") or {}
                          if st.session_state.get("premium_fetch_date") == fetch_date.isoformat()
                          else {})
    _prem_already_ok = {idx for idx, (rows, _why) in _prem_prev_results.items() if rows}
    _prem_force_refetch = False
    if _prem_already_ok:
        _prem_force_refetch = st.checkbox(
            f"Re-fetch {', '.join(sorted(_prem_already_ok))} too (already have data)",
            key="force_refetch_premium",
            help="Off by default: a later run only (re)tries whichever index "
                 "is still missing, instead of re-pulling everyone every "
                 "time — fewer Grafana calls, and a transient failure on one "
                 "index can no longer cost you an already-good one. Turn "
                 "this on only if you specifically want a fresher pull for "
                 "an index that already succeeded.",
        )
    # Only ever attempt an index that's enabled AND (still missing OR the
    # re-fetch override above is on) — this is what actually shrinks a
    # multi-index retry down to just the index(es) that failed last time.
    _prem_indexes = [i for i in _fetch_symbols
                     if fetch_enabled.get(i, True)
                     and (_prem_force_refetch or i not in _prem_already_ok)]
    _pb1, _pb2 = st.columns([1, 3])
    with _pb1:
        _run_premium = st.button("Fetch index premium now", key="run_premium_fetch",
                                 disabled=not _prem_indexes)
    with _pb2:
        _prem_skip_note = (f" ({', '.join(sorted(_prem_already_ok))} already "
                           "fetched, skipped)") if (_prem_already_ok and not _prem_force_refetch) else ""
        st.caption(
            (f"Pulls Synthetic Premium for {', '.join(_prem_indexes)} from "
             "Grafana — MegaServe's own live dashboard, so a failure here "
             "names a specific, checkable cause (no instance currently "
             "running that index, the host unreachable, a non-trading day) "
             f"rather than a generic timeout.{_prem_skip_note}")
            if _prem_indexes else
            (f"All of {', '.join(sorted(_prem_already_ok))} already have "
             f"premium data for {fetch_date:%d-%b-%Y} — nothing left to fetch."
             if _prem_already_ok else
             "No index selected above (the same per-index toggles as the "
             "volume fetch) — nothing to run.")
        )
    if _run_premium and _prem_indexes:
        import premium_fetcher
        # MCX's own dedicated, pinned dashboards (grafana_credentials.json's
        # "mcx_instances") — see premium_fetcher.fetch()'s group= docstring.
        # Window 00:00-23:55, not the 15:30 order-session start: confirmed
        # live 27-11-2026 that Grafana's own Synthetic Premium data for MCX
        # actually starts around 09:25 (well before the 15:30 the report's
        # order-in/out-of-market window uses) — asking from 00:00 just
        # returns whatever is really there instead of silently truncating it.
        _prem_group = "instances" if report_scope == "STOCKS" else "mcx_instances"
        _prem_window = ({} if report_scope == "STOCKS"
                        else {"start_at": "00:00", "end_at": "23:55"})
        with st.spinner(f"Fetching premium for {', '.join(_prem_indexes)}…"):
            _prem_results = dict(_prem_prev_results)
            for _idx in _prem_indexes:
                try:
                    _rows = premium_fetcher.fetch(_idx, fetch_date,
                                                  group=_prem_group, **_prem_window)
                    _reason = None if _rows else (
                        f"Grafana returned no premium for {_idx} on "
                        f"{fetch_date:%d-%b-%Y} — confirmed the underlying "
                        "Redis data goes back weeks, so this is more likely "
                        "a non-trading day, or the instances having rotated "
                        f"which index they run since then.")
                except SystemExit as exc:
                    # premium_fetcher.fetch() raises SystemExit with the real,
                    # specific cause (e.g. "no Grafana instance is running
                    # SENSEX right now") — that text IS the reason, not a
                    # generic "fetch failed", and it is kept verbatim below.
                    _rows, _reason = [], (str(exc).strip() or "Grafana fetch failed")
                except Exception as exc:
                    _rows, _reason = [], f"{type(exc).__name__}: {exc}"
                # a forced re-fetch that comes back empty must not throw away
                # an already-good previous result for this SAME index — only
                # a fresh SUCCESS, or a first-ever attempt, overwrites it.
                _old_rows, _old_reason = _prem_prev_results.get(_idx, (None, None))
                if not _rows and _old_rows:
                    _rows, _reason = _old_rows, _old_reason
                _prem_results[_idx] = (_rows, _reason)
            st.session_state["premium_fetch_results"] = _prem_results
            st.session_state["premium_fetch_date"] = fetch_date.isoformat()
            _prem_buf = io.BytesIO()
            _write_premium_workbook(_prem_results, _prem_buf)
            st.session_state["premium_workbook_bytes"] = _prem_buf.getvalue()
        _prem_failed = {idx: why for idx, (rows, why) in _prem_results.items() if why and not rows}
        if _prem_failed:
            st.warning("Fetched with issues: " + "; ".join(
                f"{idx} — {why}" for idx, why in _prem_failed.items()))
        else:
            st.success(f"Fetched premium for {', '.join(_prem_indexes)}.")
        try:
            import db_writer
            # only pass indexes that actually came back with data — an
            # index missing from this dict is left completely untouched by
            # save_index_premium, so a transient failure (Grafana instance
            # unreachable, rotated off this index, etc.) never wipes out a
            # PREVIOUS run's good data for that index/date. Across repeated
            # runs this lets each index's data "stick" the first time it
            # succeeds, rather than getting wiped the next time a different
            # index happens to fail.
            db_writer.save_index_premium(
                fetch_date, {idx: rows for idx, (rows, _why) in _prem_results.items() if rows})
        except ImportError:
            pass
        except Exception as exc:
            st.caption(f"ℹ️ Database save skipped for index_premium: {exc}")
    if fetch_date != date.today():
        st.caption(f"⏰ Fetching premium for **{fetch_date:%d-%b-%Y}**, not today.")
    if st.session_state.get("premium_workbook_bytes"):
        st.download_button(
            "Download the fetched premium workbook",
            data=st.session_state["premium_workbook_bytes"],
            file_name=(f"option_premium_"
                      f"{st.session_state.get('premium_fetch_date', date.today().isoformat())}.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_premium_workbook",
        )
else:
    st.caption("**ATM premium** (optional) — upload the ONE combined premium "
               "workbook (the file \"Fetch index premium now\" produces in "
               "Automated mode — one sheet per index, time | Premium). Each "
               "index's sheet is read automatically; no more uploading one "
               "file per index by hand.")
    _premium_workbook_file = st.file_uploader(
        "Premium workbook (nifty / sensex / banknifty sheets)",
        type=["xlsx", "xlsm"], key="premium_workbook_upload",
        help="From \"Fetch index premium now\" (switch Data source to "
             "Automated, run it, download it, switch back here) — or "
             "forwarded from whoever last ran that. A single-index CSV "
             "from before this change is no longer accepted here.",
    )
    if _premium_workbook_file is not None:
        try:
            _split_files, _split_rows = _split_premium_workbook(
                _premium_workbook_file.getvalue())
        except Exception as exc:
            st.error(f"Could not read the premium workbook: {exc}")
        else:
            premium_files.update(_split_files)
            st.session_state["premium_upload_rows"] = _split_rows
            if _split_files:
                st.caption("📄 Premium loaded for " + ", ".join(sorted(_split_files))
                          + " from the uploaded workbook.")
            else:
                st.warning("No premium data found in any sheet of the "
                          "uploaded workbook — check it's the right file.")
# Market volume for the chart's third panel. In Automated mode this runs
# volume_fetcher.py's own fetch() in-process — still one paced Fyers call per
# strike (~90s/index), so a button rather than something that runs on every
# page load. Manual keeps the plain upload; Automated keeps it too, as an
# explicit override (an uploaded file always wins over a freshly fetched one).
_volume_fetcher_mod = _load_volume_fetcher() if AUTOMATED else None
volume_bytes, volume_bytes_name = None, None
if AUTOMATED and _volume_fetcher_mod is not None:
    st.caption("**Index option volume** (optional) — adds the market-volume "
               "line to the chart's volume panel, on the same scale as MS "
               "volume. Also resolves each index's nearest expiry below.")
    # Same carry-forward-on-the-same-date logic as the premium fetch above —
    # a 90s-per-index walk against Fyers' rate limit is exactly where
    # re-pulling an index that already succeeded costs the most, so a retry
    # here should only ever chase the index(es) that actually failed.
    _vol_prev_results = (st.session_state.get("volume_fetch_results") or {}
                         if st.session_state.get("volume_fetch_date") == fetch_date.isoformat()
                         else {})
    _vol_already_ok = {idx for idx, r in _vol_prev_results.items() if r and r[0]}
    _vol_force_refetch = False
    if _vol_already_ok:
        _vol_force_refetch = st.checkbox(
            f"Re-fetch {', '.join(sorted(_vol_already_ok))} too (already have data)",
            key="force_refetch_volume",
            help="Off by default: a later run only (re)walks whichever "
                 "index is still missing, instead of re-paying the ~90s "
                 "Fyers walk for everyone every time. Turn this on only if "
                 "you specifically want a fresher pull for an index that "
                 "already succeeded.",
        )
    _vol_indexes = [i for i in _fetch_symbols
                    if fetch_enabled.get(i, True)
                    and (_vol_force_refetch or i not in _vol_already_ok)]
    _vb1, _vb2 = st.columns([1, 3])
    with _vb1:
        _run_volume = st.button("Fetch index volume now", key="run_volume_fetch",
                                disabled=not _vol_indexes)
    with _vb2:
        _vol_skip_note = (f" ({', '.join(sorted(_vol_already_ok))} already "
                          "fetched, skipped)") if (_vol_already_ok and not _vol_force_refetch) else ""
        st.caption(
            (f"Walks the full option chain for {', '.join(_vol_indexes)} — "
             f"roughly 90s per index, paced to Fyers' rate limit.{_vol_skip_note}")
            if _vol_indexes else
            (f"All of {', '.join(sorted(_vol_already_ok))} already have "
             f"volume data for {fetch_date:%d-%b-%Y} — nothing left to fetch."
             if _vol_already_ok else
             "No index selected above (the same per-index toggles as the "
             "premium fetch) — nothing to run.")
        )
    if fetch_date != date.today():
        st.caption(
            f"⏰ Fetching {', '.join(_vol_indexes) or 'the volume workbook'} for "
            f"**{fetch_date:%d-%b-%Y}** — note the expiry used is still "
            "resolved from TODAY's live Fyers listing (chain_expiries has no "
            "past-day view), so a genuinely past expiry may come back empty. "
            "Type the expiry by hand below if you know it."
        )
    if _run_volume and _vol_indexes:
        with st.spinner(f"Fetching option volume for {', '.join(_vol_indexes)} "
                        "— this can take a few minutes…"):
            try:
                _new_vol_results = _volume_fetcher_mod.fetch(fetch_date, _vol_indexes)
                # merge into whatever earlier runs today already got — and a
                # failed re-fetch must not throw away an already-good
                # previous result for that SAME index, only a fresh success
                # (or a first-ever attempt) overwrites it.
                _vol_results = dict(_vol_prev_results)
                for _idx, _r in _new_vol_results.items():
                    _old_r = _vol_prev_results.get(_idx)
                    if (not _r or not _r[0]) and _old_r and _old_r[0]:
                        _r = _old_r
                    _vol_results[_idx] = _r
                _vol_buf = io.BytesIO()
                _volume_fetcher_mod.write_workbook(_vol_results, _vol_buf)
                st.session_state["volume_fetch_results"] = _vol_results
                st.session_state["volume_workbook_bytes"] = _vol_buf.getvalue()
                st.session_state["volume_fetch_date"] = fetch_date.isoformat()
                st.session_state["volume_fetch_expiries"] = {
                    idx: r[2] for idx, r in _vol_results.items() if len(r) > 2 and r[2]
                }
                _vol_failed = {idx: r[1] for idx, r in _vol_results.items() if r[1] and not r[0]}
                if _vol_failed:
                    st.warning("Fetched with issues: " + "; ".join(
                        f"{idx} — {why}" for idx, why in _vol_failed.items()))
                else:
                    st.success(f"Fetched option volume for {', '.join(_vol_indexes)}.")
                # only pass indexes that actually came back with data — same
                # reasoning as the premium fetch above: an index missing from
                # this dict is left untouched by save_index_vol, so a failed
                # fetch never wipes out a previous run's good data for that
                # index/date, and each index's data instead "sticks" the
                # first time a run succeeds for it.
                try:
                    import db_writer
                    db_writer.save_index_vol(
                        fetch_date, {idx: r[0] for idx, r in _vol_results.items() if r[0]})
                except ImportError:
                    pass
                except Exception as exc:
                    st.caption(f"ℹ️ Database save skipped for index_vol: {exc}")
            except Exception as exc:
                st.error(f"Volume fetch failed: {type(exc).__name__}: {exc}")
    if st.session_state.get("volume_workbook_bytes"):
        volume_bytes = st.session_state["volume_workbook_bytes"]
        volume_bytes_name = (
            f"option_volume_{st.session_state.get('volume_fetch_date', date.today().isoformat())}.xlsx")
        st.download_button(
            "Download the fetched volume workbook", data=volume_bytes,
            file_name=volume_bytes_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_volume_workbook",
        )
elif AUTOMATED and _volume_fetcher_mod is None:
    st.caption("⏸️ `fyer_code/volume_fetcher.py` not found on this machine — "
               "upload a workbook from an earlier run below instead.")

volume_file = st.file_uploader(
    ("…or upload a volume workbook instead (wins over a freshly fetched one)"
     if AUTOMATED else
     "Index option volume workbook (optional) — from `volume_fetcher.py`"),
    type=["xlsx", "xlsm"], key="volume_file",
    help="Sheets `nifty` / `sensex` / `banknifty`, each with `time` and "
         "`volume` columns. Adds the market-volume line to the chart's volume "
         "panel, on the same scale as MS volume so the two read as a share.",
)
if volume_file is not None:
    try:
        st.session_state["volume_upload_rows"] = _read_index_sheets(volume_file.getvalue())
    except Exception:
        pass  # a bad upload fails loudly later, where it's actually read for the chart

with in6:
    summary2_file = st.file_uploader(
        "Secondary index User MTM (optional)",
        type=["csv", "xlsx", "xlsm", "xls"],
        help="When two indexes ran on different servers (e.g. 8 NIFTY servers "
             "+ 2 BANKNIFTY servers), the orderbook is combined but the User "
             "MTM comes as two files — upload the second one here. The summary "
             "cards / pivot and the outlier (std deviation) tables are then "
             "shown separately per MTM file.",
    )

# ---------------------------------------------------------------------------
# Market data — day High / Low per index. There is NO date input: the date is
# read from the data itself (the compiled MTM's Date column, and the premium
# upload when one is given), so the report can never be built against a date
# nobody typed correctly.
# ---------------------------------------------------------------------------
# `_v=STATE_VERSION` is part of every cache key below. Without it these caches
# key only on (day, index) and survive a code change: after the fix for Fyers
# returning the current day's candles TWICE, a running app kept serving the
# cached 750-point series and the chart still drew its return stroke. Bumping
# STATE_VERSION now invalidates market data as well as dor_state.
@st.cache_data(show_spinner="Fetching index levels…")
def _index_levels(day, indexes=None, _v=STATE_VERSION):
    """Day High / Low for the given indexes on `day` — only the ones the
    orderbook traded, so BANKNIFTY is not fetched on the days it is absent.
    Cached on the arguments, so changing any other input does not refetch."""
    return marketdata.fetch_index_levels(day, indexes=list(indexes) if indexes else None)


@st.cache_data(show_spinner="Fetching intraday series…")
def _index_intraday(day, index_name, _v=STATE_VERSION):
    """One-minute closes for the charted index. Fetched at 1m and bucketed to
    the chosen timeframe IN THE BROWSER, so every timeframe comes from a single
    embedded payload and switching one is instant."""
    levels, problems = marketdata.fetch_index_levels(
        day, indexes=[index_name], interval="1m")
    entry = levels.get(index_name) or {}
    return ([[bar["t"], round(bar["close"], 2)] for bar in entry.get("series", [])],
            problems.get(index_name))


@st.cache_data(show_spinner="Fetching MCX index series from Grafana…")
def _mcx_index_intraday(day, symbol, _v=STATE_VERSION):
    """([[HH:MM, value], ...], reason) — one MCX commodity's day price series,
    bucketed to one-minute closes (last value in each minute wins, the same
    convention marketdata.premium_series() and _candles() use elsewhere).

    MCX has no yfinance ticker, so there is nothing for _index_intraday()
    above to fetch — this reads the "Index" panel on that commodity's own
    dedicated Grafana dashboard instead (see premium_fetcher.fetch_index_
    series), which is a continuous series at ~5-second resolution, not
    already-bucketed 1-minute bars the way Fyers/yfinance candles are.

    Window 00:00-23:55, not the 15:30 order-session start: confirmed live
    27-11-2026 that this panel's real data starts around 09:25, well before
    15:30 — asking from 00:00 returns whatever is actually there instead of
    silently truncating the chart to a narrower window than the data covers."""
    import premium_fetcher
    try:
        rows = premium_fetcher.fetch_index_series(
            symbol, day, start_at="00:00", end_at="23:55")
    except SystemExit as exc:
        return [], (str(exc).strip() or "Grafana fetch failed")
    except Exception as exc:
        return [], f"{type(exc).__name__}: {exc}"
    if not rows:
        return [], (f"Grafana returned no index/spot data for {symbol} on "
                    f"{day:%d-%b-%Y} — confirmed the underlying Redis data "
                    "goes back weeks, so this is more likely a non-trading "
                    "day, or no \"index_panel\" configured for this symbol's "
                    "dashboard in grafana_credentials.json.")
    buckets = {}
    for dt, value in rows:
        buckets[dt.strftime("%H:%M")] = float(value)
    return [[t, round(v, 2)] for t, v in sorted(buckets.items())], None


class _Fetched(io.BytesIO):
    """Fetched bytes wearing the uploader's interface — `.name` + `.getvalue()`.

    Every premium reader downstream touches only those two, so an automated
    fetch needs no parallel code path: column detection, the wrong-slot check
    and the minute bucketing all run on fetched data exactly as on an upload."""

    def __init__(self, data, name):
        super().__init__(data)
        self.name = name


@st.cache_data(show_spinner="Fetching premium from Grafana…")
def _premium_bytes(index_name, day, report_scope_value="STOCKS"):
    """(csv bytes, filename) for one index on one day.

    Cached so a rerun — a timeframe click, a filter — does not re-hit Grafana.
    Bytes rather than the object, because cache_data pickles what it returns.

    `report_scope_value` picks MCX's own pinned dashboards and 00:00-23:55
    fetch window over the Stocks default — an explicit argument (not read
    off the module-level scope switch) so it is also part of this cache's
    key, same reasoning as _process_all's report_scope_value. Window starts
    at 00:00, not the 15:30 order-session start: confirmed live 27-11-2026
    that Grafana's real MCX premium data starts around 09:25."""
    import premium_fetcher

    _group = "instances" if report_scope_value == "STOCKS" else "mcx_instances"
    _window = ({} if report_scope_value == "STOCKS"
              else {"start_at": "00:00", "end_at": "23:55"})
    try:
        rows = premium_fetcher.fetch(index_name, day, group=_group, **_window)
    except SystemExit as exc:
        # the fetcher is a CLI at heart and exits on failure; SystemExit is not
        # an Exception, so uncaught it would sail straight past every caller
        # here and kill the Streamlit script run outright
        raise RuntimeError(str(exc).strip() or "Grafana fetch failed")
    if not rows:
        raise RuntimeError(
            f"Grafana returned no premium for {index_name} on {day:%d-%b-%Y}. "
            "Confirmed the underlying Redis data goes back weeks, so this is "
            "more likely a non-trading day, or the instances having rotated "
            f"which index they run since then — {index_name} may have been "
            "on a different host on that date than it is today.")
    return (premium_fetcher.csv_text(rows).encode("utf-8-sig"),
            premium_fetcher.filename(index_name, day))



# the expiry is NOT parsed from the strike symbols (their formats are too
# ambiguous to trust) — every symbol of an index shares the session's single
# expiry, entered here and applied as a label in the strikes section.
# Automated mode pre-fills it with Fyers' nearest LISTED expiry (chain_expiries
# already handles the "today's weekly just delisted" trap) — still a plain
# text input underneath, so a wrong auto-fetch is just typed over.
@st.cache_data(ttl=3600, show_spinner=False)
def _nearest_expiry(index):
    dates, reason = marketdata.chain_expiries(index)
    return (dates[0].strftime("%d%b%y").upper() if dates else None), reason

# The symbol universe these expiry inputs cover follows the Report scope
# radio — Stocks' 3 indexes or MCX's 6 commodities — the same way the
# premium/volume fetch controls above do. tv.STOCKS_SEGMENTS/MCX_SEGMENTS
# (not tv.current_scope_segments()) because set_report_scope() only runs
# inside _process_all() on a Process click — nothing has called it yet this
# far up the page.
_expiry_segments = tv.STOCKS_SEGMENTS if report_scope == "STOCKS" else tv.MCX_SEGMENTS

_expiry_defaults, _expiry_problems = {}, {}
if AUTOMATED and fetch_date == date.today():
    for _idx in _expiry_segments:
        _val, _why = _nearest_expiry(_idx)
        if _val:
            _expiry_defaults[_idx] = _val
        else:
            _expiry_problems[_idx] = _why
elif AUTOMATED:
    st.caption(
        f"ℹ️ No auto-filled expiry for **{fetch_date:%d-%b-%Y}** — nearest-"
        "expiry lookup only reflects Fyers' live listing (today), not a past "
        "day. Type each index's expiry manually below, or rely on the "
        "**Fetch index volume now** run above if it resolved one."
    )
if AUTOMATED:
    # The volume fetch above resolves + uses an actual expiry per index — more
    # authoritative than the quick chain_expiries lookup, since it's the
    # expiry the fetched numbers are actually for. Overrides where present,
    # whatever fetch_date is — it reflects what was actually fetched.
    for _idx, _exp in st.session_state.get("volume_fetch_expiries", {}).items():
        _expiry_defaults[_idx] = _exp.strftime("%d%b%y").upper()
        _expiry_problems.pop(_idx, None)

# One text input per segment in the current scope, 3 per row (2 rows for
# MCX's 6) — expiry_inputs is read below instead of 3 fixed named
# variables, so this works for either scope's segment count.
expiry_inputs = {}
for _row_start in range(0, len(_expiry_segments), 3):
    _row_cols = st.columns(3)
    for _col, _idx in zip(_row_cols, _expiry_segments[_row_start:_row_start + 3]):
        with _col:
            expiry_inputs[_idx] = st.text_input(
                f"{_idx} expiry", value=_expiry_defaults.get(_idx, ""),
                placeholder="e.g. 28JUL26", key=f"expiry_input_{_idx}",
                help="The expiry of every "
                     f"{_idx} strike in the orderbook (one expiry per "
                     f"{'index' if report_scope == 'STOCKS' else 'symbol'} "
                     "per day). Shown as the chain's expiry label — strikes "
                     "themselves are read from the symbols.")
if _expiry_problems:
    st.caption("⏸️ Could not auto-fetch nearest expiry for "
               + ", ".join(f"{i} ({w})" for i, w in _expiry_problems.items())
               + " — enter it manually above.")

@st.cache_data(show_spinner=False)
def _algo_options_from_mtm(mtm_bytes, mtm_name):
    """The algo choices for the segregation / slippage multiselects, read
    straight from the uploaded MTM so they are pickable BEFORE the first
    Process."""
    try:
        if str(mtm_name).lower().endswith(".csv"):
            df = pd.read_csv(io.BytesIO(mtm_bytes))
        else:
            df = pd.read_excel(io.BytesIO(mtm_bytes), sheet_name=0)
        algo_col = next((c for c in df.columns if str(c).strip().upper() == "ALGO"), None)
        if algo_col is None:
            return []
        algos = df[algo_col].dropna().unique()
        try:
            algos = sorted(algos, key=float)
        except (TypeError, ValueError):
            algos = sorted(algos, key=str)
        return [seg._algo_val(a) for a in algos]
    except Exception:
        return []


_known_algos = []
if summary_file is not None:
    _known_algos = _algo_options_from_mtm(summary_file.getvalue(), summary_file.name)
if summary2_file is not None:
    _known_algos = _known_algos + [
        a for a in _algo_options_from_mtm(summary2_file.getvalue(), summary2_file.name)
        if a not in _known_algos]
if not _known_algos:
    _known_algos = st.session_state.get("dor", {}).get("slip_algo_options", [])

@st.cache_data(show_spinner=False)
def _scope_preview(all_user_bytes, all_user_name, dte_value):
    """(running accounts after the drop, in scope for this DTE, POS, INT) —
    shown next to the uploader so the scope is visible before Processing."""
    all_users = seg.read_all_users(io.BytesIO(all_user_bytes), all_user_name)
    return (len(all_users), *seg.scope_stats(all_users, dte_value))


if all_user_file is not None:
    try:
        _running, _in_scope, _n_pos, _n_int = _scope_preview(
            all_user_file.getvalue(), all_user_file.name, dte)
        _alias_src = ("the added aliases" if alias_bytes is not None
                      else "`aliases.json`")
        try:
            _n_alias = len(seg.load_user_aliases(
                io.BytesIO(alias_bytes) if alias_bytes is not None else None,
                alias_name))
            _alias_note = f" · **{_n_alias}** user alias(es) from {_alias_src}"
        except Exception as exc:
            _alias_note = f" · ⚠️ alias map unreadable ({exc})"
        st.caption(
            f"All User sheet: **{_running}** running account(s) after the "
            f"`DLR ACC` / `NOT RUNNING` drop · **{_in_scope}** in scope for "
            f"**{dte}** (POS {_n_pos} · INT {_n_int})" + _alias_note + "."
        )
    except Exception as exc:
        st.error(f"Could not read the All User sheet: {exc}")

dev_col, seg_col, slip_col, btn_col = st.columns([1, 1.5, 1.5, 1])
with dev_col:
    deviation = st.number_input(
        "Outlier deviation (× MAD)",
        min_value=0.1, max_value=10.0, value=2.0, step=0.5,
        help="A user is an outlier when their Lots per Cr is more than this "
             "many robust deviations (MAD) away from their algo's median.",
    )
with seg_col:
    seg_algos_input = st.multiselect(
        "Segregation — algos to include (empty = all)",
        options=_known_algos, default=_known_algos, key="seg_algos_input",
        help="Which algos the Int / Pos+Int segregation pivot and its KPI "
             "summary cover — dashboard and DOR.html. Populated as soon as "
             "the User MTM is uploaded; empty = every algo.",
    )
with slip_col:
    slip_algos_input = st.multiselect(
        "Slippage — algos to analyse (empty = all)",
        options=_known_algos, default=_known_algos, key="slip_algos_input",
        help="Populated as soon as the User MTM is uploaded; leaving it empty "
             "analyses every algo. Applies to the dashboard AND the DOR.html report.",
    )
with btn_col:
    st.write("")  # aligns the button with the input
    st.write("")
    process_clicked = st.button(
        "Process",
        type="primary",
        disabled=(orderbook_file is None or summary_file is None
                  or all_user_file is None),
    )


# ---------------------------------------------------------------------------
# Processing — one pass computes both reports
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def _process_all(ob_bytes, ob_name, mtm_bytes, mtm_name, mtm2_bytes, mtm2_name,
                 all_user_bytes, all_user_name, dte_value, alias_bytes, alias_name,
                 mlob_bytes, mlob_name, deviation_value, schema, report_scope_value):
    # `schema` only serves as part of the cache key: when the report columns
    # change, stale cached rows from an older code version are not reused.
    # `report_scope_value` ("STOCKS"/"MCX") is also an explicit argument (not
    # just set as a side effect before calling) so st.cache_data's argument
    # hash changes with it — otherwise identical file bytes uploaded under
    # different report scopes could incorrectly return a stale cached result.
    # Named report_scope_value, not report_scope/scope, to avoid colliding
    # with the DTE-account `scope` local variable below.
    tv.set_report_scope(report_scope_value)
    multiplier = Decimal(str(deviation_value))

    # Segregation first — its Int / Positional classification also splits the
    # trade value users. The classification comes from the All User sheet,
    # narrowed to the accounts the selected DTE covers; both MTM files read
    # the SAME scope map, since it is keyed on the user id alone and each
    # compiled row simply looks itself up (nothing is consumed or shared, so
    # no routing between the two files is needed).
    all_users = seg.read_all_users(io.BytesIO(all_user_bytes), all_user_name)
    scope = seg.dte_scope(all_users, dte_value)
    # accounts the two files name differently (MTM XLDH142 = sheet CC04) —
    # the uploaded map wins over the on-disk aliases.json for this run
    aliases = seg.load_user_aliases(
        io.BytesIO(alias_bytes) if alias_bytes else None, alias_name)

    comp_df = seg.read_compiled(io.BytesIO(mtm_bytes), mtm_name)
    comp2_df = seg.read_compiled(io.BytesIO(mtm2_bytes), mtm2_name) if mtm2_bytes else None
    comp = seg.prepare_comp(comp_df, scope, aliases=aliases)
    comp2 = (seg.prepare_comp(comp2_df, scope, aliases=aliases)
             if comp2_df is not None else None)
    report_date = seg.infer_report_date(comp)

    # Unclassified accounts carry no Int / Pos+Int type into the trade value
    # and orders tables either — a blank type, which _resolve_type already
    # handles, rather than a fabricated Intraday row.
    type_map = {}
    for c in (comp, comp2):
        if c is None or not seg.is_classified(c):
            continue
        servers = (c["SERVER"].map(seg._server_key) if "SERVER" in c.columns
                   else [""] * len(c))
        type_map.update({
            (tv_user_key(uid), srv): ("Int" if t == "Intraday" else "Pos+Int")
            for uid, srv, t in zip(c["UserID"], servers, c["Type"])
            if t != seg.UNCLASSIFIED
        })
    type_map = type_map or None

    # Trade value — allocations merged across both MTMs (the orderbook is
    # combined); on a (user, server) present in both, the primary wins.
    # The orderbook is read ONCE with every status: the trade value and
    # strikes use the COMPLETE subset, the orders summary needs them all.
    all_orders = read_orderbook(io.BytesIO(ob_bytes), ob_name, all_statuses=True)
    orders = [o for o in all_orders if o.status == "COMPLETE"]
    allocations = read_allocations(io.BytesIO(mtm_bytes), mtm_name)
    if mtm2_bytes:
        for key, entries in read_allocations(io.BytesIO(mtm2_bytes), mtm2_name).items():
            existing = allocations.setdefault(key, [])
            seen = {e["server"] for e in existing}
            existing.extend(e for e in entries if e["server"] not in seen)
    # a newer export carries no SERVER column — recover it per user from the
    # User MTM before anything matches on it
    all_orders, server_fill = fill_missing_servers(all_orders, allocations)
    orders = [o for o in all_orders if o.status == "COMPLETE"]

    # the orderbook writes the BASE user id where the MTM writes the account
    # (JSR129 vs JSR129A31) — resolve those by prefix within the server before
    # anything reads an algo, or the user drops out of every algo table
    aliases = add_user_aliases(allocations, all_orders)

    # Accounts in neither the User MTM nor aliases.json are dropped from every
    # calculation. They carry no algo, allocation or type, so they could only
    # ever sit in the "-" row while still inflating the headline totals — the
    # report would then add up to more than it can attribute. What went is
    # reported below the KPI, never dropped silently.
    all_orders, unmatched_drop = drop_unmatched(all_orders, allocations)
    orders = [o for o in all_orders if o.status == "COMPLETE"]

    # every uploaded orderbook is duplicate-checked on
    # user + date + order id + symbol before anything is aggregated
    # Strike validation band, derived from the day's own High / Low rather
    # than a hardcoded rupee range. Only the indexes the orderbook actually
    # traded are fetched — BANKNIFTY is absent most days. If the fetch fails
    # the band comes from the orderbook's own unambiguous spaced symbols.
    ob_indexes = indexes_in_orderbook(all_orders)
    band_levels, _band_problems = ({}, {})
    if report_date and ob_indexes:
        band_levels, _band_problems = marketdata.fetch_index_levels(
            report_date, indexes=ob_indexes)
    bands = strike_bands(band_levels)
    if len(bands) < len(ob_indexes):
        fallback = reference_bands_from_symbols(o.symbol for o in all_orders)
        for name in ob_indexes:
            if name not in bands and name in fallback:
                bands[name] = fallback[name]

    deduped, ob_dup = dedup_orders_with_report(orders, "orderbook")
    tv_rows = aggregate(deduped, allocations, multiplier, type_map, dte=dte_value)
    # Trade Value and Orders are reported PER INDEX — lot sizes (and so lots
    # per Cr) differ per index, and one pooled median would belong to none of
    # them. Each index's outlier bands are computed within that index.
    tv_by_segment = split_rows_by_segment(tv_rows, multiplier, dte=dte_value)
    multi_count, multi_map = multi_index_users(tv_rows)
    strikes = strike_report(deduped, allocations, bands)
    # the orders summary splits per MTM exactly like the trade value tables —
    # one table over ALL servers would compare a per-MTM Algo Summary against
    # an everything Orders Summary and the user counts could never agree
    # lots fired per minute / algo / colour category — the intraday chart's
    # dots. Built from ALL statuses so failed orders are visible, and from the
    # raw list (not the deduped one) is deliberately avoided: duplicates would
    # inflate the lots exactly as they would inflate the trade value.
    lots_chart = lots_timeline(dedup_orders(all_orders), allocations)
    # MS volume: our own traded QUANTITY per minute, comparable with an
    # exchange volume figure. The market side comes from the uploaded
    # volume_fetcher.py workbook, not from here.
    ms_volume = volume_timeline(dedup_orders(all_orders))

    order_rows = order_summary(all_orders, allocations, type_map, bands)
    orders_by_segment = {}
    for segment in sorted({o.segment for o in all_orders}):
        orders_by_segment[segment] = order_summary(
            [o for o in all_orders if o.segment == segment], allocations,
            type_map, bands)

    # Portfolio analysis (optional MLOB). Read a SECOND time with
    # keep_key_cols=True for db_raw below — the analysis path above does not
    # need Date/Order ID/Symbol, but persisting the raw rows does.
    pf_groups = None
    mlob_dup = None
    mlob_raw = None
    if mlob_bytes:
        mlob, mlob_dup = read_mlob(io.BytesIO(mlob_bytes), mlob_name)
        pf_groups = portfolio_groups(mlob, allocations)
        mlob_raw, _ = read_mlob(io.BytesIO(mlob_bytes), mlob_name, keep_key_cols=True)

    return {
        # stored (not re-derived live from tradevalue's module-level switch
        # at render time) because _process_all is @st.cache_data'd — on a
        # cache hit this function body, including set_report_scope() above,
        # does not re-run, so a later script rerun could otherwise read
        # whichever scope a DIFFERENT, more recent Process click last set
        "report_scope": tv.current_report_scope(),
        "report_segments": tv.current_scope_segments(),
        "tv_rows": tv_rows,
        "tv_by_segment": tv_by_segment,
        "multi_index": (multi_count, multi_map),
        "aliases": aliases,
        "unmatched_drop": unmatched_drop,
        "order_count": len(orders),
        "allocation_count": len(allocations),
        "strikes": strikes,
        "order_rows": order_rows,
        "lots_chart": lots_chart,
        "ms_volume": ms_volume,
        "ob_indexes": ob_indexes,
        "orders_by_segment": orders_by_segment,
        "portfolio_groups": pf_groups,
        "pivot_rows": seg.pivot_rows(comp),
        "pivot_stats": seg.comp_stats(comp),
        # data-quality probe: the compiled sheet ships an MTM column that is
        # only filled where Unrealized != 0, so it is recomputed — surfaced so
        # the correction is visible rather than silent
        "mtm_check": seg.mtm_column_mismatch(comp_df),
        # duplicate checks on the two files that can carry repeats; the User
        # MTM and All User sheets are pre-checked upstream and not tested here
        "dup_checks": [r for r in (ob_dup, mlob_dup) if r],
        "server_fill": server_fill,
        # diagnostic lookup for the "unclassified" sheet — covers every All
        # User row, dropped ones included, so it can say WHY an account fell out
        "all_user_ref": seg.all_user_reference(all_users),
        "comp": comp,
        "comp2": comp2,
        "date": report_date,
        "dte": dte_value,
        "scope_size": len(scope),
        "alias_count": len(aliases),
        # which compiled accounts actually matched under a different id
        "alias_hits": sorted({
            (str(u), str(a)) for c in (comp, comp2) if c is not None
            for u, a in zip(c["UserID"], c["All User ID"]) if str(a)
        }),
        # RAW pieces, kept only so the database save (below, OUTSIDE this
        # @st.cache_data function — a cache hit would skip a DB write made
        # in here) has something to write without re-parsing every file a
        # second time. comp_df/comp2_df are the compiled sheet BEFORE
        # prepare_comp's enrichment — the raw columns a "user_mtm" table
        # row should carry, not the derived Type/AdjRealized/etc comp has.
        "db_raw": {
            "all_users": all_users,
            "all_orders": all_orders,
            "comp_df": comp_df,
            "comp2_df": comp2_df,
            "mlob_raw": mlob_raw,
        },
    }


def _save_to_database(result, dte):
    """Persist one Process run's account-level data — all_user, orderbook,
    user_mtm, multileg_orders — into the `dor` MySQL database, overwriting
    that date. Runs for BOTH Automated and Manual mode identically: this
    reads only `result["db_raw"]`, which _process_all() builds the same
    way regardless of data_source.

    `dte` is the sidebar's own current DTE selection, passed in explicitly
    (rather than read as a global) — at live-save time this IS the DTE the
    report was actually run with, no filename to parse the way
    backfill_upload.py has to for an already-produced day-folder.

    A missing/misconfigured database is a WARNING, not an error — DOR must
    keep working for anyone who has not run setup_database.py yet, or
    whose MySQL happens to be down today. The xlsx/html the user actually
    came for has already been produced by the time this runs."""
    import datetime as _dt

    try:
        report_date = _dt.datetime.strptime(result["date"], "%d-%m-%Y").date()
    except (ValueError, TypeError):
        st.warning(
            "⚠️ Could not save to the database — no report date could be "
            f"read from the compiled MTM's Date column (got {result['date']!r}). "
            "The xlsx/html downloads below are unaffected."
        )
        return

    try:
        import db_writer
    except ImportError as exc:
        st.caption(f"ℹ️ Database save skipped — {exc}.")
        return

    raw = result["db_raw"]
    try:
        n_users = db_writer.save_all_user(report_date, raw["all_users"])
        n_orders = db_writer.save_orderbook(report_date, raw["all_orders"])
        n_mtm = db_writer.save_user_mtm(report_date, raw["comp_df"], raw["comp2_df"])
        n_mlob = (db_writer.save_multileg_orders(report_date, raw["mlob_raw"])
                 if raw["mlob_raw"] is not None else 0)
        db_writer.save_report_dte(report_date, dte)
    except Exception as exc:
        st.warning(
            f"⚠️ Saved the report, but the database write failed for "
            f"{report_date:%d-%b-%Y}: {type(exc).__name__}: {exc}\n\n"
            "The xlsx/html downloads below are unaffected — only the "
            "database history for this date did not update."
        )
        return

    st.caption(
        f"💾 Saved to database for **{report_date:%d-%b-%Y}** (**{dte}**) — "
        f"{n_users} all_user, {n_orders} orderbook, {n_mtm} user_mtm"
        + (f", {n_mlob} multileg_orders" if raw["mlob_raw"] is not None else "")
        + " row(s)."
    )

    # index_vol / index_premium — Manual mode's uploaded-workbook sources.
    # (Automated mode saves these separately, right where it fetches them,
    # since Process doesn't re-fetch what the fetch buttons already pulled.)
    # Same "warning, not error" treatment as the block above: a bad save
    # here must never block the xlsx/html downloads the user is here for.
    _vol_rows = st.session_state.get("volume_upload_rows")
    if _vol_rows:
        try:
            _n_vol = db_writer.save_index_vol(report_date, _vol_rows)
            st.caption("💾 Saved uploaded index_vol for "
                      + ", ".join(f"{idx} ({n})" for idx, n in _n_vol.items()) + ".")
        except Exception as exc:
            st.warning(f"⚠️ Database save failed for the uploaded index_vol "
                      f"({report_date:%d-%b-%Y}): {type(exc).__name__}: {exc}")

    _prem_rows = st.session_state.get("premium_upload_rows")
    if _prem_rows:
        try:
            _n_prem = db_writer.save_index_premium(report_date, _prem_rows)
            st.caption("💾 Saved uploaded index_premium for "
                      + ", ".join(f"{idx} ({n})" for idx, n in _n_prem.items()) + ".")
        except Exception as exc:
            st.warning(f"⚠️ Database save failed for the uploaded index_premium "
                      f"({report_date:%d-%b-%Y}): {type(exc).__name__}: {exc}")


def _signature():
    return (
        orderbook_file.name if orderbook_file else None,
        summary_file.name if summary_file else None,
        summary2_file.name if summary2_file else None,
        all_user_file.name if all_user_file else None,
        tuple(sorted(st.session_state.get("user_aliases", {}).items())),
        mlob_file.name if mlob_file else None,
        # one premium upload per index, so the signature carries them all;
        # `premium_file` (the charted index's one) does not exist yet here
        tuple(sorted((idx, f.name) for idx, f in premium_files.items() if f)),
        deviation,
        dte,
    )


if process_clicked:
    try:
        with st.spinner("Processing…"):
            result = _process_all(
                orderbook_file.getvalue(), orderbook_file.name,
                summary_file.getvalue(), summary_file.name,
                summary2_file.getvalue() if summary2_file else None,
                summary2_file.name if summary2_file else None,
                all_user_file.getvalue(), all_user_file.name,
                dte,
                alias_bytes,
                alias_name,
                mlob_file.getvalue() if mlob_file else None,
                mlob_file.name if mlob_file else None,
                deviation,
                tuple(REPORT_HEADER + STRIKE_ALGO_HEADER + STRIKE_CHAIN_HEADER
                      + PORTFOLIO_SUMMARY_HEADER
                      # bump when the engine changes shape or parsing rules,
                      # so cached results from an older build are not reused
                      + ORDER_SUMMARY_HEADER
                      + ["chain-breakdown-v1", "strike-only-v3",
                         "user-alias-v1", "mcx-scope-v1", STATE_VERSION]),
                report_scope,
            )
        _all_algos = pd.concat(
            [result["comp"]["ALGO"]]
            + ([result["comp2"]["ALGO"]] if result["comp2"] is not None else [])
        ).dropna().unique()
        st.session_state["dor"] = {
            **result, "deviation": deviation, "signature": _signature(),
            "state_version": STATE_VERSION,
            "slip_algo_options": [seg._algo_val(a) for a in sorted(_all_algos, key=float)],
        }
        _save_to_database(result, dte)
    except Exception as exc:
        st.error(f"Processing failed: {exc}")


# MTM = Realized P&L + Unrealized P&L, computed per account from the uploaded
# User MTM (the sheet's own MTM column is not used — it is only populated where
# Unrealized is non-zero). All three are shown so the sum is verifiable.
PIVOT_COLS = ["Section", "ALGO", "SERVER", "No. of Users", "MAX LOSS", "ALLOCATION",
              "Realized P&L", "Unrealized P&L", "MTM", "MTM %",
              "No. of SL Hit Users"]

# ---------------------------------------------------------------------------
# Results
# ---------------------------------------------------------------------------
dor_state = st.session_state.get("dor")
if dor_state is None:
    st.info("Upload the orderbook, the Compiled User MTM and the All User Details "
            "sheet, pick the DTE in the sidebar, then click **Process**.")
    st.stop()

# A result computed by an older build can be missing fields this page now
# reads — the dashboard re-renders from session_state on every interaction,
# so without this guard a shape change surfaces as a raw KeyError traceback.
if dor_state.get("state_version") != STATE_VERSION:
    st.session_state.pop("dor", None)
    st.info("The app was updated since these results were computed — "
            "click **Process** to recompute.")
    st.stop()

if dor_state["signature"] != _signature():
    st.warning("Inputs changed since the last run — click **Process** to refresh the results.")

# Downloads sit here, right under the inputs — but the workbook and the HTML
# can only be built once every section below has been computed. A container
# reserves the slot now and is filled at the very end of the script, so the
# buttons render at the top without moving the work that produces them.
downloads_slot = st.container()

tv_rows = dor_state["tv_rows"]
used_deviation = dor_state["deviation"]
used_multiplier = Decimal(str(used_deviation))
report_date = dor_state["date"]

# ---- Index day High / Low ----
# The date is PRE-FILLED from the data (the compiled MTM's Date column) but
# stays editable: the index series is fetched per date, so a missing or wrong
# Date column must not strand the report, and a past day can be re-charted
# without touching the uploads.
st.subheader("Market data")
_dc1, _dc2 = st.columns([1, 3])
with _dc1:
    try:
        _default_date = marketdata._as_date(report_date) if report_date else fetch_date
    except ValueError:
        _default_date = fetch_date
    market_date = st.date_input(
        "Market date", value=_default_date, format="DD-MM-YYYY",
        help="Which trading day's index data to fetch. Pre-filled from the "
             "User MTM's Date column — change it only to override.",
    )
_market_date_text = f"{market_date:%d-%m-%Y}"
if report_date and _market_date_text != report_date:
    st.warning(
        f"⚠️ Market date **{_market_date_text}** differs from the report date "
        f"**{report_date}** read from the User MTM. The index levels and the "
        "chart will describe a different day than the book below."
    )

_levels, _level_problems = _index_levels(
    market_date, tuple(dor_state.get("ob_indexes") or ()))
if _levels:
    with _dc2:
        lvl_cols = st.columns(len(_levels))
        for col, (idx_name, lv) in zip(lvl_cols, _levels.items()):
            col.metric(
                f"{idx_name} mid", f"{lv['mid']:,.2f}",
                help=f"High {lv['high']:,.2f} · Low {lv['low']:,.2f} · "
                     f"Open {lv['open']:,.2f} · Close {lv['close']:,.2f} ({lv['symbol']})",
            )
    st.caption(f"Index day High / Low for **{_market_date_text}** · "
               "ATM anchor = (High + Low) / 2.")
if _level_problems:
    st.warning(
        "Could not fetch " + ", ".join(sorted(_level_problems))
        + f" for {_market_date_text} — " + list(_level_problems.values())[0]
        + ". Enter the day mid manually below to still centre the chain."
    )

# manual override — only for the indexes the fetch could not resolve
_manual_mids = {}
if _level_problems:
    man_cols = st.columns(len(_level_problems))
    for col, idx_name in zip(man_cols, sorted(_level_problems)):
        with col:
            _manual_mids[idx_name] = st.number_input(
                f"{idx_name} day mid (manual)", min_value=0.0, value=0.0,
                step=50.0, key=f"manual_mid_{idx_name}",
                help="0 = not set; the chain then simply is not centred for "
                     "this index.",
            )

if not tv_rows:
    st.warning("No completed NIFTY / BANKNIFTY / SENSEX orders found in the orderbook.")
    st.stop()

# ---- Per-index groups (Trade Value + Orders) and per-MTM groups (Segregation).
# The segregation pivot has no index dimension — it reports account P&L, which
# a User MTM states per account, not per index — so it stays split per MTM file.
tv_by_segment = dor_state.get("tv_by_segment") or {}
orders_by_segment = dor_state.get("orders_by_segment") or {}
comp2 = dor_state.get("comp2")


def _mtm_label(comp_src, suffix, fallback):
    """Name a User MTM by the indexes its own servers actually traded."""
    servers = (set(comp_src["SERVER"].map(seg._server_key))
               if "SERVER" in comp_src.columns else set())
    idx = sorted({r["segment"] for r in tv_rows
                  if tv_server_key(r["server"]) in servers})
    return ("/".join(idx) or fallback) + suffix


mtm_label1 = mtm_label2 = None
if comp2 is not None:
    mtm_label1 = _mtm_label(dor_state["comp"], " (primary MTM)", "Primary")
    mtm_label2 = _mtm_label(comp2, " (secondary MTM)", "Secondary")


def _pnl_color(value):
    """Profit green / loss red for the Realized, Unrealized and MTM columns."""
    if pd.isna(value) or value == 0:
        return ""
    return ("color:#15803D;font-weight:600" if value > 0
            else "color:#DC2626;font-weight:600")


def _arrow_safe(df):
    """Make a display frame convertible to Arrow, in place-ish.

    Summary tables put a label in a numeric column — algo 1 beside "Sub-Total"
    or "Overall", a server COUNT beside "VS1", "" beside a number. Arrow cannot
    type a column like that, so Streamlit logs a full traceback on every render
    and then silently applies its own fix. Coercing the genuinely mixed columns
    to text keeps the tables identical and the log readable. Display only —
    the Excel and HTML builders keep the real numbers."""
    out = df.copy()
    for col in out.columns:
        if out[col].dtype != object:
            continue
        kinds = {type(v) for v in out[col] if v is not None and v == v}
        if len(kinds) > 1:
            out[col] = out[col].map(
                lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
                else str(v))
    return out


def _styled_pivot(pivot_rows_view):
    pivot_df = pd.DataFrame(
        [
            {
                "Section": r["Section"],
                "ALGO": r["ALGO"],
                "SERVER": r["SERVER"],
                "No. of Users": r["Users"],
                "MAX LOSS": r["MaxLoss"],
                # display convention: the stored allocation is in hundreds
                "ALLOCATION": r["Allocation"] * 100,
                "Realized P&L": r["Realized"],
                "Unrealized P&L": r.get("Unrealized", 0),
                "MTM": r["MTM"],
                "MTM %": r["Return"],
                "No. of SL Hit Users": r["SLHit"],
            }
            for r in pivot_rows_view
        ],
        columns=PIVOT_COLS,
    )
    pivot_df = _arrow_safe(pivot_df)
    row_kinds = [r["kind"] for r in pivot_rows_view]

    def _pivot_row_style(row):
        kind = row_kinds[row.name]
        if kind == "subtotal":
            style = "background-color:#EDF0F5; color:#1F2937; font-weight:600"
        elif kind == "algototal":
            style = "background-color:#DCE3EC; color:#1F2937; font-weight:700"
        elif kind == "grandtotal":
            style = "background-color:#D1C9E1; color:#1F2937; font-weight:700"
        else:
            return [""] * len(row)
        return [style] * len(row)

    return (
        pivot_df.style
        .apply(_pivot_row_style, axis=1)
        .set_properties(**{"text-align": "center"})
        .map(_pnl_color, subset=["Realized P&L", "Unrealized P&L", "MTM"])
        .format({
            "MAX LOSS": format_crore, "ALLOCATION": format_crore,
            "Realized P&L": format_crore, "Unrealized P&L": format_crore,
            "MTM": format_crore, "MTM %": "{:.2f}",
        })
    )


# ---- Segregation (first) — one block per MTM file ----
st.header("Segregation Pivot (Int / Pos+Int)")
algo_options = dor_state.get("slip_algo_options") or [
    seg._algo_val(a) for a in sorted(dor_state["comp"]["ALGO"].dropna().unique(), key=float)]
picked_seg_algos = seg_algos_input or algo_options
_used_dte = dor_state.get("dte", dte)
st.caption(
    (f"Report date: {report_date} · " if report_date else "")
    + f"DTE: **{_used_dte}** ({dor_state.get('scope_size', 0)} account(s) in scope) · "
    + "Algos included (from the inputs at the top): "
    + ", ".join(str(a) for a in picked_seg_algos)
)
st.caption(
    "**MTM = Realized P&L + Unrealized P&L**, computed per account from the uploaded "
    "User MTM; **MTM %** = MTM / Allocation. Every summary figure is aggregated from the "
    "**MTM Data** sheet in the Excel download."
)
# isinstance, not a bare .get: a result left by a build whose mtm_check had a
# different shape must degrade to "no note" rather than a raw traceback. The
# STATE_VERSION guard above is the real defence — this is the seatbelt for the
# next time that bump is forgotten.
# ---- Duplicate checks on the uploaded files ----
for _dup in dor_state.get("dup_checks") or []:
    if _dup.get("skipped"):
        st.caption(
            f"⚠️ **{_dup['label']}** — duplicate check skipped, the file is "
            f"missing the key column(s): {', '.join(_dup['skipped'])}."
        )
    elif _dup["colliding"]:
        _samples = ", ".join(f"`{' | '.join(str(p) for p in k)}` ×{n}"
                             for k, n in _dup["samples"][:3])
        st.caption(
            f"🔁 **{_dup['label']}** — {format_indian(_dup['surplus'])} duplicate "
            f"row(s) across {format_indian(_dup['colliding'])} key(s), removed "
            f"before any aggregation. {format_indian(_dup['rows'])} rows in → "
            f"{format_indian(_dup['distinct'])} unique. Sample: {_samples}"
            + (f" · ⚠️ {_dup['unkeyable']} row(s) had no usable order id and "
               "bypassed the check" if _dup.get("unkeyable") else "")
        )
    else:
        st.caption(
            f"✅ **{_dup['label']}** — no duplicates "
            f"({format_indian(_dup['rows'])} rows, all keys distinct)."
        )

_mtm = dor_state.get("mtm_check")
if isinstance(_mtm, dict) and _mtm.get("mismatch"):
    # report what was measured — the gap in rupees, not two crore-rounded
    # totals that can render identically when they differ by < 50,000
    _kinds = []
    if _mtm["blank"]:
        _kinds.append(f"{_mtm['blank']} left blank (0)")
    if _mtm["differs"]:
        _kinds.append(f"{_mtm['differs']} carrying a different value")
    st.caption(
        f"ℹ️ The uploaded sheet's own **MTM** column disagrees with "
        f"Realized + Unrealized on **{_mtm['mismatch']} of {_mtm['rows']}** rows"
        + (" — " + ", ".join(_kinds) if _kinds else "")
        + f". Book total: **₹{format_indian(_mtm['gap'])}** "
        + ("higher" if _mtm["gap"] >= 0 else "lower")
        + " than the column reports"
        + (f" (affected: {', '.join(f'`{u}`' for u in _mtm['users'][:5])}"
           + (" …" if len(_mtm["users"]) > 5 else "") + ")" if _mtm["users"] else "")
        + ". That column is **ignored** — MTM is recomputed from "
          "Realized + Unrealized on every row, so the figures above are unaffected."
    )
_alias_hits = dor_state.get("alias_hits") or []
if _alias_hits:
    st.caption(
        f"ℹ️ {len(_alias_hits)} account(s) matched the All User sheet under a "
        "different id (the User MTM and the sheet name them differently): "
        + ", ".join(f"`{mtm}` → `{au}`" for mtm, au in _alias_hits[:8])
        + (" …" if len(_alias_hits) > 8 else "")
        + " — from the alias map, so they are classified instead of falling "
          "into Unclassified."
    )

seg_views = [(None, dor_state["comp"])]
if comp2 is not None:
    seg_views = [(mtm_label1, dor_state["comp"]), (mtm_label2, comp2)]
seg_dor_sections = []
for sec_label, comp_src in seg_views:
    comp_seg = comp_src[comp_src["ALGO"].map(seg._algo_val).isin(picked_seg_algos)]
    sec_stats = seg.comp_stats(comp_seg)
    sec_rows = seg.pivot_rows(comp_seg)
    seg_dor_sections.append({"label": sec_label, "stats": sec_stats, "rows": sec_rows})
    grand_view = next(r for r in sec_rows if r["kind"] == "grandtotal")
    if sec_label:
        st.subheader(sec_label)
    # nothing matched the All User sheet -> no Positional / Intraday counts
    tiles = [("Accounts", str(sec_stats["accounts"]))]
    if sec_stats["positional"] is not None:
        tiles += [("Positional", str(sec_stats["positional"])),
                  ("Intraday", str(sec_stats["intraday"]))]
    if sec_stats.get("unclassified"):
        tiles += [("Unclassified", str(sec_stats["unclassified"]))]
    tiles += [("Allocation", format_crore(grand_view["Allocation"] * 100)),
              ("Realized P&L", format_crore(grand_view["Realized"])),
              ("Unrealized P&L", format_crore(grand_view.get("Unrealized", 0))),
              ("MTM", format_crore(grand_view["MTM"])),
              ("MTM %", f"{grand_view['Return']:.2f}")]
    for col, (label, value) in zip(st.columns(len(tiles)), tiles):
        col.metric(label, value)
    st.dataframe(_styled_pivot(sec_rows), width="stretch", hide_index=True,
                 height=600 if len(seg_views) == 1 else 420)
    if sec_stats.get("unclassified"):
        st.caption(
            f"⚠️ {sec_stats['unclassified']} account(s) in this MTM are outside the "
            f"**{_used_dte}** scope — absent from the All User sheet, dropped as "
            "`DLR ACC` / `NOT RUNNING`, or running on other days. They are grouped in "
            "the **Unclassified** section at the bottom of the pivot and carry no "
            "Int / Pos+Int type in the Trade Value and Orders tables. Algo totals "
            "cover classified accounts only; the Grand Total covers everything."
        )

# ---- Slippage (realized loss % beyond max-loss %) ----
st.header("Max SL Slippage Analysis")
st.caption(
    "ML % = MAX LOSS / ALLOCATION; Realized ML % = |Realized P&L| / ALLOCATION — measured "
    "on the realized loss, not MTM, because a max-loss stop is about what was actually "
    "booked. Plain ratios of allocation, same convention as MTM %. "
    "An account has slippage only when Realized "
    "ML % exceeds ML % by at least 0.1 (1.00 → 1.09 is not slippage; 1.10 is). Avg Slippage = "
    "average Realized ML % of the algo's slippage accounts; **Major** = slippage accounts "
    "above their algo's average, plus the lone slippage account of an algo — with one "
    "account the average *is* that account, so it is that algo's worst by definition."
)
all_slip_algos = dor_state.get("slip_algo_options") or [
    seg._algo_val(a) for a in sorted(dor_state["comp"]["ALGO"].dropna().unique(), key=float)]
picked_slip_algos = slip_algos_input or all_slip_algos
st.caption(f"Algos analysed (from the inputs at the top): "
           f"{', '.join(str(a) for a in picked_slip_algos)}")
# slippage covers every account — both MTM files together when two are given
comp_all = (pd.concat([dor_state["comp"], comp2], ignore_index=True)
            if comp2 is not None else dor_state["comp"])
comp_sel = comp_all[comp_all["ALGO"].map(seg._algo_val).isin(picked_slip_algos)]
slip_rows = seg.slippage_rows(comp_sel)
slip_algo, slip_overall = seg.slippage_summary(slip_rows, comp_sel)
slip_majors = seg.major_slippages(slip_rows, slip_algo)
# accounts with an allocation but no configured max loss are not judged at all
slip_no_sl = seg.no_sl_accounts(comp_sel)
if slip_no_sl:
    st.caption(
        f"ℹ️ {len(slip_no_sl)} account(s) carry an allocation but **MAX LOSS = 0**, so no "
        "stop-loss is configured — they are **excluded** from this analysis (ML % would be "
        "0, making any loss past the threshold read as slippage against a limit that never "
        "existed) and listed in the Excel **no_sl_Acc** sheet: "
        + ", ".join(f"`{n['UserID']}`" for n in slip_no_sl[:8])
        + (" …" if len(slip_no_sl) > 8 else "")
    )
slip_empty_note = ("-- No slippage today --"
                   if len(picked_slip_algos) == len(all_slip_algos)
                   else "-- No slippage in the selected algos --")
if not slip_rows:
    st.info(slip_empty_note)
else:
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Accounts", format_indian(slip_overall["accounts"]))
    k2.metric("Slippage Accounts", slip_overall["slipped"])
    k3.metric("Avg Slippage %", f"{slip_overall['avg_slippage']:.2f}")
    k4.metric("Major Slippages", len(slip_majors))
    sl1, sl2 = st.columns(2)
    with sl1:
        st.subheader("Avg Slippage per Algo")
        df_slip_sum = pd.DataFrame(
            [
                [s["ALGO"], s["accounts"], s["slipped"],
                 round(s["avg_slippage"], 2) if s["avg_slippage"] is not None else None]
                for s in slip_algo + [slip_overall]
            ],
            columns=seg.SLIP_SUMMARY_HEADERS,
        )
        st.dataframe(_arrow_safe(df_slip_sum).style.set_properties(**{"text-align": "center"}),
                     width="stretch", hide_index=True)
    with sl2:
        st.subheader("Major Slippages")
        if slip_majors:
            df_majors = pd.DataFrame(
                [
                    [seg._algo_val(r["ALGO"]), r["SERVER"], r["UserID"], r["Alias"],
                     format_indian(r["Allocation"]), format_crore(r["MaxLoss"]),
                     format_indian(r["Realized"]),
                     round(r["MLPct"], 2), round(r["RealizedMLPct"], 2),
                     round(r["DiffPct"], 2), round(r["AlgoAvgSlippage"], 2)]
                    for r in slip_majors
                ],
                columns=seg.SLIP_MAJOR_HEADERS,
            )
            st.dataframe(_arrow_safe(df_majors).style.set_properties(**{"text-align": "center"}),
                         width="stretch", hide_index=True)
        else:
            st.info("No slippage account is above its algo's average.")

# ---- Trade Value (after the pivot) ----
st.header("Trade Value")
totals = report_totals(tv_rows)
matched = len({r["user_id"] for r in tv_rows if r["allocation"] is not None})

# One KPI row PER INDEX rather than one pooled row — lot sizes differ per
# index (same reason the Algo Summary below is split per index), so a single
# combined "Total Lots" mixes NIFTY/SENSEX/BANKNIFTY (or, on an MCX run,
# CRUDEOIL/GOLD/.../SILVERM) lots into one number nobody can act on. Same
# report_totals() call as before, just once per index instead of once over
# everything. dor_state["report_segments"] (set at the top of _process_all
# via tradevalue.set_report_scope) picks the right universe for whichever
# report scope THIS stored result used — read from the stored result rather
# than the live tradevalue module switch, which a later Process click under
# a different scope could have since moved on from.
_tv_index_order = [i for i in (dor_state.get("report_segments") or ())
                   if i in tv_by_segment]
tv_index_totals = [(idx, report_totals(tv_by_segment[idx])) for idx in _tv_index_order]
# Same per-index rows as tv_index_totals above, as an Algo -> Int / Pos+Int
# -> Server drill-down instead of pooled — feeds the DOR.html Trade Value
# section's Algo / Server breakdown pivot (dor.py's build_dor_html
# tv_pivots param).
tv_pivots = [(idx, trade_value_pivot(tv_by_segment[idx])) for idx in _tv_index_order]
for idx, idx_totals in tv_index_totals:
    st.caption(f"**{idx}**")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Users", format_indian(idx_totals["users"]))
    c2.metric("Orders", format_indian(idx_totals["orders"]))
    c3.metric("Total Lots", format_indian(idx_totals["lots"]))
    c4.metric("Total Trade Value", format_crore(idx_totals["trade_value"]))

st.caption(f"Outliers: beyond {used_deviation:g} robust deviation(s) (MAD) from each algo + type group's median Lots per Cr.")
if matched < totals["users"]:
    st.caption(
        f"Allocation matched for {matched} of {totals['users']} users "
        f"({dor_state['allocation_count']} users in the summary); unmatched users have a blank Allocation."
    )

st.caption(
    "All columns count users. Outliers are judged per user on **Lots per Cr** — combined "
    "lots ÷ normalise, where normalise = allocation / 1,00,000 (sub-1-Cr allocations "
    "normalise fractionally: 80,000 → 0.8, … 20,000 → 0.2) — so Below + In + Above = "
    "Total Users (only users with no usable allocation carry no flag). Pick an algo below "
    "to see its outlier user ids."
)
# one Algo Summary (and its own outlier bands) PER INDEX — lot sizes differ
# per index, so a pooled median would belong to none of them
tv_view_groups = ([(idx, rows) for idx, rows in tv_by_segment.items()]
                  or [(None, tv_rows)])
_multi_count, _multi_map = dor_state.get("multi_index") or (0, {})
if _multi_count and len(tv_view_groups) > 1:
    st.caption(
        f"⚠️ {_multi_count} user(s) traded more than one index, so they appear in "
        "more than one table below and each index judges them **independently**. "
        "In every table their **Lots per Cr** is that index's lots over their "
        "**whole** allocation — a partial-exposure figure — so a user who splits "
        "capital across indexes reads lower than a single-index peer deploying "
        "the same capital, and can show as *Below average range* without actually "
        "under-trading. Such users are marked **⚠ also trades …** in the outlier "
        "lists."
    )
tv_dor_sections = []
for gi, (group_label, group_rows) in enumerate(tv_view_groups):
    st.subheader("Algo Summary" + (f" — {group_label}" if group_label else ""))
    summary_rows = algo_summary(group_rows, used_multiplier, dte=_used_dte)
    user_obs = user_lot_observations(group_rows, used_multiplier, dte=_used_dte)
    # mark the users whose ratio here is a partial exposure, and of what
    for _o in user_obs:
        _others = [i for i in _multi_map.get(_o["user_id"], []) if i != group_label]
        _o["also_trades"] = _others
    tv_dor_sections.append({"label": group_label, "summary": summary_rows,
                            "obs": user_obs})
    df_summary = pd.DataFrame([format_summary_row(s) for s in summary_rows],
                              columns=SUMMARY_HEADER)
    st.dataframe(_arrow_safe(df_summary).style.set_properties(**{"text-align": "center"}),
                 width="stretch", hide_index=True)

    _summary_labels = [f"Algo {s['algo']}" + (f" · {s['user_type']}" if s["user_type"] else "")
                       for s in summary_rows]
    algo_pick = st.selectbox(
        "Outlier users — pick an algo / type",
        ["—"] + _summary_labels,
        key=f"summary_drill_{gi}",
    )
    if algo_pick != "—":
        picked = summary_rows[_summary_labels.index(algo_pick)]
        flagged = [o for o in user_obs
                   if o["algo"] == picked["algo"] and o["trade_date"] == picked["trade_date"]
                   and o["user_type"] == picked["user_type"]
                   and o["outlier"] in ("Below average range", "Above average range")]
        flagged.sort(key=lambda o: ((0, o["lots_per_cr"]) if o["outlier"].startswith("Below")
                                    else (1, -o["lots_per_cr"])))
        if flagged:
            df_flagged = pd.DataFrame(
                [[o["user_id"], o["server"], round(float(o["lots_per_cr"])),
                  format_indian(o["lots"]), o["outlier"],
                  ("⚠ also trades " + ", ".join(o["also_trades"]))
                  if o.get("also_trades") else ""] for o in flagged],
                columns=["User ID", "Server", "Lots per Cr", "Lots", "Outlier",
                         "Partial exposure"],
            )
            st.dataframe(_arrow_safe(df_flagged).style.set_properties(**{"text-align": "center"}),
                         width="stretch", hide_index=True)
        else:
            st.info("No outlier users in this algo.")

# ---- Orders Summary (below Trade Value) ----
st.header("Orders Summary")
order_rows = dor_state.get("order_rows") or []
st.caption(
    "Every **option** order fired, whatever its outcome, per algo and Int / Pos+Int "
    "type — futures rows are excluded (same scope as the strikes section), so a rejected "
    "FUT order can't invent an algo row in an index that algo never traded. "
    "**Executed** = COMPLETE orders; "
    "**Failed/Cancelled/Rejected** = cancelled + rejected; **Pending** = still live at "
    "end of day (OPEN / OPEN_PENDING) — live is not failed, so they are kept apart. "
    "**Hedge** and **VAR** count the **executed** "
    "orders tagged `h_…` / `v_…` — they are a slice of **Executed**, never of Total "
    "Orders, so a cancelled hedge is counted in Failed like any other cancellation. "
    "Algo and "
    "type are resolved exactly as in the Trade Value rows, so the two tables agree; the "
    "one legitimate difference is a user whose *every* order in an index failed — shown "
    "here, absent from that index's Trade Value table. Users with no MTM entry have "
    "neither algo nor type and collect in the **—** row. Pick an algo below for its "
    "per-server split."
)
# split per index, exactly like the Trade Value Algo Summary above — so the
# two tables cover the same accounts and their user counts reconcile
order_view_groups = ([(idx, rows) for idx, rows in orders_by_segment.items()]
                     or [(None, order_rows)])
order_dor_sections = []
if not order_rows:
    st.info("No orders found in the orderbook.")
else:
    for oi, (order_label, group_order_rows) in enumerate(order_view_groups):
        order_dor_sections.append({"label": order_label, "rows": group_order_rows})
        if order_label:
            st.subheader(order_label)
        if not group_order_rows:
            st.info("No orders on these servers.")
            continue
        ord_totals = order_summary_totals(group_order_rows)
        df_orders = pd.DataFrame(
            [format_order_row(r) for r in group_order_rows]
            + [["Total", "", ord_totals["users"], ord_totals["orders"],
                ord_totals["executed"], ord_totals["failed"], ord_totals["margin"],
                ord_totals["other"], ord_totals["pending"], ord_totals["outside"],
                ord_totals["hedge"], ord_totals["var"]]],
            columns=ORDER_SUMMARY_HEADER,
        )
        n_order_rows = len(group_order_rows)

        def _order_total_style(row, _n=n_order_rows):
            style = ("background-color:#D1C9E1; color:#1F2937; font-weight:700"
                     if row.name == _n else "")
            return [style] * len(row)

        st.dataframe(
            df_orders.style
            .apply(_order_total_style, axis=1)
            .set_properties(**{"text-align": "center"})
            .format({c: format_indian for c in ORDER_SUMMARY_HEADER[2:]}),
            width="stretch", hide_index=True,
        )
        _aliases = dor_state.get("aliases") or {}
        if _aliases and oi == 0:
            st.caption(
                f"ℹ️ {len(_aliases)} orderbook account(s) carried the base user id where "
                "the User MTM carries the full account id (e.g. "
                + ", ".join(f"`{k[0]}` on `{k[1]}` → `{v}`"
                            for k, v in list(_aliases.items())[:4])
                + (" …" if len(_aliases) > 4 else "")
                + "); they were matched by prefix within the same server, so their "
                  "orders and lots now sit under the right algo instead of the — row."
            )
        unattributed = next((r for r in group_order_rows if not r["algo"]), None)
        if unattributed:
            ids = unattributed.get("user_ids") or []
            st.caption(
                f"**—** = {unattributed['users']} user(s) that fired orders but appear "
                "in no User MTM, so they have no algo and no Int / Pos+Int type "
                "(the Trade Value Algo Summary leaves them out entirely)"
                + (": " + ", ".join(ids) if ids else "")
            )
        _order_labels = [f"Algo {r['algo'] or '—'}"
                         + (f" · {r['user_type']}" if r["user_type"] else "")
                         for r in group_order_rows]
        order_pick = st.selectbox("Server view — pick an algo / type",
                                  ["—"] + _order_labels, key=f"orders_drill_{oi}")
        if order_pick != "—":
            picked_order = group_order_rows[_order_labels.index(order_pick)]
            df_order_servers = pd.DataFrame(
                [[s["server"], s["users"], s["orders"], s["executed"], s["failed"],
                  s["margin"], s["other"], s["pending"], s["outside"],
                  s["hedge"], s["var"]]
                 for s in picked_order["servers"]],
                columns=ORDER_SERVER_HEADER,
            )
            st.dataframe(
                df_order_servers.style.set_properties(**{"text-align": "center"})
                .format({c: format_indian for c in ORDER_SERVER_HEADER[1:]}),
                width="stretch", hide_index=True,
            )


# ---- Portfolio analysis (from the MLOB) ----
def _centered(df):
    df = _arrow_safe(df)
    return (df.style.set_properties(**{"text-align": "center"})
            .map(_pnl_color, subset=["PnL"])
            .format({"PnL": format_indian, "Total Orders": format_indian}))


def _portfolio_tables(report, key_prefix):
    """Three views of one portfolio report: the algo summary (default), a
    per-server view for a chosen algo, and a per-user view for a chosen
    server."""
    if not report["algos"]:
        st.info(f"No portfolio name contains \"{report['pattern']}\".")
        return
    total = report["total"]
    df_algos = pd.DataFrame(
        [[a["algo"], a["n_servers"], a["users"], a["portfolios"], a["orders"], round(a["pnl"])]
         for a in report["algos"]]
        + [["Total", "", total["users"], total["portfolios"], total["orders"], round(total["pnl"])]],
        columns=["Algo", "No. of Server", "Portfolio Executed Users", "No. of Portfolio",
                 "Total Orders", "PnL"],
    )
    st.dataframe(_centered(df_algos), width="stretch", hide_index=True)

    d1, d2 = st.columns(2)
    with d1:
        algo_choice = st.selectbox(
            "Server view — pick an algo",
            ["—"] + [f"Algo {a['algo']}" for a in report["algos"]],
            key=f"{key_prefix}_algo",
        )
    if algo_choice == "—":
        return
    algo_row = report["algos"][[f"Algo {a['algo']}" for a in report["algos"]].index(algo_choice)]
    df_servers = pd.DataFrame(
        [[algo_row["algo"], s["server"], s["users"], s["portfolios"], s["orders"], round(s["pnl"])]
         for s in algo_row["server_rows"]],
        columns=PORTFOLIO_SUMMARY_HEADER,
    )
    st.dataframe(_centered(df_servers), width="stretch", hide_index=True)
    with d2:
        server_choice = st.selectbox(
            "User view — pick a server",
            ["—"] + [s["server"] for s in algo_row["server_rows"]],
            key=f"{key_prefix}_server",
        )
    if server_choice == "—":
        return
    server_row = next(s for s in algo_row["server_rows"] if s["server"] == server_choice)
    df_users = pd.DataFrame(
        [[u["user_id"], u["portfolios"], u["orders"], round(u["pnl"])] for u in server_row["user_rows"]],
        columns=["User ID", "No. of Portfolio", "Total Orders", "PnL"],
    )
    st.dataframe(_centered(df_users), width="stretch", hide_index=True)


pf_groups = dor_state.get("portfolio_groups")
if pf_groups is not None:
    st.header("Portfolio Analysis")
    st.caption(
        "From the Multileg Orders (MLOB), COMPLETED Orders only. "
        "PnL = Σ sell (Avg Price × Filled Qty) − Σ buy (Avg Price × Filled Qty). "
        "The algo comes from the User MTM matching; users with no MTM entry inherit "
        "their server's algo. Total Orders = the COMPLETE entries of the portfolios."
    )
    st.subheader(f"{DEFAULT_PORTFOLIO_PATTERN} Portfolio Analysis")
    _portfolio_tables(portfolio_report(pf_groups, DEFAULT_PORTFOLIO_PATTERN), "pf_qs")
    pc1, pc2 = st.columns(2)
    with pc1:
        picked_name = st.selectbox(
            "Analyze another portfolio — type to filter the names",
            ["—"] + sorted({g["portfolio"] for g in pf_groups}),
            key="pf_pick",
        )
    with pc2:
        custom_pattern = st.text_input(
            "…or analyse a name fragment (aggregates every match)",
            key="pf_custom", placeholder="e.g. WT3% or PPP — leave empty to skip",
        ).strip()
    if picked_name != "—":
        st.subheader(f"{picked_name} Portfolio Analysis")
        _portfolio_tables(portfolio_report(pf_groups, picked_name), "pf_pick_tbl")
    if custom_pattern:
        st.subheader(f"{custom_pattern} Portfolio Analysis")
        _portfolio_tables(portfolio_report(pf_groups, custom_pattern), "pf_custom_tbl")

# ---- Strikes ----
st.header("Strikes Traded")
# Orders removed because their account is in neither the User MTM nor
# aliases.json. Shown, not hidden: this shrinks Total Orders, and a total that
# quietly changed is worse than one that explains itself.
_dropped = dor_state.get("unmatched_drop") or {}
if _dropped:
    _names = ", ".join(f"`{u}` ({s}, {n})" for (u, s), n in
                       sorted(_dropped.items(), key=lambda kv: -kv[1])[:8])
    st.caption(
        f"ℹ️ **{sum(_dropped.values()):,} order(s)** from **{len(_dropped)} account(s)** "
        "were dropped from every calculation — the ids appear in neither the "
        "**User MTM** nor **aliases.json**, so they carry no algo, allocation "
        f"or type: {_names}"
        + (" …" if len(_dropped) > 8 else "")
        + ". Add a mapping to `aliases.json` to bring one back."
    )

strikes = dor_state["strikes"]
seg_counts = {}
for r in strikes["per_strike"]:
    seg_counts[r["segment"]] = seg_counts.get(r["segment"], 0) + 1
st.caption(
    f"{len(strikes['per_strike'])} distinct strikes traded"
    + (" (" + " · ".join(f"{s}: {n}" for s, n in sorted(seg_counts.items())) + ")" if seg_counts else "")
    + " — a strike is one contract: index + strike + CE/PE; every symbol format "
    "(e.g. NIFTY21JUL26…, NIFTY26721… and the spaced forms) counts as one. The "
    "expiry per index comes from the expiry inputs at the top."
)
chain = strike_chain(strikes["per_strike"])
segments = sorted(chain)

# expiry per index from the inputs at the top — a pure display label (one
# orderbook holds a single expiry per index); "NA" when not entered
expiry_map = {}
for idx_name, entered in expiry_inputs.items():
    entered = entered.strip().upper()
    if entered:
        expiry_map[idx_name] = entered
label_of = {s: expiry_map.get(s, "NA") for s in segments}
expiry_labels = sorted(set(label_of.values()))
missing_expiry = sorted(s for s in segments if s not in expiry_map)
if missing_expiry:
    st.info("No expiry entered for " + ", ".join(missing_expiry)
            + " — enter it in the inputs at the top to label the chain "
              "(shown as NA until then).")

# day-mid per index -> the chain's ATM. Fetched (High + Low) / 2 first, with
# any manual entry filling in the indexes the fetch could not resolve.
mids = marketdata.mids_from(_levels, _manual_mids)

# ---- Intraday charts — ONE PER INDEX that traded ----
# Normally NIFTY and SENSEX; a third appears on days BANKNIFTY is in the book
# (or, on an MCX run, whichever of CRUDEOIL/GOLD/GOLDM/NATURALGAS/SILVER/
# SILVERM traded). Read dor_state["report_scope"] (set inside _process_all,
# stored with the rest of the processed result) rather than the live Report
# scope radio — the user may have flipped that AFTER this Process run, and
# the chart must match what was actually processed, not what is currently
# selected in the sidebar.
st.header("Intraday Charts")
_chart_scope = dor_state.get("report_scope") or "STOCKS"
_chart_universe = (marketdata.INDEX_SYMBOLS if _chart_scope == "STOCKS"
                   else marketdata.MCX_SYMBOLS)
_chart_abbr = marketdata.INDEX_ABBR if _chart_scope == "STOCKS" else marketdata.MCX_ABBR
_chart_choices = [s for s in _chart_universe if s in segments]
chart_payloads = []
if not _chart_choices:
    st.info("No index traded in this orderbook, so there is nothing to chart.")
# Index option volume — read from the workbook volume_fetcher.py writes, in
# the same format whether that workbook was fetched in-process above or
# uploaded by hand. An explicit upload wins over a freshly fetched one.
_volume_source = volume_file if volume_file is not None else (
    io.BytesIO(volume_bytes) if volume_bytes else None)
_index_vol, _index_vol_problems, _index_vol_notes = {}, {}, {}
if _volume_source is not None:
    try:
        (_index_vol, _index_vol_problems,
         _index_vol_notes) = marketdata.read_volume_sheets(_volume_source)
    except Exception as exc:                       # unreadable / not a workbook
        st.warning(f"Volume workbook could not be read ({type(exc).__name__}: "
                   f"{exc}). The volume panel shows MS volume only.")
for _idx, _why in _index_vol_problems.items():
    st.caption(f"ℹ️ {_idx} index volume — {_why}")
# The expiry the workbook covers, shown against the one entered for the report.
# A mismatch means the market line is a DIFFERENT contract from the traded one
# and the MS share is meaningless — cheap to show, expensive to miss.
for _idx in _chart_choices:
    _note = _index_vol_notes.get(_idx)
    if not _note:
        continue
    _want = marketdata.parse_expiry(expiry_map.get(_idx, ""), market_date)
    _got = marketdata.parse_expiry(_note.split(maxsplit=1)[-1], market_date)
    if _want and _got and _want != _got:
        st.warning(
            f"⚠️ {_idx}: the volume workbook covers **{_got:%d-%b-%Y}** but the "
            f"report's expiry is **{_want:%d-%b-%Y}**. These are different "
            "contracts — the market-volume line and the MS share do not "
            "compare. Regenerate with `volume_fetcher.py --expiry "
            f"{_want:%d%b%y}` (only possible before that expiry is delisted)."
        )
    else:
        st.caption(f"ℹ️ {_idx} index volume — {_note}")
_missing_vol = [i for i in _chart_choices if i not in _index_vol]
if _volume_source is not None and _missing_vol:
    st.caption("ℹ️ No index-volume sheet for " + ", ".join(_missing_vol)
               + " — run `volume_fetcher.py` for that index. The panel shows "
                 "MS volume only.")

for chart_index in _chart_choices:
    st.markdown(f"**{chart_index}**")
    chart_payload = None
    if _chart_scope == "STOCKS":
        _points, _chart_problem = _index_intraday(market_date, chart_index)
    else:
        # MCX has no yfinance ticker — the day price series comes from that
        # commodity's own Grafana "Index" panel instead (see
        # _mcx_index_intraday / premium_fetcher.fetch_index_series).
        _points, _chart_problem = _mcx_index_intraday(market_date, chart_index)
    if _chart_problem:
        st.warning(f"No intraday series for {chart_index} on "
                   f"{_market_date_text} — {_chart_problem}. The chart is "
                   "omitted from the report.")
        chart_payload = None
    elif not _points:
        st.warning(
            (f"No 1-minute bars for {chart_index} on {_market_date_text}. "
             "Yahoo keeps 1-minute history for roughly 30 days, so an older "
             "report date returns nothing at this granularity.")
            if _chart_scope == "STOCKS" else
            (f"No price series for {chart_index} on {_market_date_text} from "
             "its Grafana Index panel.")
        )
        chart_payload = None
    else:
        # series is a LIST so the premium line (and the algo-driven series
        # after it) are appended here without touching the renderer
        chart_payload = {
            "index": chart_index,
            "date": _market_date_text,
            # tooltip reads "Index (SX)" / "Premium" — the short forms are far
            # easier to scan at a hover point than the full index names
            "series": [{"name": f"Index ({_chart_abbr.get(chart_index, chart_index)})",
                        "axis": "left", "points": _points}],
            # dots: lots fired per minute, split by algo and colour category
            "lots": (dor_state.get("lots_chart") or {}).get(chart_index),
            "volume": {
                "ms": (dor_state.get("ms_volume") or {}).get(chart_index) or [],
                "index": _index_vol.get(chart_index) or [],
            },
        }
        if _chart_scope == "STOCKS":
            # the NSE/BSE closing auction window — MCX has no equivalent
            # documented, so this is left out of an MCX chart rather than
            # guessed at
            chart_payload["shade"] = ["15:15", "15:40"]
            chart_payload["shade_label"] = "auction / extended window"
            # axis ticks snap to these: index to the nearest 50, premium to 1.
            # Left as the renderer's own {left: 50, right: 1} default for MCX
            # (omitted here) — a single fixed tick size would not fit every
            # commodity's price scale (CRUDEOIL vs GOLD vs SILVER).
            chart_payload["axis_step"] = {"left": 50, "right": 1}
        st.caption(
            f"📈 {chart_index} — {format_indian(len(_points))} one-minute bars "
            f"({_points[0][0]} → {_points[-1][0]}), bucketed to the timeframe "
            "chosen in the report."
        )

    # ---- Premium line — reused from the button, fetched here, or uploaded ----
    # Preference order: a file uploaded into this index's slot (Manual mode)
    # > the "Fetch index premium now" button's result for this index/date, if
    # that was pressed > a lazy fetch here as a last resort, for exactly the
    # case the button does not cover — the date is read from the data and is
    # not known that early, so a button run against a DIFFERENT date (or
    # never pressed at all) still falls through to one Grafana call here,
    # same as before this button existed.
    premium_file = premium_files.get(chart_index)
    _premium_handled = False
    if premium_file is None and AUTOMATED and chart_payload is not None:
        _fetched_results = st.session_state.get("premium_fetch_results") or {}
        _fetched_date = st.session_state.get("premium_fetch_date")
        if chart_index in _fetched_results and _fetched_date == market_date.isoformat():
            _premium_handled = True
            _rows, _reason = _fetched_results[chart_index]
            if _rows:
                import premium_fetcher
                premium_file = _Fetched(
                    premium_fetcher.csv_text(_rows).encode("utf-8-sig"),
                    premium_fetcher.filename(chart_index, market_date))
                st.caption("🔗 Premium reused from the **Fetch index premium "
                           f"now** run above — `{premium_file.name}`.")
            else:
                # the real cause from the button's own fetch, named verbatim —
                # Grafana is MegaServe's own live dashboard, so this is a
                # specific, checkable reason (no instance running this index
                # right now, host unreachable, non-trading day), not a vague
                # "fetch failed"
                st.error(
                    f"**The Fetch index premium now run above failed for "
                    f"{chart_index}.**\n\n{_reason}\n\n"
                    "Press the button again, or switch **Data source** to "
                    "**Manual** in the sidebar and upload the "
                    f"{_chart_abbr.get(chart_index, chart_index)} "
                    "premium file."
                )
    if (premium_file is None and not _premium_handled and AUTOMATED
            and chart_payload is not None and not fetch_enabled.get(chart_index, True)):
        st.caption(f"⏸️ Automated fetch is off for **{chart_index}** — the "
                   "chart shows the index and the lots dots only. Turn it on "
                   "in the sidebar to fetch its premium from Grafana.")
    if (premium_file is None and not _premium_handled and AUTOMATED
            and chart_payload is not None and fetch_enabled.get(chart_index, True)):
        try:
            _bytes, _name = _premium_bytes(chart_index, market_date,
                                           report_scope_value=_chart_scope)
            premium_file = _Fetched(_bytes, _name)
            st.caption(f"🔗 Premium fetched from Grafana — `{_name}`.")
        except Exception as exc:
            # loud, not a silent fall back to an empty uploader: a report that
            # quietly lost its premium line is a report nobody notices is wrong.
            # str(exc) here is _premium_bytes' own RuntimeError text, which
            # already carries the real cause from Grafana/premium_fetcher
            # verbatim (not a generic "fetch failed") — see its docstring.
            st.error(
                f"**Grafana premium fetch failed for {chart_index}.**\n\n"
                f"{exc}\n\n"
                "Switch **Data source** to **Manual** in the sidebar and upload "
                f"the {_chart_abbr.get(chart_index, chart_index)} "
                "premium file."
            )
    if premium_file is None and not AUTOMATED and chart_payload is not None:
        st.caption(f"No premium file uploaded for **{chart_index}** — the chart "
                   "shows the index and the lots dots only.")
    if premium_file is not None and chart_payload is not None:
        try:
            _pdf, _guess = marketdata.read_premium(
                io.BytesIO(premium_file.getvalue()), premium_file.name)
        except Exception as exc:
            st.error(f"Could not read the premium file: {exc}")
            _pdf = None
        if _pdf is not None and not _pdf.empty:
            st.markdown("**Premium data — column mapping**")
            _cols = list(_pdf.columns)
            _none = "— none —"

            def _pick(label, key, guessed, optional=False):
                opts = ([_none] + _cols) if optional else _cols
                default = guessed if guessed in opts else opts[0]
                return st.selectbox(label, opts, index=opts.index(default),
                                    key=f"prem_{key}_{chart_index}")

            pc1, pc2, pc3, pc4 = st.columns(4)
            with pc1:
                _t_col = _pick("Time column", "time", _guess["time"])
            with pc2:
                _v_col = _pick("Premium column", "value", _guess["value"])
            with pc3:
                _d_col = _pick("Date column", "date", _guess["date"], optional=True)
            with pc4:
                _i_col = _pick("Index column", "index", _guess["index"], optional=True)

            # the file was uploaded into a named slot, so the index is already
            # known — detection is used only to catch a file in the wrong slot
            _prem_index = chart_index
            _detected, _how = marketdata.detect_index(
                _pdf, _guess, premium_file.name)
            if _detected and _detected != chart_index:
                st.warning(
                    f"⚠️ This file was uploaded under **{chart_index}** but "
                    f"looks like **{_detected}** ({_how}). Check you have not "
                    "swapped the premium files."
                )
            elif _detected:
                st.caption(f"🔎 Confirmed as **{_detected}** from {_how}.")

            _prem_points, _prem_meta = marketdata.premium_series(
                _pdf, _t_col, _v_col,
                date_col=None if _d_col == _none else _d_col,
                index_col=None if _i_col == _none else _i_col,
                index_name=None if _i_col == _none else _prem_index,
            )

            if _prem_meta["dates"] and _market_date_text not in _prem_meta["dates"]:
                st.warning(
                    f"⚠️ The premium file's date(s) "
                    f"({', '.join(_prem_meta['dates'])}) do not include the "
                    f"market date **{_market_date_text}** — the two lines would "
                    "describe different days."
                )
            if not _prem_points:
                st.error(
                    "No usable rows in the premium file with that mapping — "
                    f"{_prem_meta['dropped_time']} row(s) had no readable time "
                    f"and {_prem_meta['dropped_value']} no numeric value. "
                    "Check the Time and Premium columns above."
                )
            else:
                chart_payload["series"].append({
                    "name": "Premium", "axis": "right", "points": _prem_points,
                })
                st.caption(
                    f"💹 Premium: {format_indian(_prem_meta['used'])} minute(s) "
                    f"from {format_indian(_prem_meta['rows'])} row(s) "
                    f"({_prem_points[0][0]} → {_prem_points[-1][0]}, "
                    f"{_prem_points[0][1]:,.2f} → {_prem_points[-1][1]:,.2f})"
                    + (f" · {format_indian(_prem_meta['filtered_out'])} row(s) "
                       f"for other indexes ignored"
                       if _prem_meta["filtered_out"] else "")
                )
                with st.expander("Preview the parsed premium series"):
                    st.dataframe(
                        pd.DataFrame(_prem_points, columns=["Time", "Premium"]),
                        width="stretch", hide_index=True, height=240)

    if chart_payload is not None:
        chart_payloads.append(chart_payload)

s1, s2 = st.columns(2)
with s1:
    st.subheader("Strikes per Algo / Server")
    f1, f2 = st.columns(2)
    with f1:
        as_expiry = st.selectbox("Expiry", ["All"] + expiry_labels, key="as_expiry")
    with f2:
        as_index = st.selectbox("Index", ["All"] + segments, key="as_index")
    by_algo, as_distinct = {}, set()
    for r in strikes["by_algo_server"]:
        selected = [
            c for c in r["contracts"]
            if (as_expiry == "All" or label_of.get(c[0], "NA") == as_expiry)
            and (as_index == "All" or c[0] == as_index)
        ]
        if selected:
            bucket = by_algo.setdefault(r["algo"], {"servers": [], "contracts": set()})
            bucket["servers"].append([r["server"], len(selected)])
            bucket["contracts"].update(selected)
            as_distinct.update(selected)
    df_algo_strikes = pd.DataFrame(
        [[algo, len(b["servers"]), len(b["contracts"])] for algo, b in by_algo.items()],
        columns=["Algo", "No. of Server", "Strikes Traded"],
    )
    st.dataframe(_arrow_safe(df_algo_strikes).style.set_properties(**{"text-align": "center"}),
                 width="stretch", hide_index=True)
    st.caption(f"Total (distinct) strikes in this view: {format_indian(len(as_distinct))} — "
               "an algo's count is distinct across its servers, not the column sum.")
    strike_algo_pick = st.selectbox(
        "Server view — pick an algo",
        ["—"] + [f"Algo {algo}" for algo in by_algo],
        key="as_algo_drill",
    )
    if strike_algo_pick != "—":
        picked_algo = list(by_algo)[[f"Algo {a}" for a in by_algo].index(strike_algo_pick)]
        df_servers = pd.DataFrame(
            [[picked_algo, server, n] for server, n in sorted(by_algo[picked_algo]["servers"])],
            columns=STRIKE_ALGO_HEADER,
        )
        st.dataframe(df_servers.style.set_properties(**{"text-align": "center"}),
                     width="stretch", hide_index=True)
with s2:
    st.subheader("Lots per Strike — Option Chain")
    c_exp, c_idx, c_n = st.columns(3)
    with c_exp:
        expiry_label = st.selectbox("Expiry", expiry_labels, key="chain_expiry")
    with c_idx:
        index = st.selectbox("Index",
                             sorted(s for s in segments if label_of[s] == expiry_label),
                             key="chain_index")
    with c_n:
        n_around = st.number_input("No. of strikes", min_value=1, value=10, key="chain_n",
                                   help="Strikes shown above and below the ATM — applies "
                                        "when the index has a fetched day High / Low.")
    f_algo, f_h, f_v, f_s = st.columns([1.4, 1, 1, 1])
    breakdown_algos = sorted(
        {str(a) or "—" for r in strikes["per_strike"] for (a, _c) in r.get("breakdown", {})},
        key=lambda a: (0, int(a)) if a.isdigit() else (1, a))
    with f_algo:
        chain_algo = st.selectbox("Algo", ["All"] + breakdown_algos, key="chain_algo")
    with f_h:
        inc_hedge = st.checkbox("Hedge", value=True, key="chain_hedge")
    with f_v:
        inc_var = st.checkbox("VAR", value=True, key="chain_var")
    with f_s:
        inc_sqoff = st.checkbox("Sq-off", value=True, key="chain_sqoff")
    include = {"normal"}
    if inc_hedge:
        include.add("hedge")
    if inc_var:
        include.add("var")
    if inc_sqoff:
        include.add("sqoff")
    by_strike = {}
    for r in strikes["per_strike"]:
        if r["segment"] != index:
            continue
        total = sum(float(lots) for (a, cat), lots in r.get("breakdown", {}).items()
                    if cat in include
                    and (chain_algo == "All" or (str(a) or "—") == chain_algo))
        if total:
            cell = by_strike.setdefault(r["strike"], [0.0, 0.0])
            cell[0 if r["opt_type"] == "CE" else 1] += total
    chain_rows = [(ce, strike, pe) for strike, (ce, pe) in sorted(by_strike.items())]
    mid = mids.get(index)
    if mid and chain_rows:
        atm_i = min(range(len(chain_rows)), key=lambda i: abs(chain_rows[i][1] - mid))
        atm_strike = chain_rows[atm_i][1]
        chain_rows = chain_rows[max(0, atm_i - n_around):atm_i + n_around + 1]
        st.caption(f"Centred on ATM **{atm_strike}** (day mid {mid:g}) — "
                   f"±{n_around} strikes shown.")
    df_chain = pd.DataFrame(
        [[int(round(ce)), strike, int(round(pe))] for ce, strike, pe in chain_rows],
        columns=STRIKE_CHAIN_HEADER,
    )
    st.dataframe(
        df_chain.style.set_properties(**{"text-align": "center"})
        .format({"CE": format_indian, "PE": format_indian}),
        width="stretch", hide_index=True,
        column_config={"Strike": st.column_config.NumberColumn(format="plain")},
    )
    ce_total = sum(int(round(ce)) for ce, _, _ in chain_rows)
    pe_total = sum(int(round(pe)) for _, _, pe in chain_rows)
    st.caption(f"Total lots — CE: {format_indian(ce_total)} · PE: {format_indian(pe_total)} "
               f"· both: {format_indian(ce_total + pe_total)}")

st.subheader("Trade Value Rows")
df = pd.DataFrame([format_row(r) for r in tv_rows], columns=REPORT_HEADER)
st.dataframe(df.style.set_properties(**{"text-align": "center"}),
             width="stretch", hide_index=True)

# ---------------------------------------------------------------------------
# Build the Excel workbook and the shareable DOR.html. Both are rendered into
# `downloads_slot` at the top of the page once assembled.
# ---------------------------------------------------------------------------
workbook = Workbook()
workbook.remove(workbook.active)
add_report_sheets(workbook, tv_rows, used_multiplier,
                  summary_groups=([(f"summary {idx}"[:31], rows)
                                   for idx, rows in tv_by_segment.items()]
                                  or None),
                  dte=_used_dte)
# Verification table for the per-index KPI cards above — same report_totals()
# figures, Index as its own column so they can be checked against the
# "tradevalue" sheet's own Segment column without re-pivoting by hand.
from openpyxl.styles import Font as _Font
_idx_sheet = workbook.create_sheet("Index Totals")
_idx_sheet.append(["Index", "Users", "Orders", "Total Lots", "Trade Value"])
for _c in range(1, 6):
    _idx_sheet.cell(row=1, column=_c).font = _Font(bold=True)
for idx, idx_totals in tv_index_totals:
    _idx_sheet.append([idx, idx_totals["users"], idx_totals["orders"],
                       float(idx_totals["lots"]), float(idx_totals["trade_value"])])
for _r in range(2, 2 + len(tv_index_totals)):
    _idx_sheet.cell(row=_r, column=4).number_format = INDIAN_XLSX_FMT
    _idx_sheet.cell(row=_r, column=5).number_format = INDIAN_XLSX_FMT
_idx_sheet.freeze_panes = "A2"
add_strikes_sheet(workbook, strikes, expiry_map)
if orders_by_segment:
    for idx, rows in orders_by_segment.items():
        add_orders_sheet(workbook, rows, suffix=f" {idx}"[:24])
elif order_rows:
    add_orders_sheet(workbook, order_rows)
if pf_groups is not None:
    add_portfolio_sheet(workbook, portfolio_report(pf_groups, DEFAULT_PORTFOLIO_PATTERN))
_all_user_ref = dor_state.get("all_user_ref") or {}
seg.add_summary_sheets(workbook, dor_state["comp"], report_date,
                       all_user_ref=_all_user_ref)
if comp2 is not None:
    seg.add_summary_sheets(workbook, comp2, report_date, suffix=" 2",
                           all_user_ref=_all_user_ref)
excel_buffer = io.BytesIO()
workbook.save(excel_buffer)

# the DTE is part of the file name: the same date can be reported for 0DTE,
# 1DTE and 4DTE, and those are three different account scopes
_file_stem = f"DOR_{_used_dte}_{report_date or 'report'}"

# the report's slippage section carries the algo selection made in the
# inputs (same as the dashboard); the chain centres on the fetched day-mids;
# each MTM file gets its own segregation + Algo Summary section
dor_html = build_dor_html(
    report_date=report_date or "—",
    deviation=float(used_deviation),
    tv_totals=tv_index_totals,
    tv_pivots=tv_pivots,
    seg_sections=seg_dor_sections,
    tv_sections=tv_dor_sections,
    strikes=strikes,
    slippage={"summary": slip_algo, "overall": slip_overall, "majors": slip_majors,
              "empty_note": slip_empty_note, "no_sl": slip_no_sl},
    portfolio=pf_groups,
    mids=mids,
    expiry_map=expiry_map,
    order_sections=order_dor_sections,
    excel_bytes=excel_buffer.getvalue(),
    excel_filename=f"{_file_stem}.xlsx",
    dte=_used_dte,
    charts=chart_payloads,
)

# rendered into the slot reserved just under the inputs, so both buttons are
# reachable without scrolling past the whole dashboard
with downloads_slot:
    st.subheader("Downloads")
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "Download Excel — all data",
            data=excel_buffer.getvalue(),
            file_name=f"{_file_stem}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
        )
        st.caption("tradevalue · summary · Index Totals · Strikes"
                   + (" · Portfolio QS" if pf_groups is not None else "")
                   + " · unclassified · Summary · MTM Data · Slippage · no_sl_Acc")
    with d2:
        st.download_button(
            "Download DOR.html — shareable summary report",
            data=dor_html.encode("utf-8"),
            file_name=f"{_file_stem}.html",
            mime="text/html",
            type="primary",
            width="stretch",
        )
        st.caption("Self-contained styled report (summary only) — "
                   "share with any user or client.")
    st.divider()
