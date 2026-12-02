"""Trade value report.

Reads a compiled orderbook (CSV/Excel) plus the compiled user MTM summary
(CSV/Excel) and produces tradevalue.csv: trade value / lots per
(date, server, user, segment), with each user's ALLOCATION pulled from the
summary sheet (matched on user id).

Rules (same as the original report):
  - only F&O rows count, for whichever report scope is CURRENTLY selected —
    see set_report_scope(): Exchange must be BFO or NFO for a Stocks run
    (drops NSE/BSE cash rows like NIFTYBEES-EQ, whose quantities aren't lot
    multiples), or MCX for an MCX run (drops the NFO/BFO rows instead — the
    same orderbook/MLOB export can carry both kinds of rows mixed together);
  - only COMPLETE orders count;
  - duplicate orders are dropped on (user_id, date, order_id, exchg_order_id),
    keeping the first occurrence (lowest SNO);
  - symbols are classified into NIFTY / BANKNIFTY / SENSEX segments for a
    Stocks run, or CRUDEOIL / GOLD / GOLDM / NATURALGAS / SILVER / SILVERM
    for an MCX run (anything else is ignored);
  - lots = abs(quantity) / lot size, using the date-based lot-size history
    (a static lot size per the desk's own broker/exchange quantity
    convention for MCX — see _LOT_SIZE_BY_SEGMENT);
  - trade value = sum(avg price * quantity).

Usage:
    python tradevalue.py                                 # auto-pick files in this folder
    python tradevalue.py orderbook.csv -s user_mtm.xlsx  # explicit inputs
    python tradevalue.py -o report.csv                   # custom output name
    streamlit run app.py                                 # browser UI with file upload
"""

import argparse
import csv
import io
import logging
import re
import statistics
import sys
from collections import Counter, namedtuple
from statistics import NormalDist
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

logger = logging.getLogger(__name__)

SCRIPT_DIR = Path(__file__).resolve().parent
ORDERBOOK_PATTERN = "Compiled_Orderbook_*"
SUMMARY_PATTERN = "Compiled_User_MTM_*"
TABLE_SUFFIXES = (".csv", ".xlsx", ".xlsm", ".xls")
DEFAULT_OUTPUT = SCRIPT_DIR / "tradevalue.xlsx"

REPORT_HEADER = ["Date", "Server", "User ID", "Allocation", "Algo", "Type", "Segment",
                 "Order Count", "Quantity", "Lots", "Normalise", "Lots per Cr",
                 "Trade Value", "Outlier"]

SUMMARY_HEADER = ["Algo", "Type", "Total Users", "Median Lots per Cr", "Range",
                  "Below", "In", "Above"]

# Normalise base: allocation / 1,00,000 (stored value; 1,00,000 stored = 1 Cr
# in the x100 display convention). Every account normalises by it — 15,60,000
# -> 15.6, and the sub-1-Cr variations 80,000 / 60,000 / 40,000 / 20,000
# -> 0.8 / 0.6 / 0.4 / 0.2.
NORMALISE_BASE = Decimal(100000)

# 25L / 50L / 75L in the SAME stored (x100) convention as NORMALISE_BASE
# above: e.g. 25,00,000 real rupees / 100 = 25,000 stored. On a 1DTE/4DTE
# report an account can be mid-way through a Positional cycle, carrying one
# of these exact placeholder allocations that only reaches its real size on
# the cycle's 0DTE day — judging that account's Lots per Cr against a
# placeholder reads as a false outlier. Confirmed with the desk: on
# 1DTE/4DTE, an account whose COMBINED allocation is EXACTLY 25L, 50L, or
# 75L is excluded from the Lots-per-Cr judgment entirely (not counted in
# the median/band statistics, not flagged Below/Above) — see
# user_lot_observations. 0DTE always uses every account's real figure,
# since it already IS the cycle's final allocation.
TRADE_VALUE_PLACEHOLDER_ALLOCATIONS = {Decimal(25000), Decimal(50000), Decimal(75000)}


STRIKE_ALGO_HEADER = ["Algo", "Server", "Strikes Traded"]
STRIKE_CHAIN_HEADER = ["CE", "Strike", "PE"]
ORDER_SUMMARY_HEADER = ["Algo", "Type", "Total Users", "Total Orders", "Executed",
                        "Rejected", "Margin Rejection", "Others",
                        "Pending", "Out of market", "Hedge", "VAR"]
ORDER_SERVER_HEADER = ["Server", "Users", "Total Orders", "Executed",
                       "Rejected", "Margin Rejection", "Others",
                       "Pending", "Out of market", "Hedge", "VAR"]

# Status Message fragments that mean the order died for want of MARGIN, as
# opposed to price bands, instrument state, throttling or an unfilled IOC.
#
# Matched as case-insensitive SUBSTRINGS because the messages carry live
# amounts and account ids ("RED:Margin Shortfall:INR 65823.92 Available:INR
# 19499434.41 for C-7RA110084 [MTM_SINGLE_LEVEL]") — there is no fixed code to
# key on, only the wording.
#
# The desk supplied this list.
MARGIN_REJECT_MARKERS = (
    "red:sqroff shortfall",
    "rms:square off order margin exceeds",
    "margin exceeds",
    "rrm: collateral",
    "margin shortfall",
    "insufficient funds",
    "red:margin shortfall",
    "oems:[buy exposure limit for options]",
    "span limit",
)

# Markers that count as margin ONLY on a REJECTED row.
#
# "SAF:order is not open to cancel" is an order-state error on its face, and it
# appears on ordinary CANCELLED rows too — a cancel that lost a race with a
# fill, which has nothing to do with margin. It is a margin cause only where the
# status is REJECTED, which is the square-off-against-a-margin-call case. Taking
# the message alone would have swept in every benign late cancel.
REJECTED_ONLY_MARGIN_MARKERS = (
    "saf:order is not open to cancel",
)


def is_margin_reject(message, status=None):
    """True when a failure names a margin cause.

    Everything that fails and does NOT match is counted as "Others", so the two
    always add back to the failed total — no order can fall between them.

    `status` is required for the markers that only count when REJECTED; passing
    it is what keeps a cancelled order from being read as a margin failure."""
    text = str(message or "").lower()
    if any(marker in text for marker in MARGIN_REJECT_MARKERS):
        return True
    if str(status or "").upper() == "REJECTED":
        return any(marker in text for marker in REJECTED_ONLY_MARGIN_MARKERS)
    return False

# An order that is still live at end of day is NOT a failure — the real
# orderbook carries OPEN / OPEN_PENDING alongside CANCELLED and REJECTED, and
# lumping them together would report live orders as rejected.
PENDING_STATUSES = {"OPEN", "OPEN_PENDING", "TRIGGER_PENDING", "TRIGGER PENDING",
                    "AMO_SUBMITTED", "PENDING", "NEW"}

# The newer export writes "Filled" where the compiled orderbook wrote
# "COMPLETE", and both spellings of cancelled appear. Normalised on read so
# every downstream test can keep comparing against one vocabulary — without
# this, 80% of the executed orders in the 12-08-2026 file would be counted as
# failures.
STATUS_ALIASES = {
    "FILLED": "COMPLETE",
    "COMPLETED": "COMPLETE",
    "EXECUTED": "COMPLETE",
    "CANCELED": "CANCELLED",
}


def _normalise_status(value):
    text = str(value or "").strip().upper()
    return STATUS_ALIASES.get(text, text)


# One column can carry two orderings — 55,659 rows of the 12-08-2026 file read
# "12-08-2026 09:16:00" and 14,101 read "09:15:23 12-08-2026", as if two source
# systems were concatenated. The dedup key uses the timestamp, so both are
# rewritten to "DD-MM-YYYY HH:MM:SS" or the same order would not collapse.
_TS_DATE_FIRST = re.compile(r"^(\d{2}[-/]\d{2}[-/]\d{4})[ T]+(\d{1,2}:\d{2}(?::\d{2})?)")
_TS_TIME_FIRST = re.compile(r"^(\d{1,2}:\d{2}(?::\d{2})?)[ T]+(\d{2}[-/]\d{2}[-/]\d{4})")


def _normalise_timestamp(value):
    text = " ".join(str(value or "").strip().split())
    if not text:
        return ""
    match = _TS_DATE_FIRST.match(text)
    if match:
        return f"{match.group(1).replace('/', '-')} {match.group(2)}"
    match = _TS_TIME_FIRST.match(text)
    if match:
        return f"{match.group(2).replace('/', '-')} {match.group(1)}"
    return text


# Outliers are judged per (date, algo, type) group by ROBUST deviation: a
# user is "in range" when their lots per Cr lies within median +/- k * MAD of
# the group's values (MAD = median absolute deviation, scaled by 1.4826 so it
# matches a std dev on well-behaved data). Unlike mean/std-dev, a blowing
# account cannot widen the range that is meant to catch it. Functions that
# take a `std_multiplier` accept k as a Decimal (e.g. 1, 1.5, 2); default 1.
DEFAULT_STD_MULTIPLIER = Decimal("1")

# The MAD -> std-dev consistency constant, 1 / Phi^-1(0.75) ~ 1.4826.
#
# DERIVED, not typed in: on normal data the median absolute deviation lands at
# 0.6745 sigma, so raw MAD understates spread by a third. Scaling by this
# recovers sigma, which is what makes the `k` in "median +/- k*MAD" mean the
# same thing a std-dev multiplier would. It is a mathematical constant, not a
# tunable — the tunable is k, which is a dashboard input.
#
# Computing it from the normal quantile keeps the reason visible in the code
# rather than in a comment beside a magic number. (The literal 1.4826 changes
# no flag on real data — the relative difference is 1.5e-6 — so this is for
# readability, not accuracy.)
#
# NOTE the assumption it carries: the 0.6745 relationship holds for a NORMAL
# distribution. Where an algo's users are near-identical the spread is tiny and
# "std-dev equivalent" is a loose description, so read such a band as "distance
# from the median" rather than a true sigma.
_MAD_SCALE = Decimal(str(1 / NormalDist().inv_cdf(0.75)))


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

def _norm_col(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())


def _pick_column(columns, *candidates):
    by_norm = {_norm_col(col): col for col in columns}
    for candidate in candidates:
        found = by_norm.get(_norm_col(candidate))
        if found:
            return found
    return None


def _decimal(value, default="0"):
    try:
        if value is None or str(value).strip().lower() in {"", "none", "nan", "na"}:
            return Decimal(default)
        return Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return Decimal(default)


# Excel number format with Indian digit grouping (16,44,536 / 5,72,58,680).
#
# The commas are ESCAPED, which makes them literal characters — that is the only
# way to get lakh/crore grouping out of Excel, whose own separator groups by
# threes. Literal means they ALWAYS print, so each section must be sized to the
# magnitude it handles: a 7-placeholder pattern applied to 352 rendered ",,352",
# and 2,59,632 came out as ",2,59,632". That looked like text and 99.8% of the
# workbook's numeric cells were affected.
#
# Excel allows two conditions plus a fallback, so the tiers are by magnitude:
#
#   >= 1 crore    #\,##\,##\,##0   8 placeholders; a 9-digit value widens the first
#   >= 1 lakh     #\,##\,##0        6 placeholders; a 7-digit value widens the first
#   otherwise     ##,##0           plain grouping — covers 0, under a lakh, and
#                                  EVERY negative
#
# The fallback is where the trade-off sits. Both conditions are spent on
# positive magnitudes, so a negative lakh prints -1,26,334 as -126,334:
# international grouping, still a correct number, just not Indian. That is the
# lesser evil — in the sample workbooks 2,811 cells were negative but only 29
# reached a crore, and mis-grouping a crore figure on a desk that reads in
# crores is worse than international grouping on a lakh.
INDIAN_XLSX_FMT = (r"[>=10000000]#\,##\,##\,##0;"
                   r"[>=100000]#\,##\,##0;"
                   r"##,##0")

# ...and the format for anything that can go NEGATIVE.
#
# The Indian format above must not be used on a signed column. Verified by
# rendering the workbook through LibreOffice: a conditional format's fallback
# section never emits the minus sign, so -19,370 printed as "19,370" — a loss
# reading as a gain. Excel allows only two conditions, which are already spent
# on the lakh and crore tiers, so there is no section left to catch small
# negatives.
#
# Grouping by threes is the price of a sign that is always right. Applied to
# P&L, MTM and slippage columns; counts, allocations and max-loss stay Indian
# because they are never negative.
SIGNED_XLSX_FMT = "#,##0"


def format_indian(value, places=0):
    """Indian-style digit grouping: 1644536 -> "16,44,536" (last three
    digits, then groups of two)."""
    text = f"{float(value):.{places}f}"
    sign = "-" if text.startswith("-") else ""
    text = text.lstrip("-")
    int_part, _, frac = text.partition(".")
    if len(int_part) > 3:
        head, tail = int_part[:-3], int_part[-3:]
        groups = []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        int_part = ",".join(groups + [tail])
    return sign + int_part + (("." + frac) if frac else "")


def format_crore(value):
    """Compact Indian units: 13418000000 -> "1,341.8 Cr", 4038000000 ->
    "403.8 Cr"; below a crore -> lakhs ("53.5 L"); below a lakh -> plain
    Indian-grouped number."""
    v = float(value)
    magnitude = abs(v)
    if magnitude >= 1e7:
        scaled, unit = v / 1e7, " Cr"
    elif magnitude >= 1e5:
        scaled, unit = v / 1e5, " L"
    else:
        return format_indian(v)
    text = format_indian(scaled, places=2)
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text + unit


def _fmt_decimal(value, places=2):
    quant = Decimal("1") if places == 0 else Decimal("1").scaleb(-places)
    try:
        return f"{_decimal(value).quantize(quant):f}"
    except Exception:
        return str(value or "")


def _classify_symbol(symbol):
    upper = str(symbol or "").upper()
    if "BANKNIFTY" in upper or "BANK NIFTY" in upper:
        return "BANKNIFTY"
    if "SENSEX" in upper:
        return "SENSEX"
    if "NIFTY" in upper:
        return "NIFTY"
    # MCX commodities — each mini/micro variant is checked before its
    # full-size name, the same reasoning as BANKNIFTY before NIFTY above:
    # "GOLDM" and "SILVERM" both contain "GOLD"/"SILVER" as a prefix, so the
    # full-size check would otherwise win first and misclassify the mini.
    if "GOLDM" in upper:
        return "GOLDM"
    if "GOLD" in upper:
        return "GOLD"
    if "SILVERM" in upper:
        return "SILVERM"
    if "SILVER" in upper:
        return "SILVER"
    if "CRUDEOIL" in upper:
        return "CRUDEOIL"
    if "NATURALGAS" in upper:
        return "NATURALGAS"
    return ""


# The SAME option contract circulates under several symbol formats (different
# brokers / servers), so all of them must normalise to one key or a contract
# would be counted as two distinct strikes. Every format seen in the wild:
#
#   spaced, 4-digit year, option type BEFORE strike
#     NIFTY 27JAN2026 PE 25350        -> NIFTY 25350 PE
#   spaced, 2-digit year, strike BEFORE option type
#     SENSEX 16JUL26 77600 CE         -> SENSEX 77600 CE
#   compact, day + month name + 2-digit year
#     NIFTY21JUL2624100PE             -> NIFTY 24100 PE
#   compact monthly, 2-digit year + month name, NO day
#     NIFTY26JAN26400CE               -> NIFTY 26400 CE
#   compact, 2-digit year + month code + day (O/N/D = Oct/Nov/Dec)
#     NIFTY2612024450PE               -> NIFTY 24450 PE
#     SENSEX25O2388700CE              -> SENSEX 88700 CE
#
# The EXPIRY is deliberately NOT parsed from the symbol: one orderbook covers
# a single session in which every symbol of an index shares the same expiry
# (all NIFTY rows one date, all SENSEX rows one date, …), and that date is
# ENTERED in the dashboard — so a symbol only needs to give up its index,
# strike and option type, and the date ambiguities of the compact forms
# (NIFTY26JUL… = July-2026 monthly, not 26-Jul) disappear entirely.
#
# The strike is found by VALUE: index strikes sit in a known band, so in the
# compact forms the tail digits that read as a plausible level are the strike
# (NIFTY26JUL22600CE -> 22600, never the 600 of a "26-Jul-22" misread). The
# bands are deliberately far wider than today's levels (NIFTY ~20-35k,
# SENSEX ~65-88k, BANKNIFTY ~40-60k) to tolerate index drift. Strikes are
# 5 digits today and the 5-wide tail is tried first; should an index ever
# cross 1,00,000 the compact form turns genuinely ambiguous (the 5-digit
# tail of a 6-digit strike can itself land in band) and this rule needs
# revisiting.
# How far from the day's own High / Low a strike may sit and still be accepted.
# Index options list strikes well outside the day's range, so the window is
# deliberately generous — it exists only to reject a MIS-PARSE (reading
# "1124050" out of NIFTY2681124050PE instead of "24050"), not to judge whether
# a strike is sensibly priced. A mis-parse is out by an order of magnitude, so
# nothing this wide can let one through.
STRIKE_BAND_LOW = 0.5
STRIKE_BAND_HIGH = 1.5

_COMPACT_TAIL = re.compile(r"(\d+)(CE|PE)$")


def strike_bands(levels):
    """{index: (low, high)} derived from the FETCHED day High / Low.

    `levels` is marketdata.fetch_index_levels()'s first return value. There is
    no hardcoded rupee range: an index drifts, and a fixed band silently starts
    rejecting real strikes (or accepting mis-parses) as it does. The day's own
    High / Low is the correct reference because every strike traded that day
    sits near it.

    An index with no fetched level gets no band and falls back to the
    self-derived reference in parse_strike."""
    bands = {}
    for name, entry in (levels or {}).items():
        low, high = entry.get("low"), entry.get("high")
        if low and high:
            bands[name] = (float(low) * STRIKE_BAND_LOW,
                           float(high) * STRIKE_BAND_HIGH)
    return bands


def reference_bands_from_symbols(symbols):
    """Fallback when market data is unavailable: derive the band from the
    orderbook itself.

    SPACED symbols are unambiguous — the strike is its own token next to
    CE/PE — so they anchor the scale without any assumption. Their median
    becomes the reference. Only if a file has no spaced symbol at all does
    this return nothing, and parse_strike then takes the widest candidate
    that is a plausible strike step."""
    per_index = {}
    for symbol in symbols:
        text = " ".join(str(symbol or "").upper().split()).replace("BANK NIFTY", "BANKNIFTY")
        segment = _classify_symbol(text)
        if not segment or not text.startswith(segment):
            continue
        tokens = text.split()
        if len(tokens) < 2:
            continue
        for i, tok in enumerate(tokens):
            if tok in ("CE", "PE"):
                for j in (i + 1, i - 1):
                    if 0 <= j < len(tokens) and tokens[j].isdigit():
                        per_index.setdefault(segment, []).append(int(tokens[j]))
    bands = {}
    for segment, values in per_index.items():
        mid = statistics.median(values)
        bands[segment] = (mid * STRIKE_BAND_LOW, mid * STRIKE_BAND_HIGH)
    return bands


def parse_strike(symbol, bands=None):
    """(segment, strike, option type) for an option symbol, else None.

    `bands` ({index: (low, high)}) validates the parse. With no band for the
    index, the compact form falls back to the widest candidate that looks like
    a real strike step — see _plausible_strike."""
    text = " ".join(str(symbol or "").upper().split()).replace("BANK NIFTY", "BANKNIFTY")
    segment = _classify_symbol(text)
    # the index must be the symbol's PREFIX — the substring classifier alone
    # would let FINNIFTY / MIDCPNIFTY options through as NIFTY strikes
    if not segment or not text.startswith(segment):
        return None
    band = (bands or {}).get(segment)

    def ok(value):
        return band is None or band[0] <= value <= band[1]

    tokens = text.split()
    if len(tokens) > 1:
        # spaced forms: the strike is its own token next to CE/PE —
        # "… PE 25350" (after) or "… 77600 CE" (before)
        for i, tok in enumerate(tokens):
            if tok in ("CE", "PE"):
                for j in (i + 1, i - 1):
                    if (0 <= j < len(tokens) and tokens[j].isdigit()
                            and ok(int(tokens[j]))):
                        return (segment, int(tokens[j]), tok)
    # compact forms: the strike is the tail of the digit run before CE/PE.
    # Strikes are 5 digits today; 6 and 4 keep the parse working if an index
    # crosses 1,00,000 or falls below 10,000.
    match = _COMPACT_TAIL.search(text.replace(" ", ""))
    if match:
        run, opt = match.groups()
        candidates = [int(run[-w:]) for w in (5, 6, 4) if len(run) >= w]
        if band is not None:
            for value in candidates:
                if ok(value):
                    return (segment, value, opt)
            return None
        value = _plausible_strike(candidates)
        if value is not None:
            return (segment, value, opt)
    return None


# Index strikes are listed on a round step (50 / 100 / 500), so a correctly
# parsed strike is a multiple of at least 50 while a mis-parse — digits of the
# expiry dragged in — almost never is. Used only when no band is available.
_STRIKE_STEP = 50


def _plausible_strike(candidates):
    for value in candidates:
        if value and value % _STRIKE_STEP == 0:
            return value
    return candidates[0] if candidates else None


def _user_key(value):
    """Canonical user-id key for matching across files. Excel/CSV strips
    leading zeros from numeric ids ("04101961" becomes 4101961), so all-digit
    ids are keyed without leading zeros; matching is also case-insensitive.

    An all-numeric id can also come back from Excel as a FLOAT ("6954037.0"):
    once a sheet holding only numeric ids is opened and saved, the column is
    typed as a number and pandas renders it with a decimal. That trailing
    ".0" is a formatting artifact, never part of an id, so it is dropped
    before the leading-zero rule runs — otherwise "06954037" (text, in one
    file) and "6954037.0" (float, in another) would key differently and the
    account would silently go unmatched. Only a purely zero fraction is
    stripped, so a genuine "1.5" is left alone."""
    key = str(value or "").strip().upper()
    if "." in key:
        head, _, tail = key.partition(".")
        if head.isdigit() and tail and set(tail) == {"0"}:
            key = head
    if key.isdigit():
        return key.lstrip("0") or "0"
    return key


def _server_key(value):
    """Canonical server key for matching the orderbook against the MTM
    summary; a missing/NaN server reads as blank."""
    key = str(value or "").strip().upper()
    return "" if key in {"NAN", "NONE", "NA"} else key


_DATE_FORMATS = ("%d-%m-%Y", "%Y-%m-%d", "%d-%b-%Y", "%d/%m/%Y")
_DATE_PARSE_CACHE = {}


def _parse_date(value):
    raw = str(value or "").strip().split(" ")[0]
    if not raw:
        return None
    if raw in _DATE_PARSE_CACHE:
        return _DATE_PARSE_CACHE[raw]
    parsed = None
    for fmt in _DATE_FORMATS:
        try:
            parsed = datetime.strptime(raw, fmt).date()
            break
        except ValueError:
            continue
    _DATE_PARSE_CACHE[raw] = parsed
    return parsed


# ---------------------------------------------------------------------------
# Lot-size history (divisor applied to the traded quantity)
# ---------------------------------------------------------------------------

def _nifty_lot_size(d):
    # up to 26-Dec-2024 -> 25; 27-Dec-2024..30-Dec-2025 -> 75
    # (29/30-Jan-2025 -> 25, exception inside the 75 window); from 31-Dec-2025 -> 65
    if d is None:
        return Decimal("65")
    if d <= date(2024, 12, 26) or d in (date(2025, 1, 29), date(2025, 1, 30)):
        return Decimal("25")
    if d <= date(2025, 12, 30):
        return Decimal("75")
    return Decimal("65")


def _sensex_lot_size(d):
    # up to 03-Jan-2025 -> 10 (also 30/31-Jan-2025); otherwise -> 20
    if d is None:
        return Decimal("20")
    if d <= date(2025, 1, 3) or d in (date(2025, 1, 30), date(2025, 1, 31)):
        return Decimal("10")
    return Decimal("20")


def _banknifty_lot_size(d):
    # up to 26-Feb-2025 -> 15; 27-Feb-2025..26-Jun-2025 -> 30;
    # 27-Jun-2025..30-Dec-2025 -> 35; from 31-Dec-2025 -> 30
    if d is None:
        return Decimal("30")
    if d <= date(2025, 2, 26):
        return Decimal("15")
    if d <= date(2025, 6, 26):
        return Decimal("30")
    if d <= date(2025, 12, 30):
        return Decimal("35")
    return Decimal("30")


# MCX lot sizes — confirmed by the desk as the QUANTITY-WISE divisor they
# actually trade per broker/exchange convention (not necessarily the raw
# exchange physical contract size — e.g. GOLD here is 10, matching MCX's
# separate GOLDTEN contract rather than the 1 kg standard GOLD contract).
# Static for now (no date history like the equity ones above); if MCX ever
# revises one, add a date check here the same way _nifty_lot_size etc. do.
def _crudeoil_lot_size(d):
    return Decimal("100")


def _gold_lot_size(d):
    return Decimal("10")


def _goldm_lot_size(d):
    # GOLDM = GOLDMINI: 1 lot = 10 (not 100) — corrected by the desk
    # 27-11-2026 after the original 100 figure produced impossible
    # fractional-lot results (see _order_lots' docstring for the bigger
    # MCX quantity-convention fix this came with).
    return Decimal("10")


def _naturalgas_lot_size(d):
    return Decimal("1250")


def _silver_lot_size(d):
    return Decimal("30")


def _silverm_lot_size(d):
    return Decimal("5")


_LOT_SIZE_BY_SEGMENT = {
    "NIFTY": _nifty_lot_size,
    "SENSEX": _sensex_lot_size,
    "BANKNIFTY": _banknifty_lot_size,
    "CRUDEOIL": _crudeoil_lot_size,
    "GOLD": _gold_lot_size,
    "GOLDM": _goldm_lot_size,
    "NATURALGAS": _naturalgas_lot_size,
    "SILVER": _silver_lot_size,
    "SILVERM": _silverm_lot_size,
}


def _order_lots(qty, segment, trade_date):
    """Lots traded by one order — abs(qty) for an MCX segment, abs(qty) /
    that segment's lot size everywhere else.

    Confirmed with the desk 27-11-2026: unlike the Stocks orderbook/MLOB,
    where Quantity is the underlying contract quantity (so dividing by the
    lot size recovers the lot count — e.g. a 160-quantity SENSEX order with
    a 20 lot size is 8 lots), an MCX export's Quantity column is ALREADY the
    lot count. Observed MCX quantities across a real file never exceed 10,
    and MCX contracts only trade in whole lots (a GOLDMINI lot is 10 units —
    nobody trades 1 unit of it), so dividing an already-lot-count value by
    the lot size a second time produced impossible fractional lots (2 real
    orders rounding to "0 lots" is what surfaced this).

    See _order_real_qty() below for the matching fix to Trade Value and the
    Quantity column — both need the real underlying quantity, not the lot
    count alone, and the desk confirmed 28-11-2026 that the lot size value
    already held (how many units one lot represents) is exactly what
    recovers it."""
    qty = abs(qty)
    if segment in MCX_SEGMENTS:
        return qty
    return qty / _LOT_SIZE_BY_SEGMENT[segment](trade_date)


def _order_real_qty(qty, segment, trade_date):
    """The real underlying quantity behind one order — qty itself for a
    Stocks segment (Quantity there already IS the underlying quantity), or
    qty * lot size for an MCX segment, where Quantity is the LOT COUNT (see
    _order_lots). Trade Value (price * real quantity) and the report's
    Quantity column both read off this, not the raw lot count alone —
    confirmed with the desk 28-11-2026 that Avg Price is a per-UNIT premium,
    so lot count alone would understate Trade Value by a factor of the lot
    size (e.g. a 1-lot, 10-unit GOLDM order at premium 21 is really worth
    21 * 10 = 210, not 21)."""
    qty = abs(qty)
    if segment in MCX_SEGMENTS:
        return qty * _LOT_SIZE_BY_SEGMENT[segment](trade_date)
    return qty

# ---------------------------------------------------------------------------
# Report scope — STOCKS (NIFTY/SENSEX/BANKNIFTY, the original report) vs MCX
# (CRUDEOIL/GOLD/GOLDM/NATURALGAS/SILVER/SILVERM). The SAME orderbook/MLOB
# export can carry both kinds of rows mixed together (NSE-NFO/BSE-BFO
# alongside MCX), so a report run must filter to ONE scope's rows only —
# see set_report_scope() below, called once per run before any file is read.
# ---------------------------------------------------------------------------

STOCKS_SEGMENTS = ("NIFTY", "SENSEX", "BANKNIFTY")
MCX_SEGMENTS = ("CRUDEOIL", "GOLD", "GOLDM", "NATURALGAS", "SILVER", "SILVERM")

_REPORT_SCOPES = {
    "STOCKS": {
        "segments": STOCKS_SEGMENTS,
        "exchanges": frozenset({"BFO", "NFO"}),
        "session": ("09:15", "15:40"),
    },
    "MCX": {
        "segments": MCX_SEGMENTS,
        "exchanges": frozenset({"MCX"}),
        # the desk's confirmed MCX premium-fetch window (3:30 PM to 11:55
        # PM) doubles as the order-classification session here too — an
        # MCX order outside it is "Out of market order" the same way an
        # equity order outside 09:15-15:40 is.
        "session": ("15:30", "23:55"),
    },
}

_CURRENT_REPORT_SCOPE = "STOCKS"


# ---------------------------------------------------------------------------
# Generic table reading: CSV or Excel, from a path or an uploaded file object
# ---------------------------------------------------------------------------

def _cell_str(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d-%m-%Y %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%d-%m-%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _excel_rows(source):
    from openpyxl import load_workbook
    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        # First sheet holds the per-row data (later sheets are summary views).
        for row in workbook.worksheets[0].iter_rows(values_only=True):
            yield [_cell_str(v) for v in row]
    finally:
        workbook.close()


def _csv_rows(source):
    if hasattr(source, "read"):
        raw = source.read()
        text = raw.decode("utf-8-sig", errors="replace") if isinstance(raw, bytes) else raw
        fh = io.StringIO(text)
    else:
        fh = open(source, newline="", encoding="utf-8-sig", errors="replace")
    try:
        yield from csv.reader(fh)
    finally:
        fh.close()


def _read_table(source, name=None):
    """Return (headers, row_iterator) for a CSV or Excel table. `source` may be
    a filesystem path or a file-like object (e.g. a Streamlit upload); `name`
    supplies the filename when `source` has none."""
    filename = str(name or getattr(source, "name", source)).lower()
    rows = _excel_rows(source) if filename.endswith((".xlsx", ".xlsm", ".xls")) else _csv_rows(source)
    try:
        headers = next(rows)
    except StopIteration:
        return [], iter(())
    return headers, rows


def _cell(row, idx):
    if idx is None or idx >= len(row):
        return ""
    return (row[idx] or "").strip()


# ---------------------------------------------------------------------------
# Reading the two inputs
# ---------------------------------------------------------------------------

Order = namedtuple(
    "Order",
    "rowid trade_date server user_id segment qty avg_price order_id exch_order_id symbol "
    "category status minute order_time exchange_time tag status_message",
)

# "09:16" from "05-Aug-2026 09:16:00" / "09:16:00" / a datetime cell. The
# intraday chart buckets on this, so only hours and minutes are kept.
_TIME_RE = re.compile(r"(\d{1,2}):(\d{2})")


def _parse_minute(value):
    match = _TIME_RE.search(str(value or ""))
    if not match:
        return ""
    hour, minute = int(match.group(1)), int(match.group(2))
    if 0 <= hour <= 23 and 0 <= minute <= 59:
        return f"{hour:02d}:{minute:02d}"
    return ""

# Order tags mark the trade kind: "h_..." = hedge, "v_..." = VAR, "s_..." =
# square-off; anything else is a normal trade.
ORDER_CATEGORIES = ("normal", "hedge", "var", "sqoff")


def _order_category(tag):
    text = str(tag or "").strip().lower()
    if text.startswith("h_"):
        return "hedge"
    if text.startswith("v_"):
        return "var"
    if text.startswith("s_"):
        return "sqoff"
    return "normal"


# Mutable module-level defaults — set_report_scope() below switches both for
# the REST OF THE CURRENT RUN. Streamlit serves one report generation at a
# time per session (the Process button runs synchronously), so a module-level
# switch here is safe and far simpler than threading a scope parameter through
# every function from read_orderbook() down to is_out_of_market().
FO_EXCHANGES = _REPORT_SCOPES["STOCKS"]["exchanges"]

# An order that never reached the exchange carries no exchange timestamp. The
# OMS writes that as a blank or as year 0001 — .NET's DateTime.MinValue, not a
# real date. Both mean "the exchange never saw this", and such a row is dropped
# rather than bucketed: _parse_minute would read "01-Jan-0001 00:00:00" as the
# perfectly plausible minute 00:00 and pile those orders onto one phantom
# bucket at midnight.
_TS_YEAR = re.compile(r"\b(\d{4})\b")

# The Indian F&O session. The equity segment closes at 15:30 and the closing
# auction runs to 15:35, but F&O keeps trading to 15:40 — which is why the book
# is NOT cut at 15:30. Compared as "HH:MM" text, which orders correctly because
# the hour is zero-padded.
SESSION_START, SESSION_END = _REPORT_SCOPES["STOCKS"]["session"]

# Orders stamped outside that window are KEPT and reported under their own
# heading rather than dropped. They were being discarded, which hid 30,495 rows
# on 18-08-2026 — 5% of that book, every one of them rejected. A number that
# large is a finding, not noise, and silently removing it made the report look
# tidier than the day actually was.
OUT_OF_MARKET = "Out of market order"


def set_report_scope(scope):
    """Switch FO_EXCHANGES and the SESSION_START/SESSION_END window between
    "STOCKS" (NIFTY/SENSEX/BANKNIFTY, NFO/BFO, 09:15-15:40 — the original
    report, and the default) and "MCX" (CRUDEOIL/GOLD/GOLDM/NATURALGAS/
    SILVER/SILVERM, MCX exchange, 15:30-23:55).

    Call this ONCE, before read_orderbook()/read_mlob() or anything that
    calls them, for a given report run — it is a module-level switch (see
    the note above FO_EXCHANGES), not a per-call parameter."""
    global FO_EXCHANGES, SESSION_START, SESSION_END, _CURRENT_REPORT_SCOPE
    key = str(scope or "STOCKS").upper()
    if key not in _REPORT_SCOPES:
        raise ValueError(f"unknown report scope {scope!r} — expected "
                        f"one of {sorted(_REPORT_SCOPES)}")
    cfg = _REPORT_SCOPES[key]
    FO_EXCHANGES = cfg["exchanges"]
    SESSION_START, SESSION_END = cfg["session"]
    _CURRENT_REPORT_SCOPE = key


def current_report_scope():
    """"STOCKS" or "MCX" — whichever set_report_scope() last selected."""
    return _CURRENT_REPORT_SCOPE


def current_scope_segments():
    """The ordered segment tuple for the CURRENT report scope — e.g. used to
    pick which Trade Value index cards to build, and by portfolio.py to keep
    an MLOB's rows scoped to the same market as everything else in the run."""
    return _REPORT_SCOPES[_CURRENT_REPORT_SCOPE]["segments"]


def is_out_of_market(minute):
    """True when an exchange timestamp falls outside the current report
    scope's trading session (09:15-15:40 for Stocks, 15:30-23:55 for MCX —
    see set_report_scope).

    Judged on the EXCHANGE clock, like every other time in the report — order
    time is when the OMS sent it, which can differ by the round trip."""
    return bool(minute) and not (SESSION_START <= minute <= SESSION_END)


def _has_exchange_time(text):
    """False when the exchange never timestamped this order.

    The OMS writes that as a blank or as year 0001 — .NET's DateTime.MinValue,
    which arrives in several spellings ("01-Jan-0001 00:00:00",
    "0001-01-01 00:00:00"). Judged on the YEAR rather than by matching each
    spelling, so a new one cannot slip through.

    A timestamp with no 4-digit year at all is KEPT: unreadable is not the same
    as absent, and dropping what we merely failed to parse would quietly delete
    real orders."""
    text = str(text or "").strip()
    if not text:
        return False
    years = _TS_YEAR.findall(text)
    return not (years and int(years[0]) <= 1)


def read_orderbook(source, name=None, all_statuses=False):
    """Parse an orderbook CSV/Excel into Order tuples. Rows that never traded
    (status != COMPLETE), sit on an exchange outside the CURRENT report scope
    (FO_EXCHANGES — BFO/NFO for Stocks, e.g. NSE cash rows like NIFTYBEES-EQ
    are dropped; MCX for an MCX run, where an NFO/BFO row is what gets
    dropped instead — see set_report_scope) or belong to none of that
    scope's segments are dropped. The SAME file can carry both kinds of rows
    mixed together; this is what keeps a Stocks run and an MCX run from ever
    seeing each other's orders.

    `all_statuses=True` keeps the non-COMPLETE rows (rejected / cancelled /
    failed) as well — they carry no traded quantity, so they feed only the
    orders summary, never the trade value or strike math."""
    headers, rows = _read_table(source, name)
    if not headers:
        return []

    def col(*candidates):
        found = _pick_column(headers, *candidates)
        return headers.index(found) if found else None

    # Both layouts are auto-detected: the compiled orderbook ("User ID",
    # "Symbol", "Tag") and the newer export ("user_id", "traiding_symbol",
    # "order_unique_identifier"). Candidate order matters — the first match
    # wins — so where a file carries BOTH spellings the wanted one is listed
    # first.
    i_date = col("date", "_date", "trade_date")
    i_server = col("server")
    i_user = col("user_id", "userid", "user id", "UserID")
    i_exchange = col("exchange", "exch", "exchg")
    # note the misspelling in the newer export: "traiding_symbol"
    i_symbol = col("symbol", "traiding_symbol", "trading_symbol", "tradingsymbol")
    i_avg = col("avg_price", "avg price", "avg_traded_price",
                "OrderAverageTradedPrice", "AveragePrice", "price")
    # order_quantity is the quantity PLACED; `quantity` in the newer export is
    # the quantity FILLED, which collapses a cancelled order to near zero.
    # "lots fired" means placed, so order_quantity is preferred where both exist.
    i_qty = col("order_quantity", "quantity", "qty", "OrderQuantity")
    i_status = col("status", "order_status", "OrderStatus")
    i_order_id = col("order_id", "orderid", "order id", "broker_order_id")
    i_exch_order_id = col("exchg_order_id", "exch_order_id", "exchange_order_id",
                          "exchgorderid")
    i_rowid = col("row_id", "sno", "id")
    i_tag = col("tag", "order_unique_identifier")
    # why an order failed, in free text — the only thing that separates a
    # margin rejection from a price-band one or an unfilled IOC
    i_reason = col("status message", "status_message", "reason", "rejection_reason",
                   "error_message", "remarks")
    # the clock time the order was placed — kept for the dedup key and for
    # reference, but NOT what the intraday chart buckets on
    i_time = col("order time", "order_time", "order_generated_time", "time")
    # EXCHANGE time is the timeline the report uses: it is when the exchange
    # actually saw the order, whereas order time is when the OMS sent it. The
    # two differ by the round trip, and only the exchange's own clock lines up
    # with exchange-sourced index and volume series.
    i_exch_time = col("exchange time", "exchange_time", "exchange_transact_time",
                      "exchg time")
    if i_symbol is None or i_avg is None or i_qty is None:
        raise ValueError("orderbook is missing the symbol / avg price / quantity columns")

    if i_time is None or i_exch_time is None:
        logger.warning("orderbook has no %s column — the dedup key loses that "
                       "component and may merge distinct orders",
                       "Order Time" if i_time is None else "Exchange Time")

    # STRICT: only the current scope's exchange(s) — see FO_EXCHANGES /
    # set_report_scope. Previously the filter was skipped entirely when the
    # file carried no Exchange column, which let a cash or currency row
    # through unchallenged — the one case where the filter mattered most.
    if i_exchange is None:
        raise ValueError(
            f"orderbook has no Exchange column — {'/'.join(sorted(FO_EXCHANGES))} "
            "cannot be enforced, and cash rows would be counted as F&O. "
            "Re-export with the column.")

    orders = []
    no_exch_time = after_close = 0
    for line_no, raw in enumerate(rows, start=2):
        if _cell(raw, i_exchange).upper() not in FO_EXCHANGES:
            continue
        raw_exch_time = (_normalise_timestamp(_cell(raw, i_exch_time))
                         if i_exch_time is not None else "")
        if i_exch_time is not None and not _has_exchange_time(raw_exch_time):
            no_exch_time += 1
            continue
        exch_minute = _parse_minute(raw_exch_time)
        if is_out_of_market(exch_minute):
            after_close += 1        # kept — counted under OUT_OF_MARKET below
        status = (_normalise_status(_cell(raw, i_status))
                  if i_status is not None else "COMPLETE")
        if not all_statuses and status != "COMPLETE":
            continue
        symbol = _cell(raw, i_symbol)
        segment = _classify_symbol(symbol)
        if not segment:
            continue
        try:
            rowid = int(_cell(raw, i_rowid))
        except (ValueError, TypeError):
            rowid = line_no
        raw_tag = _cell(raw, i_tag)
        raw_order_time = _normalise_timestamp(_cell(raw, i_time))
        orders.append(Order(
            rowid=rowid,
            trade_date=_parse_date(_cell(raw, i_date)),
            server=sys.intern(_cell(raw, i_server)),
            user_id=sys.intern(_cell(raw, i_user)),
            segment=segment,
            qty=_decimal(_cell(raw, i_qty)),
            avg_price=_decimal(_cell(raw, i_avg)),
            order_id=_cell(raw, i_order_id),
            exch_order_id=_cell(raw, i_exch_order_id),
            symbol=sys.intern(symbol),
            category=_order_category(raw_tag),
            status=sys.intern(status),
            minute=sys.intern(exch_minute),
            order_time=sys.intern(raw_order_time),
            exchange_time=sys.intern(raw_exch_time),
            tag=sys.intern(raw_tag),
            # only failures carry a reason; keeping it for completes would hold
            # a few hundred thousand redundant strings in memory
            status_message=("" if status == "COMPLETE" or i_reason is None
                            else _cell(raw, i_reason)),
        ))
    if no_exch_time:
        # these are real orders the RMS blocked before they left the desk, so
        # the count is stated: it comes out of the failed/rejected totals
        logger.warning("%s: dropped %d row(s) with no exchange timestamp — the "
                       "exchange never saw them (blank or 01-Jan-0001). They "
                       "are excluded from every count, including failures.",
                       name or "orderbook", no_exch_time)
    if after_close:
        logger.warning("%s: %d row(s) stamped outside %s–%s — kept and reported "
                       "as \"%s\", whatever their status.",
                       name or "orderbook", after_close, SESSION_START,
                       SESSION_END, OUT_OF_MARKET)
    return orders


def fill_missing_servers(orders, allocations, label="orderbook"):
    """Backfill a blank SERVER from the User MTM, for exports that omit it.

    The newer orderbook has no server column at all, but the MTM does and the
    order's user id matches it, so the server can be recovered per user.

    Only filled when the user has EXACTLY ONE server in the MTM. A user id
    that exists on two servers is two distinct accounts with their own algo and
    allocation, and guessing between them is precisely what `_pick_allocation`
    refuses to do — those orders keep their blank server and stay unmatched,
    which is visible rather than wrong. `aliases.json` is keyed on
    (id, server) and therefore cannot resolve them either; the count is logged.

    Returns (orders, report). Orders already carrying a server are untouched.
    """
    by_user = {}
    for key, entries in (allocations or {}).items():
        servers = {e["server"] for e in entries if e["server"]}
        if len(servers) == 1:
            by_user[key] = servers.pop()

    filled = ambiguous = already = 0
    out = []
    for row in orders:
        if _server_key(row.server):
            already += 1
            out.append(row)
            continue
        server = by_user.get(_user_key(row.user_id))
        if server:
            filled += 1
            out.append(row._replace(server=sys.intern(server)))
        else:
            ambiguous += 1
            out.append(row)

    report = {"already": already, "filled": filled, "unresolved": ambiguous}
    if filled or ambiguous:
        logger.info("%s: server backfilled from the User MTM for %d order(s); "
                    "%d already had one; %d could not be resolved (user absent "
                    "from the MTM, or present on more than one server)",
                    label, filled, already, ambiguous)
    return out, report


def indexes_in_orderbook(orders):
    """The indexes the orderbook actually traded, in report order.

    Used to fetch market data for those alone — BANKNIFTY is absent on most
    days, and fetching it anyway costs a network round trip and produces a
    spurious "no data" warning."""
    seen = {row.segment for row in orders if row.segment}
    return [name for name in ("NIFTY", "BANKNIFTY", "SENSEX") if name in seen]


def read_allocations(source, name=None):
    """Read the compiled user MTM summary and return a lookup keyed by the
    canonical user id (see _user_key): {key: [{"allocation", "algo",
    "user_id", "server"}, ...]}. The same user id can legitimately run on
    more than one server — a distinct account with its own algo and
    allocation — so one entry is kept per (user, server) row and aggregate()
    resolves duplicates by the orderbook row's server. The original user id
    string is kept so the report can show the proper zero-padded form when
    the orderbook lost the leading zeros."""
    headers, rows = _read_table(source, name)
    if not headers:
        return {}
    user_col = _pick_column(headers, "user_id", "userid", "user id", "UserID")
    alloc_col = _pick_column(headers, "allocation")
    algo_col = _pick_column(headers, "algo")
    server_col = _pick_column(headers, "server")
    if user_col is None or alloc_col is None:
        raise ValueError("summary is missing the UserID / ALLOCATION columns")
    i_user = headers.index(user_col)
    i_alloc = headers.index(alloc_col)
    i_algo = headers.index(algo_col) if algo_col else None
    i_server = headers.index(server_col) if server_col else None

    allocations = {}
    for raw in rows:
        user = _cell(raw, i_user)
        key = _user_key(user)
        if not key:
            continue
        server = _server_key(_cell(raw, i_server)) if i_server is not None else ""
        entries = allocations.setdefault(key, [])
        if any(e["server"] == server for e in entries):
            continue  # true duplicate (same user AND server) — keep the first
        entries.append({
            "allocation": _decimal(_cell(raw, i_alloc)),
            "algo": _cell(raw, i_algo),
            "user_id": user,
            "server": server,
        })
    return allocations


def _type_index(type_map):
    """{user key: its one Int / Pos+Int classification} for users whose every
    account agrees — the fallback tier for _resolve_type."""
    seen = {}
    for (user_key, _server), user_type in (type_map or {}).items():
        seen.setdefault(user_key, set()).add(user_type)
    return {user: next(iter(types)) for user, types in seen.items() if len(types) == 1}


def _resolve_type(type_map, type_index, user_key, server_key):
    """An account's Int / Pos+Int, resolved the way _pick_allocation resolves
    its allocation: the exact (user, server) account first, then the user's
    own classification when all of their accounts agree.

    Crucially it NEVER invents a default. A plain type_map.get(..., "Int")
    fabricates an Intraday account whenever the server labels disagree
    between the orderbook and the MTM — which is how an algo whose accounts
    are every one of them Positional grew a phantom Int row. An account the
    segregation genuinely doesn't know stays blank instead."""
    exact = (type_map or {}).get((user_key, server_key))
    if exact is not None:
        return exact
    return type_index.get(user_key, "")


ACCOUNT_ALIAS_FILE = SCRIPT_DIR / "aliases.json"


def load_account_aliases(path=None):
    """{(orderbook user key, server key): MTM account id} from
    aliases.json.

    Keyed on the SERVER as well as the id, because one base id is a different
    account per server — TB2433 is TB2433A41 on VS8 and TB2433A42 on VS29.
    Missing file -> empty map, and matching falls back to prefix inference."""
    import json

    path = Path(path) if path else ACCOUNT_ALIAS_FILE
    if not path.exists():
        return {}
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        logger.error("aliases.json could not be read (%s) — falling back "
                     "to prefix inference", exc)
        return {}
    out = {}
    for base, per_server in raw.items():
        if str(base).startswith("_") or not isinstance(per_server, dict):
            continue                       # the "_comment" block
        for server, account in per_server.items():
            out[(_user_key(base), _server_key(server))] = str(account)
    return out


def load_id_aliases(path=None):
    """{orderbook user key: MTM account id} from aliases.json's STRING entries.

    The object entries are per-server (one base id is a different account on
    each server). These are not: they say "this id IS that MTM account,
    wherever it traded". Two things need that:

      * typos in the orderbook — S03939TWO is S0393TWO with a stray 9, and it
        fired on VS5 while the real account lives on VS2, so no per-server
        entry could express it;
      * exports that write the All User id (CC03) where the MTM uses its own
        (XLDH161), which otherwise drops every one of that account's orders.

    Deliberately server-blind, so it is only safe for ids stated by hand.
    Nothing is inferred by similarity: a fuzzy rule would eventually fold two
    real accounts together and move their orders under the wrong algo."""
    import json

    path = Path(path) if path else ACCOUNT_ALIAS_FILE
    if not path.exists():
        return {}
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        logger.error("aliases.json could not be read (%s)", exc)
        return {}
    return {_user_key(k): str(v) for k, v in raw.items()
            if not str(k).startswith("_") and isinstance(v, str)}


def _apply_id_aliases(allocations, orders, id_aliases):
    """Attach stated id -> MTM account mappings, whatever the server."""
    if not id_aliases:
        return {}
    by_key = {}
    for entries in allocations.values():
        for entry in entries:
            by_key.setdefault(_user_key(entry["user_id"]), entry)

    seen = {_user_key(o.user_id) for o in orders}
    resolved = {}
    for key, account in id_aliases.items():
        if key not in seen or key in allocations:
            continue                       # absent today, or matched on its own id
        entry = by_key.get(_user_key(account))
        if entry is None:
            logger.warning("aliases: %s -> %s, but %s is not in the User MTM "
                           "— skipped", key, account, account)
            continue
        allocations[key] = [entry]
        resolved[key] = entry["user_id"]
        logger.info("aliases: %s -> %s (%s, algo %s)", key, entry["user_id"],
                    entry["server"], entry["algo"] or "-")
    return resolved


def add_user_aliases(allocations, orders, account_aliases=None):
    """See below. `account_aliases` (from load_account_aliases) is applied
    FIRST; anything it does not cover falls back to prefix inference."""
    explicit = (load_account_aliases() if account_aliases is None
                else account_aliases)
    resolved = _apply_explicit_aliases(allocations, orders, explicit)
    resolved.update(_apply_id_aliases(allocations, orders, load_id_aliases()))
    resolved.update(_infer_user_aliases(allocations, orders))
    return resolved


def _apply_explicit_aliases(allocations, orders, explicit):
    """Attach the stated (id, server) -> account mappings. An entry whose
    account is not in the User MTM is logged and skipped rather than inventing
    an allocation."""
    if not explicit:
        return {}
    by_account = {}
    for entries in allocations.values():
        for entry in entries:
            by_account[(_user_key(entry["user_id"]), entry["server"])] = entry

    seen = {(_user_key(o.user_id), _server_key(o.server)) for o in orders}
    resolved = {}
    for (key, server), account in explicit.items():
        if (key, server) not in seen:
            continue                       # not trading today — nothing to do
        entry = by_account.get((_user_key(account), server))
        if entry is None:
            logger.warning("account_aliases: %s on %s -> %s, but %s is not in "
                           "the User MTM for that server — skipped",
                           key, server, account, account)
            continue
        bucket = allocations.setdefault(key, [])
        if any(e["server"] == server for e in bucket):
            continue                       # already matched on its own id
        bucket.append(entry)
        resolved[(key, server)] = entry["user_id"]
        logger.info("account_aliases: %s on %s -> %s (algo %s)",
                    key, server, entry["user_id"], entry["algo"] or "-")
    return resolved


def _infer_user_aliases(allocations, orders):
    """Match orderbook ids that drop the MTM's account suffix, in place.

    The orderbook writes the BASE user id while the MTM writes the account:
    orderbook JSR129 on VS5 is the MTM's JSR129A31, and on VS26 it is
    JSR129A25 — two distinct accounts under one base id, told apart by the
    server. Left unmatched these users get no algo and no type at all, so
    they vanish from the Algo Summary and pile up in the "—" row while their
    lots still count in the KPI.

    Stripping a trailing "A<digits>" is NOT safe — R7RA1315 would reduce to
    R7R and 7RA110119 to 7R, colliding with real ids. So the match is by
    PREFIX WITHIN THE SAME SERVER, and only when exactly one MTM account on
    that server extends the orderbook id. Anything ambiguous is left
    unmatched rather than guessed.

    Returns {(user key, server): matched MTM user id} for reporting."""
    by_server = {}
    for entries in allocations.values():
        for entry in entries:
            by_server.setdefault(entry["server"], []).append(entry)

    unmatched = set()
    for row in orders:
        key = _user_key(row.user_id)
        if _pick_allocation(allocations, key, row.server) is None:
            unmatched.add((key, _server_key(row.server)))

    resolved = {}
    for key, server in sorted(unmatched):
        if not key:
            continue
        candidates = [e for e in by_server.get(server, ())
                      if len(e["user_id"]) > len(key)
                      and _user_key(e["user_id"]).startswith(key)]
        if len(candidates) != 1:
            continue  # none, or ambiguous — never guess
        entry = candidates[0]
        bucket = allocations.setdefault(key, [])
        if any(e["server"] == server for e in bucket):
            continue
        bucket.append(entry)
        resolved[(key, server)] = entry["user_id"]
    return resolved


def _pick_allocation(allocations, user_key, server):
    """Resolve a user's MTM entry: unambiguous when the user has one row;
    a user id that appears on several servers (distinct accounts) is matched
    on the orderbook row's server, and stays unmatched (blank allocation)
    when no server agrees rather than guessing the wrong account."""
    entries = allocations.get(user_key)
    if not entries:
        return None
    if len(entries) == 1:
        return entries[0]
    server = _server_key(server)
    return next((e for e in entries if e["server"] == server), None)


# ---------------------------------------------------------------------------
# Dedup, aggregation and output
# ---------------------------------------------------------------------------

# Order ids that went through Excel can come back in scientific notation
# ("2.60623E+13"), which collapses many DISTINCT orders onto one value.
# Such ids cannot be used as a dedup key.
_SCI_NOTATION = re.compile(r"^-?\d+(\.\d+)?E[+-]?\d+$", re.IGNORECASE)

# How many colliding keys to keep for the on-screen report.
DUP_SAMPLE_SIZE = 5


def duplicate_report(keys, label, sample_size=DUP_SAMPLE_SIZE):
    """Count rows sharing a key, log the result, and return it as a dict.

    `keys` is the per-row key sequence. Returns {"label", "rows", "distinct",
    "colliding", "surplus", "samples"} where `surplus` is how many rows a
    dedup on this key would remove.

    Logged at INFO when the file is clean and WARNING when it is not, so a
    duplicated upload is visible in the log without reading the dashboard."""
    counts = Counter(keys)
    colliding = [k for k, n in counts.items() if n > 1]
    surplus = sum(counts[k] - 1 for k in colliding)
    report = {
        "label": label,
        "rows": len(keys),
        "distinct": len(counts),
        "colliding": len(colliding),
        "surplus": surplus,
        "samples": [(k, counts[k]) for k in colliding[:sample_size]],
    }
    if colliding:
        logger.warning(
            "%s: %d duplicate row(s) across %d key(s) — %d of %d rows are "
            "surplus and will be dropped (sample: %s)",
            label, surplus, len(colliding), surplus, len(keys),
            ", ".join(f"{k}x{n}" for k, n in report["samples"]),
        )
    else:
        logger.info("%s: no duplicates — %d rows, all keys distinct",
                    label, len(keys))
    return report


def _order_key(row):
    """The orderbook's uniqueness key:

        User ID + Order ID + Order Time + Exchg Order ID + Exchange Time + Tag

    Six components rather than four because a compiled orderbook that has been
    through Excel cannot be keyed on Order ID alone. In the 11-08-2026 file
    **21% of Order IDs came back in scientific notation** ("2.60811E+13"),
    which collapses thousands of distinct orders onto one value. The earlier
    key (user + date + order id + symbol) had to skip those rows entirely,
    so 16,519 genuine duplicates among them were counted twice.

    The exchange fields survive Excel intact, so including Exchg Order ID and
    both timestamps keeps the key discriminating even when Order ID is
    corrupted. Measured on 11-08: this key collapses 228,722 rows, of which
    228,719 are byte-identical duplicates — it removes duplicates and almost
    nothing else.
    """
    return (_user_key(row.user_id), row.order_id, row.order_time,
            row.exch_order_id, row.exchange_time, row.tag)


def dedup_orders(rows, label="orderbook"):
    """Drop duplicate orders on the six-part key above, keeping the first
    occurrence (lowest row id). The duplicate count is logged; use
    dedup_orders_with_report when the caller also wants to display it."""
    return dedup_orders_with_report(rows, label)[0]


def dedup_orders_with_report(rows, label="orderbook"):
    """(deduped rows, duplicate report) — see duplicate_report.

    Every row can be keyed: the key no longer depends on Order ID being
    intact, so there is no bypass path. A row whose Order ID is corrupted is
    still separated by its exchange id and timestamps."""
    best = {}
    keys = []
    corrupt = 0
    for row in rows:
        if row.order_id and _SCI_NOTATION.match(row.order_id):
            corrupt += 1
        key = _order_key(row)
        keys.append(key)
        current = best.get(key)
        if current is None or row.rowid < current.rowid:
            best[key] = row
    report = duplicate_report(keys, label)
    report["unkeyable"] = 0
    report["corrupt_order_ids"] = corrupt
    if corrupt:
        logger.warning(
            "%s: %d row(s) carry an Order ID mangled into scientific notation "
            "by Excel — the key still separates them by Exchg Order ID and the "
            "timestamps, but the source file should be exported as text",
            label, corrupt)
    return list(best.values()), report


def aggregate(rows, allocations=None, std_multiplier=None, type_map=None, dte=None):
    """Group orders by (date, server, user, segment) and attach each user's
    allocation from the summary (None when the user isn't in the summary).
    Users are grouped on their canonical id, so "4101961" and "04101961"
    are the same user; the report shows the zero-padded form when known.

    The SERVER a row groups under is the MATCHED MTM account's, not
    necessarily the order's own — same "cross-panel bleed" correction
    order_summary() already applies: every MStech panel shares one server,
    so a handful of orders export tagged with a server the account does not
    actually live on. Confirmed with the desk 28-11-2026 against a real MCX
    file: VS31 is a pure-GOLDM server and VS32 pure-SILVER per the MLOB, yet
    the orderbook had 2 GOLDM orders landing under VS32 and 4 SILVER orders
    under VS31 — without this, those few stray orders would fragment one
    account's Trade Value across two server rows and disagree with Orders
    Summary about which server the activity belongs to. An order whose user
    has no MTM entry still groups under its own server (nothing to match).

    `type_map` classifies each (user key, server key) account as "Int" or
    "Pos+Int" (the segregation classification); the Lots per Cr statistics
    and outlier bands are then computed per (date, algo, type) group.
    Without a map every account is one unlabelled group per algo.

    `dte` ("0DTE" / "1DTE" / "4DTE") excludes 25L/50L/75L placeholder
    allocations from the Lots-per-Cr judgment on 1DTE/4DTE — see
    TRADE_VALUE_PLACEHOLDER_ALLOCATIONS. None (the default) leaves every
    account judged on its real allocation."""
    allocations = allocations or {}
    type_map = type_map or {}
    type_index = _type_index(type_map)
    groups = {}
    display = {}
    for row in rows:
        user_key = _user_key(row.user_id)
        shown = display.get(user_key)
        if shown is None or (row.user_id.isdigit() and len(row.user_id) > len(shown)):
            display[user_key] = row.user_id
        # _pick_allocation only actually USES the passed-in server to
        # disambiguate when this user_key has more than one MTM entry (a
        # genuinely different account per server) — for the common
        # single-entry case it returns that entry regardless, so passing the
        # order's own (possibly stray) server here is safe: it still finds
        # the right account, whose OWN server is what the group then uses.
        _entry_for_server = _pick_allocation(allocations, user_key, row.server)
        group_server = (_server_key(_entry_for_server["server"])
                        if _entry_for_server else row.server)
        key = (row.trade_date, group_server, user_key, row.segment)
        group = groups.get(key)
        if group is None:
            group = groups[key] = {
                "order_count": 0,
                "quantity": Decimal("0"),
                "lots": Decimal("0"),
                "trade_value": Decimal("0"),
            }
        real_qty = _order_real_qty(row.qty, row.segment, row.trade_date)
        group["order_count"] += 1
        group["quantity"] += real_qty
        group["lots"] += _order_lots(row.qty, row.segment, row.trade_date)
        group["trade_value"] += row.avg_price * real_qty

    out = []
    for (trade_date, server, user_key, segment), group in groups.items():
        entry = _pick_allocation(allocations, user_key, server)
        user_id = display[user_key]
        if entry:
            # Prefer the summary's zero-padded id over a leading-zero-stripped one.
            mtm_id = entry["user_id"]
            if mtm_id.isdigit() and user_id.isdigit() and len(mtm_id) > len(user_id):
                user_id = mtm_id
        out.append({
            "trade_date": trade_date,
            "server": server,
            "user_id": user_id,
            "allocation": entry["allocation"] if entry else None,
            "algo": entry["algo"] if entry else "",
            # type comes from the MATCHED MTM account, whose id can carry an
            # account suffix the orderbook drops (JSR129 -> JSR129A31)
            "user_type": _resolve_type(
                type_map, type_index,
                _user_key(entry["user_id"]) if entry else user_key,
                _server_key(server)),
            "segment": segment,
            "order_count": group["order_count"],
            "quantity": group["quantity"],
            "lots": group["lots"],
            "trade_value": group["trade_value"],
        })
    # date DESC, then server, user_id, segment ASC
    out.sort(key=lambda r: (r["server"], r["user_id"], r["segment"]))
    out.sort(key=lambda r: r["trade_date"] or date.min, reverse=True)
    return _attach_lot_metrics(out, std_multiplier, dte)


def _lots_per_cr_stats(rows, std_multiplier=None):
    """Per (date, algo, type) ROBUST statistics of lots per Cr: the median,
    the scaled MAD (1.4826 × median absolute deviation — a std-dev
    equivalent that a blowing account cannot inflate), and the outlier range
    median +/- k * MAD. Returns {(date, algo, type): (median, mad, low, high)}."""
    k = std_multiplier if std_multiplier is not None else DEFAULT_STD_MULTIPLIER
    groups = {}
    for row in rows:
        if row.get("lots_per_cr") is None or not row["algo"]:
            continue
        groups.setdefault((row["trade_date"], row["algo"], row.get("user_type", "")),
                          []).append(row["lots_per_cr"])

    stats = {}
    for key, values in groups.items():
        med = statistics.median(values)
        mad = statistics.median(abs(v - med) for v in values) * _MAD_SCALE
        stats[key] = (med, mad, med - k * mad, med + k * mad)
    return stats


def user_lot_observations(rows, std_multiplier=None, dte=None):
    """One observation per (date, algo, user): the OUTLIER UNIT IS THE USER.

    A report row is per (user, segment), so a user trading NIFTY and SENSEX
    would otherwise be judged twice on partial exposures. Here the user's
    lots are summed across all their segments (and servers) inside the algo
    and normalised by their TOTAL allocation (one account per server):

        normalise   = total allocation / 1,00,000
        lots per Cr = total lots / normalise

    Every account normalises the same way — allocations below 1,00,000 get a
    fractional normalise (80,000 -> 0.8, …, 20,000 -> 0.2). Users with no
    usable allocation carry no metric and a blank flag. Each observation
    carries the (date, algo) band (mean ± k·σ over the per-user lots per Cr)
    and its outlier flag. Rows without an algo produce no observation.

    `dte`, on 1DTE/4DTE only, excludes an account from this judgment
    entirely (no metric, no band membership, no outlier flag — same as a
    missing allocation) when its COMBINED total allocation (across every
    server they trade this algo on, not per server-row) is EXACTLY 25L,
    50L, or 75L — see TRADE_VALUE_PLACEHOLDER_ALLOCATIONS. 0DTE, or `dte`
    left as None, always judges every account on its real allocation."""
    obs_map = {}
    for row in rows:
        if not row["algo"]:
            continue
        key = (row["trade_date"], row["algo"], row.get("user_type", ""),
               _user_key(row["user_id"]))
        o = obs_map.get(key)
        if o is None:
            o = obs_map[key] = {
                "trade_date": row["trade_date"],
                "algo": row["algo"],
                "user_type": key[2],
                "user_key": key[3],
                "user_id": row["user_id"],
                "lots": Decimal("0"),
                "_alloc_by_server": {},
                "_servers": [],
            }
        o["lots"] += row["lots"]
        server = _server_key(row["server"])
        if server not in o["_servers"]:
            o["_servers"].append(server)
        if row["allocation"] is not None:
            o["_alloc_by_server"][server] = row["allocation"]

    out = list(obs_map.values())
    for o in out:
        alloc_by_server = o.pop("_alloc_by_server")
        allocation = sum(alloc_by_server.values(), Decimal("0")) if alloc_by_server else None
        o["allocation"] = allocation
        # placeholder-allocation accounts (25L/50L/75L combined, 1DTE/4DTE
        # only) are excluded from the judgment below the same way a missing
        # allocation already is — no normalise/lots_per_cr computed for them,
        # so they can't enter the median/band stats or get an outlier flag.
        excluded = (dte in ("1DTE", "4DTE")
                   and allocation in TRADE_VALUE_PLACEHOLDER_ALLOCATIONS)
        o["normalise"] = (allocation / NORMALISE_BASE) if allocation and not excluded else None
        o["lots_per_cr"] = (o["lots"] / o["normalise"]) if o["normalise"] else None
        o["server"] = " / ".join(s for s in o.pop("_servers") if s)

    stats = _lots_per_cr_stats(out, std_multiplier)
    for o in out:
        stat = stats.get((o["trade_date"], o["algo"], o["user_type"]))
        if o["lots_per_cr"] is None or stat is None:
            o["outlier"], o["band_low"], o["band_high"] = "", None, None
            continue
        _, _, low, high = stat
        o["band_low"], o["band_high"] = low, high
        if o["lots_per_cr"] < low:
            o["outlier"] = "Below average range"
        elif o["lots_per_cr"] > high:
            o["outlier"] = "Above average range"
        else:
            o["outlier"] = "In range"
    return out


def _attach_lot_metrics(rows, std_multiplier=None, dte=None):
    """Add Normalise (allocation / 1,00,000) and Lots per Cr (that ROW's lots
    ÷ normalise — it documents the row), then judge outliers PER USER
    (combined lots ÷ combined normalise, see user_lot_observations) and
    stamp the user's flag on each of their rows. Rows with no allocation or
    no algo can't be judged and stay blank.

    `dte` is passed only to the per-user judgment below, never to this row's
    own Normalise/Lots per Cr: the 25L/50L/75L placeholder exclusion
    (TRADE_VALUE_PLACEHOLDER_ALLOCATIONS) is a judgment-only adjustment, so
    a row's own figures here always reflect the account's REAL allocation,
    exactly as before — only the outlier VERDICT (Below/In/Above, blank for
    an excluded account) can change on 1DTE/4DTE."""
    for row in rows:
        allocation = row["allocation"]
        row["normalise"] = (allocation / NORMALISE_BASE) if allocation else None
        row["lots_per_cr"] = (row["lots"] / row["normalise"]) if row["normalise"] else None

    flags = {(o["trade_date"], o["algo"], o["user_type"], o["user_key"]): o["outlier"]
             for o in user_lot_observations(rows, std_multiplier, dte)}
    for row in rows:
        row["outlier"] = flags.get(
            (row["trade_date"], row["algo"], row.get("user_type", ""),
             _user_key(row["user_id"])), "")
    return rows


def split_rows_by_segment(rows, std_multiplier=None, dte=None):
    """{index: rows} — the report rows grouped per index (NIFTY / BANKNIFTY /
    SENSEX, whichever the orderbook holds), each group's outlier bands
    RE-JUDGED within that index. The split is in place: `rows` keeps the
    corrected flags.

    Lot sizes differ per index (NIFTY 65, SENSEX 20, BANKNIFTY 30 today), so
    lots per Cr sits on a different scale in each — pooling them would give
    every index a median that belongs to none of them.

    A report row is per (user, segment), so each row lands in exactly one
    group. NOTE the trade-off: a user trading two indexes now appears in
    both tables, and in each their lots per Cr is that index's lots over
    their WHOLE allocation — a partial-exposure figure, not the combined
    one. multi_index_users() reports how many users that affects.

    `dte` is passed straight through to _attach_lot_metrics() for each
    index's re-judgment, so the 25L/50L/75L placeholder exclusion (on
    1DTE/4DTE) applies per-index exactly like it applies to the pooled
    aggregate() call."""
    groups = {}
    for row in rows:
        groups.setdefault(row["segment"], []).append(row)
    for part in groups.values():
        _attach_lot_metrics(part, std_multiplier, dte)
    return dict(sorted(groups.items()))


def multi_index_users(rows):
    """How many distinct users traded more than one index, and which — the
    accounts whose per-index Lots per Cr is a partial exposure (see
    split_rows_by_segment). Returns (count, {user id: [indexes]})."""
    by_user = {}
    for row in rows:
        by_user.setdefault(row["user_id"], set()).add(row["segment"])
    multi = {user: sorted(segs) for user, segs in by_user.items() if len(segs) > 1}
    return len(multi), multi


def format_row(row):
    return [
        row["trade_date"].strftime("%d-%m-%Y") if row["trade_date"] else "",
        row["server"],
        row["user_id"],
        _fmt_decimal(row["allocation"], places=0) if row["allocation"] is not None else "",
        row.get("algo", ""),
        row.get("user_type", ""),
        row["segment"],
        row["order_count"],
        _fmt_decimal(row["quantity"], places=0),
        _fmt_decimal(row["lots"], places=0),
        # every magnitude in a table is a whole number; only the Cr / Lakh
        # compact values (format_crore) and the percentages keep decimals
        _fmt_decimal(row["normalise"], places=0) if row.get("normalise") is not None else "",
        _fmt_decimal(row["lots_per_cr"], places=0) if row.get("lots_per_cr") is not None else "",
        _fmt_decimal(row["trade_value"], places=0),
        row.get("outlier", ""),
    ]


def algo_summary(rows, std_multiplier=None, dte=None):
    """Per (date, algo) outlier summary, ALL columns in users: "Total Users"
    (distinct users of the algo), the per-USER lots per Cr statistics (median,
    median +/- k*MAD range — see user_lot_observations), and how many USERS
    fall below / in / above the band, so Below + In + Above = Total Users
    (users with no usable allocation, or on 1DTE/4DTE a 25L/50L/75L
    placeholder allocation, carry no lots per Cr and are the only ones that
    can fall outside the three flag columns). Pass the SAME std_multiplier
    AND dte that were given to aggregate() so the band and median shown
    match the flags on the rows (the placeholder exclusion on 1DTE/4DTE
    changes which accounts are judged, so it must change the band they are
    judged against too)."""
    observations = user_lot_observations(rows, std_multiplier, dte)
    stats = _lots_per_cr_stats(observations, std_multiplier)
    counts = {}
    for o in observations:
        key = (o["trade_date"], o["algo"], o["user_type"])
        group = counts.setdefault(key, {"users": 0, "below": 0, "in_range": 0, "above": 0})
        group["users"] += 1
        if o["outlier"] == "Below average range":
            group["below"] += 1
        elif o["outlier"] == "Above average range":
            group["above"] += 1
        elif o["outlier"] == "In range":
            group["in_range"] += 1

    out = []
    for (trade_date, algo, user_type), group in counts.items():
        # a group whose users all lack an allocation has no statistics
        mean, std, low, high = stats.get((trade_date, algo, user_type),
                                         (None, None, None, None))
        out.append({
            "trade_date": trade_date,
            "algo": algo,
            "user_type": user_type,
            "users": group["users"],
            "median_lots_per_cr": mean,
            "std_dev": std,
            "band_low": low,
            "band_high": high,
            "below": group["below"],
            "in_range": group["in_range"],
            "above": group["above"],
        })
    out.sort(key=lambda r: (
        (0, int(r["algo"])) if str(r["algo"]).isdigit() else (1, str(r["algo"])),
        r["user_type"],
    ))
    out.sort(key=lambda r: r["trade_date"] or date.min, reverse=True)
    return out


def format_summary_row(row):
    has_stats = row["median_lots_per_cr"] is not None
    return [
        row["algo"],
        row["user_type"],
        row["users"],
        _fmt_decimal(row["median_lots_per_cr"], places=0) if has_stats else "",
        (f"{_fmt_decimal(row['band_low'], places=0)}–"
         f"{_fmt_decimal(row['band_high'], places=0)}") if has_stats else "",
        row["below"],
        row["in_range"],
        row["above"],
    ]


def order_summary(orders, allocations=None, type_map=None, bands=None):
    """Per (algo, Int / Pos+Int) order counts, each row carrying its server
    breakdown for the drill-down:

        {"algo", "user_type", "users", "orders", "executed", "failed",
         "hedge", "var", "servers": [{"server", "users", "orders", ...}]}

    `orders` must come from read_orderbook(..., all_statuses=True) — with
    only the COMPLETE rows the Failed column is structurally 0.

      * Total Orders — every order the user fired, whatever its outcome
      * Executed     — status COMPLETE (ties to the Trade Value Orders KPI)
      * Failed       — rejected / cancelled
      * Pending      — still live at end of day (OPEN / OPEN_PENDING): NOT
                       a failure, so it gets its own column
      * Hedge / VAR  — EXECUTED orders tagged `h_…` / `v_…`, so both are
                       slices of Executed and never exceed it. A cancelled
                       hedge placed nothing in the market and is counted in
                       Failed, with every other cancellation

    Deduplication matches the trade value exactly: the COMPLETE rows are
    deduped as their own set (so Executed ties to the KPI), the non-COMPLETE
    rows as another.

    Only OPTION orders count — the same scope as the strikes section. A
    futures row is not index-options activity: one rejected
    BANKNIFTY28JUL26FUT from a NIFTY-algo account would otherwise invent an
    algo row in an index that algo never traded, and break the user-count
    reconciliation with the Trade Value tables (which see no executed order
    from it).

    The (algo, type) of an order is resolved EXACTLY as aggregate() resolves
    it for the trade value rows, so the two tables always agree. In
    particular a user with no MTM entry has neither — they collect in one
    blank "—" group instead of inheriting their server's algo, which would
    invent an Int block under an algo that is entirely Pos+Int."""
    allocations = allocations or {}
    type_map = type_map or {}
    type_index = _type_index(type_map)

    complete = [o for o in orders if o.status == "COMPLETE"]
    rest = [o for o in orders if o.status != "COMPLETE"]
    deduped = (dedup_orders(complete, "orders summary · executed")
               + dedup_orders(rest, "orders summary · not executed"))

    is_option = {}
    groups = {}
    for row in deduped:
        opt = is_option.get(row.symbol)
        if opt is None:
            opt = is_option[row.symbol] = parse_strike(row.symbol, bands) is not None
        if not opt:
            continue
        user_key = _user_key(row.user_id)
        entry = _pick_allocation(allocations, user_key, row.server)
        # The SERVER shown is the matched account's, not the order's. They can
        # disagree: a handful of orders arrive tagged with a server the account
        # does not live on (cross-panel bleed — every MStech panel shares one
        # server, so exports cross-fetch other panels' rows). Taking the algo
        # from the MTM and the server from the order paired VS23's algo 1 with
        # the name VS5, reading as "VS5 runs algo 1" when VS5 is wholly algo 8.
        # One source for both keeps the pairing truthful; server_mismatches()
        # reports the orders this hides.
        server_key = _server_key(entry["server"] if entry else row.server)
        algo = entry["algo"] if entry else ""
        user_type = (_resolve_type(type_map, type_index,
                                   _user_key(entry["user_id"]), server_key)
                     if entry else "")
        group = groups.setdefault((algo, user_type), {"users": set(), "servers": {}})
        group["users"].add(user_key)
        bucket = group["servers"].setdefault(
            server_key, {"users": set(), "orders": 0, "executed": 0,
                         "failed": 0, "margin": 0, "other": 0,
                         "pending": 0, "hedge": 0, "var": 0, "outside": 0})
        bucket["users"].add(user_key)
        bucket["orders"] += 1
        # STATUS first, then the tag sub-divides only what executed — so Hedge
        # and VAR are slices of Executed, never of Total Orders. Counting the
        # tag across all statuses (the previous behaviour) reported hedge
        # orders that were cancelled as hedge activity: on 11-08 that read
        # 1,82,855 hedge against 3,09,760 executed.
        # Outside the session wins over STATUS — the desk's rule is that such an
        # order is out-of-market whatever became of it. Carving it out here (as
        # opposed to counting it twice) is what keeps
        #     Total Orders = Executed + Rejected + Pending + Out of market
        if is_out_of_market(row.minute):
            bucket["outside"] += 1
        elif row.status == "COMPLETE":
            bucket["executed"] += 1
            if row.category == "hedge":
                bucket["hedge"] += 1
            elif row.category == "var":
                bucket["var"] += 1
        elif row.status in PENDING_STATUSES:
            bucket["pending"] += 1     # still live — not a failure
        else:
            bucket["failed"] += 1
            # Margin and Others PARTITION the failures — everything that is not
            # margin is Others, so Rejected = Margin Rejection + Others always
            # holds and no order can fall between the two columns.
            if is_margin_reject(row.status_message, row.status):
                bucket["margin"] += 1
            else:
                bucket["other"] += 1

    out = []
    for (algo, user_type), group in groups.items():
        servers = [{"server": server, "users": len(b["users"]), "orders": b["orders"],
                    "executed": b["executed"], "failed": b["failed"],
                    "margin": b["margin"], "other": b["other"],
                    "pending": b["pending"], "outside": b["outside"],
                    "hedge": b["hedge"], "var": b["var"]}
                   for server, b in sorted(group["servers"].items())]
        out.append({
            "algo": algo,
            "user_type": user_type,
            # distinct across the algo's servers — a user on two servers counts once
            "users": len(group["users"]),
            # the ids themselves, so the blank-algo group can name the users
            # that fired orders but are in no User MTM
            "user_ids": sorted(group["users"]),
            "orders": sum(s["orders"] for s in servers),
            "executed": sum(s["executed"] for s in servers),
            "failed": sum(s["failed"] for s in servers),
            "margin": sum(s["margin"] for s in servers),
            "other": sum(s["other"] for s in servers),
            "pending": sum(s["pending"] for s in servers),
            "outside": sum(s["outside"] for s in servers),
            "hedge": sum(s["hedge"] for s in servers),
            "var": sum(s["var"] for s in servers),
            "servers": servers,
        })
    # numeric algos first in numeric order, then text algos, blank (unmatched) last
    out.sort(key=lambda r: (
        (2, "") if r["algo"] == "" else
        (0, int(r["algo"])) if str(r["algo"]).isdigit() else (1, str(r["algo"])),
        r["user_type"],
    ))
    return out


def order_summary_totals(rows):
    """The all-algo total row for the orders summary. Users are distinct
    across algos only in so far as the rows already are — a user belongs to
    one (algo, type) group, so the counts add up."""
    return {
        "users": sum(r["users"] for r in rows),
        "orders": sum(r["orders"] for r in rows),
        "executed": sum(r["executed"] for r in rows),
        "failed": sum(r["failed"] for r in rows),
        "margin": sum(r["margin"] for r in rows),
        "other": sum(r["other"] for r in rows),
        "pending": sum(r["pending"] for r in rows),
        "outside": sum(r["outside"] for r in rows),
        "hedge": sum(r["hedge"] for r in rows),
        "var": sum(r["var"] for r in rows),
    }


def format_order_row(row):
    # blank algo / type = a user with no MTM entry, shown as an explicit dash
    return [row["algo"] or "—", row["user_type"] or "—", row["users"], row["orders"],
            row["executed"], row["failed"], row["margin"], row["other"],
            row["pending"], row["outside"], row["hedge"], row["var"]]


def _algo_cell(row):
    """The algo as a NUMBER where it is one, so the column sorts and pivots.

    order_summary carries it as a string ("1", "") because the HTML needs text;
    an unmatched row has no algo and stays blank."""
    algo = row.get("algo", "")
    text = str(algo).strip()
    return int(text) if text.isdigit() else text


def add_orders_sheet(workbook, order_rows, suffix=""):
    """Append the "Orders" sheet: one row per (algo, type) with its servers
    listed underneath, then the grand total. `suffix` (e.g. " 2") names the
    second User MTM's sheet, matching the Segregation / summary sets."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    sheet = workbook.create_sheet("Orders" + suffix)
    bold = Font(bold=True)
    header = ORDER_SUMMARY_HEADER
    for col_idx, title in enumerate(header, start=1):
        cell = sheet.cell(row=1, column=col_idx, value=title)
        cell.font = bold
        sheet.column_dimensions[get_column_letter(col_idx)].width = max(len(title) + 3, 12)

    r = 2
    for row in order_rows:
        for col_idx, value in enumerate(format_order_row(row), start=1):
            cell = sheet.cell(row=r, column=col_idx, value=value)
            cell.font = bold
            if col_idx > 2 and isinstance(value, (int, float)):
                cell.number_format = INDIAN_XLSX_FMT
        r += 1
        for s in row["servers"]:
            # The algo is REPEATED on every server row rather than left blank
            # under its group header. A blank reads as "no algo" once the sheet
            # is sorted or filtered — which is the first thing anyone does to a
            # spreadsheet — and it cannot be pivoted at all. The visual grouping
            # is carried by the bold group row above instead.
            values = [_algo_cell(row), f"  {s['server']}", s["users"], s["orders"],
                      s["executed"], s["failed"], s["margin"], s["other"],
                      s["pending"], s["outside"], s["hedge"], s["var"]]
            for col_idx, value in enumerate(values, start=1):
                cell = sheet.cell(row=r, column=col_idx, value=value)
                if col_idx > 2 and isinstance(value, (int, float)):
                    cell.number_format = INDIAN_XLSX_FMT
            r += 1

    totals = order_summary_totals(order_rows)
    for col_idx, value in enumerate(
            ["Total", "", totals["users"], totals["orders"], totals["executed"],
             totals["failed"], totals["margin"], totals["other"],
             totals["pending"], totals["outside"], totals["hedge"],
             totals["var"]], start=1):
        cell = sheet.cell(row=r, column=col_idx, value=value)
        cell.font = bold
        if col_idx > 2 and isinstance(value, (int, float)):
            cell.number_format = INDIAN_XLSX_FMT
    sheet.freeze_panes = "A2"


# Dot series on the intraday chart. STATUS decides first — an order that never
# executed placed nothing in the market — and the TAG then sub-divides only the
# orders that did complete:
#
#     complete = every executed lot            (= stoxxo + hedge + var)
#       stoxxo   executed, normal tag
#       hedge    executed, h_ tag
#       var      executed, v_ tag
#     failed   = every cancelled / rejected lot, WHATEVER the tag
#     outside  = stamped outside 09:15-15:40, WHATEVER the status
#
# These OVERLAP by design: `complete` is the total and the next three are its
# parts, so the legend must not be summed. An earlier version checked the tag
# first, which put failed hedges into `hedge` — on 11-08 that inflated hedge to
# 15.6 lakh lots against a 5.6 lakh executed book, and left `failed` showing
# 1.1% of real failures because only normal-tagged failures reached it.
LOT_CATEGORIES = ("complete", "stoxxo", "hedge", "var",
                  "failed", "margin", "other", "outside")

# The parts of `complete`; used to assert the split adds back up.
LOT_EXECUTED_PARTS = ("stoxxo", "hedge", "var")

# The parts of `failed` — a partition, so these two DO sum to it.
LOT_FAILED_PARTS = ("margin", "other")


def _lot_categories(order):
    """Every series an order belongs to — a list, because `complete` overlaps
    its own parts. Pending orders are still live and belong to none of them,
    the same way the Orders Summary treats them as neither executed nor
    failed."""
    # FIRST, before status is looked at: outside the session overrides whatever
    # became of the order, matching the Orders Summary. Sitting below the
    # COMPLETE branch it missed executed ones — 13 fills stamped 08:39 and 08:57
    # on 18-08-2026 were counted as ordinary Stoxxo lots.
    if is_out_of_market(order.minute):
        return ["outside"]
    if order.status == "COMPLETE":
        if order.category == "hedge":
            return ["complete", "hedge"]
        if order.category == "var":
            return ["complete", "var"]
        return ["complete", "stoxxo"]
    if order.status in PENDING_STATUSES:
        return []
    # `failed` is the total and margin/other are its two halves, so a failed
    # order always appears in exactly two of these series
    return ["failed",
            "margin" if is_margin_reject(order.status_message, order.status)
            else "other"]


def lots_timeline(orders, allocations=None, deduped=True):
    """{index: {"algos", "cats", "rows"}} — lots fired per minute, split by algo
    and by the colour category above.

    `rows` is [[minute, algo index, category index, lots], ...] with minute as
    "HH:MM", compact enough to embed and let the browser re-bucket to any
    timeframe and filter by algo without a round trip.

    Square-off orders are excluded: they close a position rather than place
    one, and on an expiry day they would otherwise dominate the last buckets.
    Orders whose file carried no usable time are skipped and counted."""
    allocations = allocations or {}
    per_index, skipped = {}, 0

    for row in orders:
        # Square-off is excluded because it closes a position rather than
        # placing one — but NOT when the order is out of market. There the
        # desk's rule is that everything shows regardless, and on 18-08-2026
        # 23,046 of the 30,542 out-of-market orders were square-offs, so the
        # exclusion would have hidden three quarters of the finding.
        if not row.minute or (row.category == "sqoff"
                              and not is_out_of_market(row.minute)):
            skipped += not row.minute
            continue
        cats = _lot_categories(row)
        if not cats:
            continue                      # pending: live, in none of the series
        entry = _pick_allocation(allocations, _user_key(row.user_id), row.server)
        algo = str(entry["algo"]) if entry and entry["algo"] else "—"
        lots = _order_lots(row.qty, row.segment, row.trade_date)
        bucket = per_index.setdefault(row.segment, {})
        for cat in cats:                  # `complete` AND the part it belongs to
            key = (row.minute, algo, cat)
            bucket[key] = bucket.get(key, Decimal("0")) + lots

    out = {}
    for index, buckets in per_index.items():
        algos = sorted({k[1] for k in buckets},
                       key=lambda a: (0, int(a)) if a.isdigit() else (1, a))
        algo_at = {a: i for i, a in enumerate(algos)}
        cat_at = {c: i for i, c in enumerate(LOT_CATEGORIES)}
        rows = [[minute, algo_at[algo], cat_at[cat], round(float(lots), 2)]
                for (minute, algo, cat), lots in sorted(buckets.items())]
        out[index] = {"algos": algos, "cats": list(LOT_CATEGORIES), "rows": rows}
    if skipped:
        logger.warning("lots timeline: %d order(s) had no readable Order Time "
                       "and are absent from the chart", skipped)
    return out


def volume_timeline(orders):
    """{index: [[minute, quantity], ...]} — traded QUANTITY per minute, our own.

    Quantity, not lots, so it is directly comparable with an exchange volume
    figure (exchanges report contracts). Completed orders only: volume means
    what transacted, so a cancelled order contributed nothing to the tape.
    Square-off is included — it is a real trade — unlike the lots panel, which
    excludes it because there the question is what was *placed*."""
    per_index = {}
    for row in orders:
        if row.status != "COMPLETE" or not row.minute:
            continue
        bucket = per_index.setdefault(row.segment, {})
        # real underlying quantity, not the raw qty field — for MCX that
        # field is the LOT COUNT (see _order_real_qty), and this must stay
        # comparable to the exchange's own contract-unit volume figure
        bucket[row.minute] = (bucket.get(row.minute, Decimal("0"))
                              + _order_real_qty(row.qty, row.segment, row.trade_date))
    return {index: [[m, float(q)] for m, q in sorted(b.items())]
            for index, b in per_index.items()}


def strike_report(orders, allocations=None, bands=None):
    """The two strike summaries, computed over (deduped) orders:

      * by_algo_server — per (algo, server): how many DISTINCT contracts
        (segment, strike, CE/PE) were traded. The algo comes from the
        same MTM allocation matching as the trade value rows; orders whose
        user has no MTM entry land in a blank-algo bucket.
      * per_strike — per contract: total lots (sum |qty| / lot size, the same
        date-based lot math as the trade value rows) and order count.

    A contract has no expiry axis — one orderbook holds a single expiry per
    index, entered in the dashboard and applied as a display label there.
    Orders whose symbol doesn't parse as an option contract are skipped."""
    allocations = allocations or {}
    # Server -> algo fallback for users with no MTM entry: a server's algo is
    # the algo of its MTM accounts (the most common one, should they ever
    # mix), so an unmatched user doesn't spawn a duplicate blank-algo row
    # for a server that already sits under an algo.
    server_algo_votes = {}
    for entries in allocations.values():
        for entry in entries:
            if entry["algo"]:
                server_algo_votes.setdefault(entry["server"], Counter())[entry["algo"]] += 1
    server_algo = {server: votes.most_common(1)[0][0]
                   for server, votes in server_algo_votes.items()}

    parse_cache = {}
    for row in orders:
        if row.symbol not in parse_cache:
            parse_cache[row.symbol] = parse_strike(row.symbol, bands)

    by_algo_server = {}
    per_strike = {}
    for row in orders:
        contract = parse_cache[row.symbol]
        if contract is None:
            continue
        entry = _pick_allocation(allocations, _user_key(row.user_id), row.server)
        server_key = _server_key(row.server)
        algo = entry["algo"] if entry else server_algo.get(server_key, "")
        by_algo_server.setdefault((algo, server_key), set()).add(contract)
        group = per_strike.setdefault(contract, {"lots": Decimal("0"), "order_count": 0,
                                                 "breakdown": {}})
        lots = _order_lots(row.qty, row.segment, row.trade_date)
        group["lots"] += lots
        group["order_count"] += 1
        # per (algo, trade kind) split — feeds the chain's hedge/var/sqoff/algo filters
        bkey = (algo, row.category)
        group["breakdown"][bkey] = group["breakdown"].get(bkey, Decimal("0")) + lots

    # each row keeps its contract set so the count can be re-filtered by
    # expiry / index in the dashboard and DOR.html
    algo_rows = [
        {"algo": algo, "server": server, "strike_count": len(contracts),
         "contracts": sorted(contracts)}
        for (algo, server), contracts in by_algo_server.items()
    ]
    # numeric algos first in numeric order, then text algos, blank (unmatched) last
    algo_rows.sort(key=lambda r: (
        (2, "") if r["algo"] == "" else
        (0, int(r["algo"])) if str(r["algo"]).isdigit() else (1, str(r["algo"])),
        r["server"],
    ))
    strike_rows = [
        {"segment": c[0], "strike": c[1], "opt_type": c[2],
         "lots": g["lots"], "order_count": g["order_count"],
         "breakdown": g["breakdown"]}
        for c, g in per_strike.items()
    ]
    strike_rows.sort(key=lambda r: (r["segment"], r["strike"], r["opt_type"]))
    return {"by_algo_server": algo_rows, "per_strike": strike_rows}


def strike_chain(per_strike):
    """Pivot the per-strike rows into an option-chain view:
    {segment: [(ce_lots, strike, pe_lots), ...]} — one row per strike price,
    sorted by strike, CE and PE lots side by side (0 when only one side
    traded). Keys come out sorted by segment."""
    by_key = {}
    for row in per_strike:
        sides = by_key.setdefault(row["segment"], {}) \
                      .setdefault(row["strike"], {"CE": Decimal("0"), "PE": Decimal("0")})
        sides[row["opt_type"]] += row["lots"]
    return {
        segment: [(sides[s]["CE"], s, sides[s]["PE"]) for s in sorted(sides)]
        for segment, sides in sorted(by_key.items())
    }


def add_strikes_sheet(workbook, strikes, expiry_map=None):
    """Append the "Strikes" sheet: the per-(algo, server) distinct strike
    counts in columns A-C, and one option-chain block (CE | Strike | PE) per
    segment stacked from column E. `expiry_map` ({index: expiry text entered
    in the dashboard}) captions each block. Lots are whole numbers."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    sheet = workbook.create_sheet("Strikes")
    bold = Font(bold=True)

    for col_idx, title in enumerate(STRIKE_ALGO_HEADER, start=1):
        cell = sheet.cell(row=1, column=col_idx, value=title)
        cell.font = bold
        sheet.column_dimensions[get_column_letter(col_idx)].width = max(len(title) + 4, 12)
    for r, row in enumerate(strikes["by_algo_server"], start=2):
        sheet.cell(row=r, column=1, value=row["algo"])
        sheet.cell(row=r, column=2, value=row["server"])
        sheet.cell(row=r, column=3, value=row["strike_count"])
    # a per-(algo, server) count can share strikes with another server, so the
    # overall figure is the distinct count, not the column sum
    total_row = len(strikes["by_algo_server"]) + 2
    sheet.cell(row=total_row, column=1, value="Total (distinct)").font = bold
    sheet.cell(row=total_row, column=3, value=len(strikes["per_strike"])).font = bold

    # One chain block per index, SIDE BY SIDE (not stacked) — each block gets
    # its own 3 columns (CE | Strike | PE) plus a blank spacer column, all
    # starting at row 1 so BANKNIFTY / NIFTY / SENSEX read left to right like
    # the dashboard's own side-by-side cards.
    offset = len(STRIKE_ALGO_HEADER) + 2  # leave column D blank before the first block
    block_width = len(STRIKE_CHAIN_HEADER) + 1
    for i, (segment, rows) in enumerate(strike_chain(strikes["per_strike"]).items()):
        col = offset + i * block_width
        for j in range(len(STRIKE_CHAIN_HEADER)):
            sheet.column_dimensions[get_column_letter(col + j)].width = 12
        label = (expiry_map or {}).get(segment, "")
        r = 1
        sheet.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 2)
        title = sheet.cell(row=r, column=col, value=f"{segment} {label}".rstrip())
        title.font = bold
        r += 1
        for j, header in enumerate(STRIKE_CHAIN_HEADER):
            sheet.cell(row=r, column=col + j, value=header).font = bold
        r += 1
        ce_total = pe_total = Decimal("0")
        for ce, strike, pe in rows:
            sheet.cell(row=r, column=col, value=int(round(ce))).number_format = INDIAN_XLSX_FMT
            sheet.cell(row=r, column=col + 1, value=strike)
            sheet.cell(row=r, column=col + 2, value=int(round(pe))).number_format = INDIAN_XLSX_FMT
            ce_total += ce
            pe_total += pe
            r += 1
        for j, value in enumerate((int(round(ce_total)), "Total", int(round(pe_total)))):
            cell = sheet.cell(row=r, column=col + j, value=value)
            cell.font = bold
            if j != 1:
                cell.number_format = INDIAN_XLSX_FMT
    sheet.freeze_panes = "A2"


def report_csv_text(rows):
    buffer = io.StringIO()
    writer = csv.writer(buffer)
    writer.writerow(REPORT_HEADER)
    for row in rows:
        writer.writerow(format_row(row))
    return buffer.getvalue()


def _excel_number(value, places=2):
    if value is None:
        return None
    return round(float(value), places)


def _excel_report_row(row):
    # User id stays a string cell so Excel keeps leading zeros ("04101961").
    return [
        row["trade_date"].strftime("%d-%m-%Y") if row["trade_date"] else "",
        row["server"],
        row["user_id"],
        _excel_number(row["allocation"], places=0),
        row["algo"],
        row.get("user_type", ""),
        row["segment"],
        row["order_count"],
        _excel_number(row["quantity"], places=0),
        _excel_number(row["lots"], places=0),
        _excel_number(row.get("normalise")),
        _excel_number(row.get("lots_per_cr")),
        _excel_number(row["trade_value"]),
        row.get("outlier", ""),
    ]


def add_report_sheets(workbook, rows, std_multiplier=None, summary_groups=None, dte=None):
    """Append the "tradevalue" and "summary" sheets to an existing openpyxl
    workbook (used to combine this report with other reports in one file).
    `summary_groups` ([(sheet title, rows), ...]) writes one summary sheet
    per group — used when a secondary User MTM splits the outlier bands.
    `dte` is passed through to algo_summary() so the Excel "summary" sheet's
    median/band match the "tradevalue" sheet's own outlier flags (on
    1DTE/4DTE, accounts on a 25L/50L/75L placeholder allocation are excluded
    from both — see user_lot_observations)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    sheet = workbook.create_sheet("tradevalue")
    sheet.append(REPORT_HEADER)
    for row in rows:
        sheet.append(_excel_report_row(row))

    bold = Font(bold=True)
    sized = [(sheet, REPORT_HEADER)]
    for title, group_rows in summary_groups or [("summary", rows)]:
        summary_sheet = workbook.create_sheet(title)
        summary_sheet.append(SUMMARY_HEADER)
        for srow in algo_summary(group_rows, std_multiplier, dte):
            has_stats = srow["median_lots_per_cr"] is not None
            summary_sheet.append([
                srow["algo"],
                srow["user_type"],
                srow["users"],
                _excel_number(srow["median_lots_per_cr"]),
                (f"{_fmt_decimal(srow['band_low'])}–{_fmt_decimal(srow['band_high'])}"
                 if has_stats else ""),
                srow["below"],
                srow["in_range"],
                srow["above"],
            ])
        sized.append((summary_sheet, SUMMARY_HEADER))

    for ws, header in sized:
        for col_idx, title in enumerate(header, start=1):
            ws.cell(row=1, column=col_idx).font = bold
            ws.column_dimensions[get_column_letter(col_idx)].width = max(len(title) + 4, 12)
        ws.freeze_panes = "A2"


def write_report_excel(rows, target, std_multiplier=None, strikes=None):
    """Write the report workbook: sheet "tradevalue" holds the full report,
    sheet "summary" the per-algo outlier table, plus the "Strikes" sheet when
    strike data is given. `target` may be a filesystem path or a writable
    buffer."""
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.remove(workbook.active)
    add_report_sheets(workbook, rows, std_multiplier)
    if strikes:
        add_strikes_sheet(workbook, strikes)
    workbook.save(target)


def report_excel_bytes(rows, std_multiplier=None, strikes=None):
    buffer = io.BytesIO()
    write_report_excel(rows, buffer, std_multiplier, strikes)
    return buffer.getvalue()


def write_report(rows, output_path, std_multiplier=None, strikes=None):
    if str(output_path).lower().endswith(".csv"):
        with open(output_path, "w", newline="", encoding="utf-8") as fh:
            fh.write(report_csv_text(rows))
    else:
        write_report_excel(rows, output_path, std_multiplier, strikes)


def report_totals(rows):
    return {
        "users": len({r["user_id"] for r in rows if r["user_id"]}),
        "orders": sum(r["order_count"] for r in rows),
        "lots": sum((r["lots"] for r in rows), Decimal("0")),
        "trade_value": sum((r["trade_value"] for r in rows), Decimal("0")),
    }


_TV_TYPE_ORDER = {"Int": 0, "Pos+Int": 1}


def _tv_totals(leaf_dicts):
    """report_totals()'s same four metrics (Users, Orders, Total Lots,
    Trade Value), reduced from a list of already-grouped leaf buckets
    instead of raw rows — the shared reduction used at every level of
    trade_value_pivot() below, so an algo's total and a type's subtotal are
    computed the exact same way as a server's own detail row, just over a
    wider set of leaves."""
    return {
        "users": len(set().union(*(d["user_ids"] for d in leaf_dicts)) if leaf_dicts else set()),
        "orders": sum(d["orders"] for d in leaf_dicts),
        "lots": sum((d["lots"] for d in leaf_dicts), Decimal("0")),
        "trade_value": sum((d["trade_value"] for d in leaf_dicts), Decimal("0")),
    }


def trade_value_pivot(rows):
    """Algo -> Int / Pos+Int -> Server, three-level drill-down of the SAME
    four metrics as the per-index KPI cards (Users, Orders, Total Lots,
    Trade Value) — same shape/interaction as the Segregation pivot
    (dor.py's _pivot_table / _tv_pivot_table), just these metrics instead
    of MaxLoss/Allocation/MTM.

    Returns a list of
        {"algo", "users", "orders", "lots", "trade_value", "server_count",
         "types": [{"user_type", "users", "orders", "lots", "trade_value",
                    "server_count",
                    "servers": [{"server", "users", "orders", "lots",
                                 "trade_value"}, ...]}, ...]}
    one entry per algo, numeric algos first in numeric order then text,
    blank (unmatched) last; "Int" before "Pos+Int" within an algo, any
    other/blank type after those two, alphabetically."""
    buckets = {}  # algo -> type -> server -> leaf dict
    for r in rows:
        algo = r["algo"] or ""
        utype = r.get("user_type") or ""
        server = r["server"]
        leaf = (buckets.setdefault(algo, {}).setdefault(utype, {})
                .setdefault(server, {"user_ids": set(), "orders": 0,
                                     "lots": Decimal("0"), "trade_value": Decimal("0")}))
        if r["user_id"]:
            leaf["user_ids"].add(r["user_id"])
        leaf["orders"] += r["order_count"]
        leaf["lots"] += r["lots"]
        leaf["trade_value"] += r["trade_value"]

    out = []
    for algo in sorted(buckets, key=lambda a: (
            (2, "") if a == "" else (0, int(a)) if str(a).isdigit() else (1, str(a)))):
        types_map = buckets[algo]
        type_rows = []
        for utype in sorted(types_map, key=lambda t: (_TV_TYPE_ORDER.get(t, 2), t)):
            servers_map = types_map[utype]
            server_rows = [
                {"server": server, **{k: v for k, v in _tv_totals([leaf]).items()}}
                for server, leaf in sorted(servers_map.items())
            ]
            type_totals = _tv_totals(list(servers_map.values()))
            type_rows.append({"user_type": utype, **type_totals,
                              "server_count": len(server_rows), "servers": server_rows})
        algo_leaves = [leaf for t in types_map.values() for leaf in t.values()]
        algo_totals = _tv_totals(algo_leaves)
        algo_servers = {server for t in types_map.values() for server in t}
        out.append({"algo": algo, **algo_totals, "server_count": len(algo_servers),
                    "types": type_rows})
    return out


def build_report(orderbook_source, summary_source, orderbook_name=None, summary_name=None):
    """Full pipeline: read both inputs, dedup, aggregate. Returns report rows."""
    orders = read_orderbook(orderbook_source, orderbook_name)
    allocations = read_allocations(summary_source, summary_name) if summary_source is not None else {}
    return aggregate(dedup_orders(orders), allocations)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _default_files(pattern):
    return [p for p in sorted(SCRIPT_DIR.glob(pattern)) if p.suffix.lower() in TABLE_SUFFIXES]


def main(argv=None):
    parser = argparse.ArgumentParser(description="Generate the trade value report from orderbook + user MTM files.")
    parser.add_argument("inputs", nargs="*", type=Path,
                        help=f"orderbook CSV/Excel file(s); default: {ORDERBOOK_PATTERN} in the script folder")
    parser.add_argument("-s", "--summary", type=Path,
                        help=f"compiled user MTM summary (CSV/Excel) for the Allocation column; "
                             f"default: {SUMMARY_PATTERN} in the script folder")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUTPUT,
                        help=f"output path, .xlsx or .csv (default: {DEFAULT_OUTPUT.name})")
    parser.add_argument("-d", "--deviation", type=float, default=1.0,
                        help="outlier threshold in standard deviations of the algo's lot pct (default 1)")
    args = parser.parse_args(argv)

    if args.deviation <= 0:
        parser.error("--deviation must be greater than 0")
    std_multiplier = Decimal(str(args.deviation))

    inputs = args.inputs or _default_files(ORDERBOOK_PATTERN)
    if not inputs:
        parser.error(f"no orderbook files found ({ORDERBOOK_PATTERN})")
    missing = [p for p in inputs if not p.is_file()]
    if missing:
        parser.error("input file not found: " + ", ".join(str(p) for p in missing))

    summary = args.summary
    if summary is None:
        candidates = _default_files(SUMMARY_PATTERN)
        summary = candidates[0] if candidates else None
        if summary is None:
            print(f"WARNING: no summary file found ({SUMMARY_PATTERN}); Allocation column will be empty")
    elif not summary.is_file():
        parser.error(f"summary file not found: {summary}")

    orders = []
    for path in inputs:
        file_orders = read_orderbook(path)
        print(f"{path.name}: {len(file_orders)} completed NIFTY/BANKNIFTY/SENSEX orders")
        orders.extend(file_orders)

    allocations = {}
    if summary is not None:
        allocations = read_allocations(summary)
        print(f"{summary.name}: allocations for {len(allocations)} users")

    deduped = dedup_orders(orders)
    dropped = len(orders) - len(deduped)
    if dropped:
        print(f"dropped {dropped} duplicate orders")

    report_rows = aggregate(deduped, allocations, std_multiplier)
    strikes = strike_report(deduped, allocations)
    write_report(report_rows, args.output, std_multiplier, strikes)

    totals = report_totals(report_rows)
    matched = len({r["user_id"] for r in report_rows if r["allocation"] is not None})
    print(f"wrote {len(report_rows)} rows to {args.output}")
    print(f"allocation matched for {matched}/{totals['users']} users")
    print(f"totals: {totals['users']} users | lots {format_indian(totals['lots'])} "
          f"| trade value {format_indian(totals['trade_value'], places=2)}")
    print(f"strikes: {len(strikes['per_strike'])} distinct contracts")


if __name__ == "__main__":
    main()


def server_mismatches(orders, allocations):
    """{(user, order server, MTM server, algo): order count} where an order's
    server is not the server its account lives on.

    Small and worth seeing: these are the orders whose server is rewritten for
    display by order_summary. On 20-08-2026 there were 98 of 475,592, all one
    account family, and they are the reason a VS5 row can carry a non-A8 algo."""
    out = {}
    for row in orders:
        key = _user_key(row.user_id)
        entry = _pick_allocation(allocations, key, row.server)
        if entry is None:
            continue
        order_server = _server_key(row.server)
        if entry["server"] and order_server and entry["server"] != order_server:
            k = (key, order_server, entry["server"], entry["algo"])
            out[k] = out.get(k, 0) + 1
    return out


def drop_unmatched(orders, allocations):
    """(kept orders, {(user key, server): count}) — orders whose account is in
    neither the User MTM nor aliases.json are removed from every calculation.

    Call AFTER add_user_aliases, so an id that only resolves through an alias
    is kept. An unmatched id carries no algo, no allocation and no type, so it
    can only ever land in the "-" row; counting its orders in the totals while
    attributing them to nothing makes the report add up to more than it can
    explain. Dropping is the desk's stated rule.

    This CHANGES the headline totals, so the caller is expected to report what
    went — silently shrinking an order count is worse than the "-" row it
    replaces."""
    kept, dropped = [], {}
    for row in orders:
        key = _user_key(row.user_id)
        if _pick_allocation(allocations, key, row.server) is None:
            k = (key, _server_key(row.server))
            dropped[k] = dropped.get(k, 0) + 1
            continue
        kept.append(row)
    if dropped:
        logger.warning("dropped %d order(s) from %d account(s) absent from the "
                       "User MTM and aliases.json: %s", sum(dropped.values()),
                       len(dropped),
                       ", ".join(f"{u} on {s}" for u, s in sorted(dropped)[:6]))
    return kept, dropped
