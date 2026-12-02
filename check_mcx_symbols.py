"""Read-only diagnostic: can Fyers actually serve option-chain (expiry) and
history (volume) data for the MCX commodities we want to add — CRUDEOIL,
GOLD, GOLDM, NATURALGAS, SILVER, SILVERM?

WHY THIS EXISTS
----------------
marketdata.py's existing fetch (NIFTY/BANKNIFTY/SENSEX) works because each of
those has ONE static, non-expiring "underlying" symbol —
"NSE:NIFTY50-INDEX", "NSE:NIFTYBANK-INDEX", "BSE:SENSEX-INDEX" — that can be
handed to Fyers' /data/options-chain-v3 endpoint forever; Fyers resolves
every currently-listed expiry and strike off that one symbol.

Fyers' OWN symbol-format docs (fyers.in/api-docs/v3/api/appendix/
symbology-format/) do NOT list any such generic/non-expiring symbol for MCX
commodities — only dated contracts:
    Commodity Futures:  MCX:CRUDEOIL20OCTFUT, MCX:GOLD20DECFUT
    Commodity Options:  MCX:CRUDEOIL20OCT4000CE, MCX:GOLD20DEC40000PE
So before writing any MCX fetch code, this script empirically checks:
  1) does a BARE "MCX:<ROOT>" symbol work as an optionchain underlying
     anyway (undocumented but worth trying — some brokers accept it), and
  2) failing that, does the DOCUMENTED dated-contract form work, resolving
     the nearest few month codes ourselves since there is no "-FUT" wildcard
     to ask Fyers for "whichever one is current".
  3) for whichever symbol actually returns a chain, does a /history call on
     one of its real strike symbols return OHLC (so we know volume, not
     just expiries/strikes, is fetchable too).

Run this directly on the machine that already has fyers_credentials.json (or
wherever load_fyers_credentials() reads from) set up — it needs a live,
unexpired Fyers access token exactly like the existing "Fetch index volume
now" button does. Nothing here places any order or writes anywhere; every
call is a plain GET through the same _throttled() pacing marketdata.py's
own fetchers use, so it respects the same rate limits.

    python check_mcx_symbols.py

Read the printed report, then paste it back so the MCX fetch code (if any
of this works) can be built against whichever symbol form Fyers actually
accepted — guessing wrong here would mean writing fetch logic against a
symbol convention Fyers silently ignores or errors on.
"""

import sys
from datetime import date, timedelta

import marketdata

# The six MCX roots requested, exactly as named by the desk.
MCX_ROOTS = ["CRUDEOIL", "GOLD", "GOLDM", "NATURALGAS", "SILVER", "SILVERM"]

_MONTH_CODE = {1: "JAN", 2: "FEB", 3: "MAR", 4: "APR", 5: "MAY", 6: "JUN",
               7: "JUL", 8: "AUG", 9: "SEP", 10: "OCT", 11: "NOV", 12: "DEC"}


def _month_codes(months_ahead=3):
    """[(YY, MMM), ...] for today's month plus the next `months_ahead` — the
    nearest few monthly contract codes, since Fyers has no "give me whichever
    one is current" wildcard for a dated symbol."""
    today = date.today()
    out = []
    y, m = today.year, today.month
    for _ in range(months_ahead + 1):
        out.append((str(y % 100).zfill(2), _MONTH_CODE[m]))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return out


def _try_optionchain(client, symbol):
    """(ok, summary) — one paced optionchain call, strikecount=1 (cheapest
    possible probe: we only need to know whether Fyers recognises the
    symbol and returns expiry/strike data, not the full chain yet)."""
    resp = marketdata._throttled(
        client.optionchain, {"symbol": symbol, "strikecount": 1, "timestamp": ""})
    if resp.get("s") == "error":
        return False, f"error (code {resp.get('code')}): {resp.get('message')}"
    expiries = (resp.get("data") or {}).get("expiryData") or []
    chain = (resp.get("data") or {}).get("optionsChain") or []
    if not expiries and not chain:
        return False, f"no error, but empty response: {resp}"
    expiry_dates = [e.get("date") for e in expiries][:5]
    sample_symbols = [row.get("symbol") for row in chain
                      if row.get("strike_price", -1) != -1][:3]
    return True, (f"expiries={expiry_dates or '(none listed)'} "
                 f"sample strike symbols={sample_symbols or '(none in this probe)'}")


def _try_history(client, symbol, day):
    resp = marketdata._throttled(
        client.history, {"symbol": symbol, "resolution": "1", "date_format": "1",
                         "range_from": day.isoformat(), "range_to": day.isoformat(),
                         "cont_flag": "1"})
    if resp.get("s") == "error":
        return False, f"error (code {resp.get('code')}): {resp.get('message')}"
    candles = resp.get("candles") or []
    return bool(candles), f"{len(candles)} candle(s) for {day:%d-%b-%Y}"


def main():
    creds = marketdata.load_fyers_credentials()
    if not creds:
        print("No usable Fyers credentials found (fyers_credentials.json "
              "missing/expired) — run `python fyers_auth.py` first, then "
              "re-run this script.")
        sys.exit(1)
    try:
        from fyers_apiv3 import fyersModel
    except ImportError:
        print("fyers-apiv3 is not installed (`pip install fyers-apiv3`).")
        sys.exit(1)
    client = fyersModel.FyersModel(client_id=creds["client_id"],
                                   token=creds["access_token"], is_async=False)

    months = _month_codes()
    print(f"Testing month codes (nearest {len(months)}): "
          + ", ".join(f"{yy}{mmm}" for yy, mmm in months))
    print("=" * 70)

    for root in MCX_ROOTS:
        print(f"\n--- {root} ---")
        found_working_symbol = None

        bare = f"MCX:{root}"
        ok, summary = _try_optionchain(client, bare)
        print(f"  [bare]      {bare:<28} -> {'OK' if ok else 'FAIL'}: {summary}")
        if ok:
            found_working_symbol = bare

        if not found_working_symbol:
            for yy, mmm in months:
                fut = f"MCX:{root}{yy}{mmm}FUT"
                ok, summary = _try_optionchain(client, fut)
                print(f"  [dated FUT] {fut:<28} -> {'OK' if ok else 'FAIL'}: {summary}")
                if ok:
                    found_working_symbol = fut
                    break

        if not found_working_symbol:
            print(f"  >> {root}: NO working optionchain underlying found in "
                  "this probe. Check the symbol root is right (some brokers "
                  "use slightly different names for the mini contracts) or "
                  "widen `months_ahead` in _month_codes().")
            continue

        # Volume check: use the resolved underlying itself for /history —
        # if it's a dated FUT symbol this already IS a tradable instrument;
        # if "bare" worked, fall back to a strike symbol from that same
        # probe response for the history check instead.
        hist_symbol = found_working_symbol
        if hist_symbol == bare:
            resp = marketdata._throttled(
                client.optionchain, {"symbol": bare, "strikecount": 1, "timestamp": ""})
            chain = (resp.get("data") or {}).get("optionsChain") or []
            strikes = [r.get("symbol") for r in chain if r.get("strike_price", -1) != -1]
            hist_symbol = strikes[0] if strikes else None

        if not hist_symbol:
            print(f"  >> {root}: optionchain worked but no usable symbol to "
                  "test /history against — skipping volume check.")
            continue

        yesterday = date.today() - timedelta(days=1)
        ok, summary = _try_history(client, hist_symbol, yesterday)
        print(f"  [history]   {hist_symbol:<28} -> {'OK' if ok else 'FAIL'}: {summary}")

    print("\n" + "=" * 70)
    print("Paste this whole output back — it decides which symbol form (if "
          "any) the MCX fetch code should be built against.")


if __name__ == "__main__":
    main()
