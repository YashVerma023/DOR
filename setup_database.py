"""Run ONCE to create the `dor` MySQL database and its base tables.

    python setup_database.py

Safe to re-run: every statement is IF NOT EXISTS, so running it again after
the database already exists just confirms the tables are there and changes
nothing. Running this does NOT add a column to a table that already exists
with an older shape — that needs its own one-off migrate_*.py script (see
migrate_add_sl_hit.py for the pattern).

Tables, one per input sheet this project already uploads/produces daily:

    all_user          — All User Details ("Main" tab) — the account master
    orderbook         — the F&O orderbook, every order (COMPLETE and failed)
    user_mtm          — the Compiled User MTM, raw sheet columns
    multileg_orders   — the MLOB (Multileg Orders Book)
    index_vol         — per-minute option-chain volume, from volume_fetcher.py
    index_premium     — per-minute ATM premium, from premium_fetcher.py
    report_dte        — one row per date: which DTE scope (0DTE/1DTE/4DTE)
                        that date's DOR was actually run with

`index_vol` and `index_premium` each get an `index_name` column (NIFTY /
SENSEX / BANKNIFTY) because the source data arrives as one SHEET per index
(nifty/sensex/banknifty) — flattened into one table, a row needs to say
which index it is rather than relying on which sheet it came from. Every
table gets a `date` column since the whole point of this database is
holding many days' worth of what used to be one day's upload at a time.

This script only creates STRUCTURE. Writing a day's actual data into these
tables, and the overwrite-by-date behaviour for a re-run, is a separate
script (not yet built) — this is just the one-time "create the database"
step, per your request.
"""

from __future__ import annotations

import logging
import sys

from sqlalchemy import text
from sqlalchemy.exc import SQLAlchemyError

import db_config

logging.basicConfig(level=logging.INFO,
                     format="%(asctime)s %(levelname)-7s %(message)s")
logger = logging.getLogger("dor.setup_database")

CREATE_DATABASE_SQL = (
    f"CREATE DATABASE IF NOT EXISTS {db_config.DOR_DATABASE} "
    "CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
)

# Column names avoid MySQL reserved words throughout (e.g. `index` ->
# index_name, `time` -> trade_minute, `transaction` -> transaction_side,
# `month`/`day` -> month_label/day_label) so no identifier needs backticks.
TABLE_DDL: dict[str, str] = {
    # All User Details ("Main" tab) — ALL_USER_COLS in summary.py, plus date.
    "all_user": """
        CREATE TABLE IF NOT EXISTS all_user (
            id            BIGINT AUTO_INCREMENT PRIMARY KEY,
            date          DATE NOT NULL,
            user_id       VARCHAR(64)  NOT NULL,
            server        VARCHAR(32),
            algo          VARCHAR(16),
            max_loss      DECIMAL(18,2),
            running_type  VARCHAR(16),
            running_days  VARCHAR(16),
            UNIQUE KEY uq_all_user_date_user (date, user_id),
            INDEX idx_all_user_date (date),
            INDEX idx_all_user_user (user_id)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # The F&O orderbook — one row per order, matching the `Order` tuple
    # read_orderbook() in tradevalue.py already parses (both COMPLETE and
    # failed/rejected, so the Orders summary can still be rebuilt later).
    # No UNIQUE key: row_id is only a per-file line number, not a stable
    # identifier across re-uploads — de-duplication on a re-run is handled
    # by overwrite-by-date (DELETE WHERE date=X before inserting), not a
    # DB constraint here.
    "orderbook": """
        CREATE TABLE IF NOT EXISTS orderbook (
            id              BIGINT AUTO_INCREMENT PRIMARY KEY,
            date            DATE NOT NULL,
            row_id          BIGINT,
            server          VARCHAR(32),
            user_id         VARCHAR(64),
            segment         VARCHAR(16),
            symbol          VARCHAR(64),
            qty             DECIMAL(18,2),
            avg_price       DECIMAL(18,4),
            order_id        VARCHAR(64),
            exch_order_id   VARCHAR(64),
            category        VARCHAR(16),
            status          VARCHAR(32),
            trade_minute    VARCHAR(8),
            order_time      VARCHAR(32),
            exchange_time   VARCHAR(32),
            tag             VARCHAR(64),
            status_message  VARCHAR(255),
            INDEX idx_orderbook_date (date),
            INDEX idx_orderbook_user (user_id),
            INDEX idx_orderbook_segment (segment)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # Compiled User MTM — raw sheet columns (per the firm's documented
    # Compiled_User_MTM layout), plus date. `index_name` is the sheet's own
    # "INDEX" column (e.g. "NIFTY 1DTE"), not a per-row addition.
    "user_mtm": """
        CREATE TABLE IF NOT EXISTS user_mtm (
            id                BIGINT AUTO_INCREMENT PRIMARY KEY,
            date              DATE NOT NULL,
            sno               BIGINT,
            enabled           VARCHAR(16),
            user_id           VARCHAR(64),
            alias             VARCHAR(128),
            logged_in         VARCHAR(16),
            sqoff_done        VARCHAR(16),
            broker            VARCHAR(64),
            qty_multiplier    DECIMAL(10,2),
            realized_pnl      DECIMAL(18,2),
            allocation        DECIMAL(18,2),
            max_loss          DECIMAL(18,2),
            available_margin  DECIMAL(18,2),
            total_orders      INT,
            total_lots        DECIMAL(18,2),
            server            VARCHAR(32),
            algo              VARCHAR(16),
            remark            VARCHAR(255),
            operator          VARCHAR(64),
            expiry            VARCHAR(32),
            month_label       VARCHAR(16),
            day_label         VARCHAR(16),
            sqoff_time        VARCHAR(32),
            index_name        VARCHAR(32),
            category          VARCHAR(64),
            subcategory       VARCHAR(64),
            pnl               DECIMAL(18,2),
            sl_hit            TINYINT(1),
            UNIQUE KEY uq_user_mtm_date_user (date, user_id),
            INDEX idx_user_mtm_date (date),
            INDEX idx_user_mtm_user (user_id)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # MLOB — MLOB_COLS + the key-only columns (Date/Order ID/Symbol) kept
    # this time instead of being dropped, since they're real data once
    # persisted. Unique key mirrors MLOB_KEY_COLS in portfolio.py exactly
    # (already proven collision-free there: 68,228 distinct keys over
    # 68,228 rows on a real file).
    "multileg_orders": """
        CREATE TABLE IF NOT EXISTS multileg_orders (
            id                BIGINT AUTO_INCREMENT PRIMARY KEY,
            date              DATE NOT NULL,
            user_id           VARCHAR(64),
            order_id          VARCHAR(64),
            symbol            VARCHAR(64),
            portfolio_name    VARCHAR(128),
            transaction_side  VARCHAR(16),
            avg_price         DECIMAL(18,4),
            filled_quantity   DECIMAL(18,2),
            status            VARCHAR(32),
            server            VARCHAR(32),
            UNIQUE KEY uq_mlo_key (date, order_id, symbol, portfolio_name, user_id),
            INDEX idx_mlo_date (date),
            INDEX idx_mlo_user (user_id),
            INDEX idx_mlo_portfolio (portfolio_name)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # Index option volume — volume_fetcher.py writes one sheet per index
    # (nifty/sensex/banknifty), each `time | volume`. Flattened to one
    # table: index_name says which sheet a row came from, date which day.
    "index_vol": """
        CREATE TABLE IF NOT EXISTS index_vol (
            id            BIGINT AUTO_INCREMENT PRIMARY KEY,
            date          DATE NOT NULL,
            index_name    VARCHAR(16) NOT NULL,
            trade_minute  VARCHAR(8)  NOT NULL,
            volume        DECIMAL(18,2),
            UNIQUE KEY uq_index_vol (date, index_name, trade_minute),
            INDEX idx_index_vol_date (date),
            INDEX idx_index_vol_index (index_name)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # ATM premium — premium_fetcher.py, same one-sheet-per-index shape as
    # index_vol above, same treatment.
    "index_premium": """
        CREATE TABLE IF NOT EXISTS index_premium (
            id            BIGINT AUTO_INCREMENT PRIMARY KEY,
            date          DATE NOT NULL,
            index_name    VARCHAR(16) NOT NULL,
            trade_minute  VARCHAR(8)  NOT NULL,
            premium       DECIMAL(18,2),
            UNIQUE KEY uq_index_premium (date, index_name, trade_minute),
            INDEX idx_index_premium_date (date),
            INDEX idx_index_premium_index (index_name)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
    # Which DTE scope (0DTE/1DTE/4DTE) that date's DOR was actually run
    # with — one row per date, not duplicated across every account row the
    # way it would be on all_user/user_mtm. Live Process saves write the
    # sidebar's own selection directly; backfill_upload.py reads it back
    # out of the DOR_<dte>_<date>.html/.xlsx output filename already
    # sitting in the day-folder, when present.
    "report_dte": """
        CREATE TABLE IF NOT EXISTS report_dte (
            date  DATE PRIMARY KEY,
            dte   VARCHAR(8)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """,
}


def create_database() -> None:
    """CREATE DATABASE IF NOT EXISTS — connects with no default schema,
    since `dor` itself may not exist yet on a first run."""
    engine = db_config.get_server_engine()
    with engine.begin() as conn:
        conn.execute(text(CREATE_DATABASE_SQL))
    logger.info("database %r ready", db_config.DOR_DATABASE)


def create_tables() -> None:
    """CREATE TABLE IF NOT EXISTS for every table in TABLE_DDL, inside the
    `dor` schema. Each table is its own statement/transaction, so one bad
    DDL string fails loudly on its own table rather than silently skipping
    the rest."""
    engine = db_config.get_engine()
    for name, ddl in TABLE_DDL.items():
        with engine.begin() as conn:
            conn.execute(text(ddl))
        logger.info("table %r ready", name)


def main() -> int:
    try:
        create_database()
        create_tables()
    except SQLAlchemyError as exc:
        logger.error("database setup failed: %s", exc)
        return 1
    except FileNotFoundError as exc:
        logger.error(str(exc))
        return 2
    logger.info("setup complete — database %r with %d tables: %s",
                db_config.DOR_DATABASE, len(TABLE_DDL), ", ".join(TABLE_DDL))
    return 0


if __name__ == "__main__":
    sys.exit(main())
