"""MySQL connection config for the DOR/MOR/WOR database.

Credentials never live in code. They come from `db_credentials.json`
(gitignored — see `db_credentials.example.json` for the shape), checked at
the project root first, then beside this file. Copy the example, fill in
your real host/user/password, save it as `db_credentials.json`, and nothing
in that file is ever committed.

The database NAME ("dor") is not a secret, so it is a constant here rather
than something every credentials file has to repeat — `get_server_engine()`
connects to the MySQL server with no default schema (for CREATE DATABASE,
run once by `setup_database.py`), and `get_engine()` connects straight to
the `dor` schema, which is what every other script should use.
"""

from __future__ import annotations

import json
import logging
import os
from functools import lru_cache
from typing import TypedDict

from sqlalchemy import Engine, create_engine

logger = logging.getLogger("dor.db_config")

DOR_DATABASE = "dor"

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_CREDENTIALS_CANDIDATES = (
    os.path.join(_SCRIPT_DIR, "db_credentials.json"),
    os.path.join(os.getcwd(), "db_credentials.json"),
)


class DbCredentials(TypedDict):
    host: str
    port: int
    user: str
    password: str


def _credentials_path() -> str:
    for path in _CREDENTIALS_CANDIDATES:
        if os.path.exists(path):
            return path
    raise FileNotFoundError(
        "No db_credentials.json found (checked: "
        + ", ".join(_CREDENTIALS_CANDIDATES)
        + "). Copy db_credentials.example.json to db_credentials.json next "
          "to this file and fill in your real MySQL host/user/password — "
          "it is gitignored, so it never gets committed."
    )


def load_db_credentials() -> DbCredentials:
    """Read and validate db_credentials.json. Raises with a clear, specific
    message on anything wrong — a missing file, bad JSON, or a missing
    field — rather than letting a cryptic connection error surface later."""
    path = _credentials_path()
    try:
        with open(path, encoding="utf-8") as fh:
            raw = json.load(fh)
    except (OSError, ValueError) as exc:
        raise ValueError(f"{path} could not be read as JSON: {exc}") from exc

    missing = [k for k in ("host", "port", "user", "password") if k not in raw]
    if missing:
        raise ValueError(
            f"{path} is missing required field(s): {', '.join(missing)}. "
            "See db_credentials.example.json for the expected shape."
        )
    if not str(raw["user"]).strip():
        raise ValueError(
            f"{path} has an empty \"user\" — fill in your real MySQL "
            "credentials before running this."
        )
    return {
        "host": str(raw["host"]),
        "port": int(raw["port"]),
        "user": str(raw["user"]),
        "password": str(raw["password"]),
    }


def _url(creds: DbCredentials, database: str | None) -> str:
    # password is NOT logged or included in any exception text anywhere in
    # this module — only ever handed straight to SQLAlchemy
    from urllib.parse import quote_plus

    user = quote_plus(creds["user"])
    password = quote_plus(creds["password"])
    db_part = f"/{database}" if database else "/"
    return (f"mysql+pymysql://{user}:{password}@{creds['host']}:"
            f"{creds['port']}{db_part}?charset=utf8mb4")


@lru_cache(maxsize=2)
def get_server_engine() -> Engine:
    """Engine connected to the MySQL SERVER with no default schema selected.

    Only needed for `CREATE DATABASE` itself (see setup_database.py) — every
    other script wants get_engine() below, which is already inside `dor`."""
    creds = load_db_credentials()
    logger.info("connecting to MySQL server %s:%s (no default schema)",
                creds["host"], creds["port"])
    return create_engine(_url(creds, None), pool_pre_ping=True, future=True)


@lru_cache(maxsize=2)
def get_engine() -> Engine:
    """Engine connected straight to the `dor` schema. Use this one for every
    normal read/write — pool_pre_ping avoids handing out a connection MySQL
    has since dropped (the common cause of a mystifying "server has gone
    away" after the app has sat idle)."""
    creds = load_db_credentials()
    logger.info("connecting to MySQL %s:%s/%s",
                creds["host"], creds["port"], DOR_DATABASE)
    return create_engine(_url(creds, DOR_DATABASE), pool_pre_ping=True,
                         pool_recycle=3600, future=True)
