"""Manage monthly payroll event settings in HERMES."""

import os
import re
import sqlite3
from contextlib import closing, contextmanager
from pathlib import Path

_CREATE_TABLE = "CREATE TABLE IF NOT EXISTS excluded_events (code TEXT PRIMARY KEY)"
_CREATE_MAPPINGS = """
CREATE TABLE IF NOT EXISTS monthly_event_accounts (
    code TEXT PRIMARY KEY, debit TEXT NOT NULL, credit TEXT NOT NULL
)
"""
REQUIRED_MONTHLY_EVENT_ACCOUNTS = {"4009": ("201010101", "201010602")}
_ACCOUNT = r"[0-9]+(?:\.[0-9]+)*"
_LABELED_MAPPING = re.compile(
    rf"(?:evento\s+)?([0-9]+)\s*[-:]?\s*"
    rf"(?:d[eé]bito|d)\s*(?:da conta\s*)?[-:]?\s*({_ACCOUNT})\s*"
    rf"(?:e\s+)?[;,/-]?\s*(?:cr[eé]dito|c)\s*(?:da conta\s*)?[-:]?\s*({_ACCOUNT})",
    re.IGNORECASE,
)
_COLUMN_MAPPING = re.compile(rf"([0-9]+)[\s;,]+({_ACCOUNT})[\s;,]+({_ACCOUNT})")


def _database_path() -> Path:
    directory = Path(os.environ.get("HERMES_DATA_DIR") or Path.home() / ".hermes")
    return directory / "payroll_events.sqlite3"


@contextmanager
def _settings_connection(path: Path):
    with closing(sqlite3.connect(path)) as connection, connection:
        connection.execute(_CREATE_TABLE)
        connection.execute(_CREATE_MAPPINGS)
        yield connection


def configured_event_settings() -> tuple[frozenset[str], dict[str, tuple[str, str]]]:
    path = _database_path()
    if not path.exists():
        return frozenset(), {}
    with _settings_connection(path) as connection:
        connection.execute("BEGIN")
        mappings = {
            code: (debit, credit)
            for code, debit, credit in connection.execute(
                "SELECT code, debit, credit FROM monthly_event_accounts"
            )
        }
        exclusions = frozenset(
            code for (code,) in connection.execute("SELECT code FROM excluded_events")
        )
    return exclusions.difference(REQUIRED_MONTHLY_EVENT_ACCOUNTS, mappings), mappings


def configured_exclusions() -> frozenset[str]:
    return configured_event_settings()[0]


def _event_code(raw_code: str) -> str:
    code = raw_code.strip()
    if not re.fullmatch(r"[0-9]{1,12}", code) or int(code) == 0:
        raise ValueError("Informe um código de evento válido, usando apenas números.")
    return str(int(code))


def set_event_exclusion(raw_code: str, excluded: bool) -> bool:
    code = _event_code(raw_code)
    if excluded and code in REQUIRED_MONTHLY_EVENT_ACCOUNTS:
        raise ValueError(f"O evento {code} tem lançamento contábil obrigatório.")
    path = _database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with _settings_connection(path) as connection:
        if excluded:
            connection.execute("BEGIN IMMEDIATE")
            if connection.execute(
                "SELECT 1 FROM monthly_event_accounts WHERE code = ?", (code,)
            ).fetchone():
                raise ValueError(f"Remova a parametrização do evento {code} antes de desconsiderá-lo.")
            cursor = connection.execute(
                "INSERT OR IGNORE INTO excluded_events(code) VALUES (?)", (code,)
            )
        else:
            cursor = connection.execute(
                "DELETE FROM excluded_events WHERE code = ?", (code,)
            )
        return cursor.rowcount > 0


def save_event_mapping(text: str) -> str:
    value = text.strip()
    if len(value) > 200:
        raise ValueError("Cole a parametrização de um evento por vez.")
    match = _LABELED_MAPPING.fullmatch(value) or _COLUMN_MAPPING.fullmatch(value)
    if not match:
        raise ValueError("Cole o código, o débito e o crédito de um evento.")
    code, debit, credit = match.groups()
    code = _event_code(code)
    debit, credit = debit.replace(".", ""), credit.replace(".", "")
    if any(len(account) > 20 or not account.strip("0") for account in (debit, credit)):
        raise ValueError("Informe contas contábeis válidas para o débito e o crédito.")

    path = _database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with _settings_connection(path) as connection:
        connection.execute(
            """INSERT INTO monthly_event_accounts(code, debit, credit) VALUES (?, ?, ?)
               ON CONFLICT(code) DO UPDATE SET debit = excluded.debit, credit = excluded.credit""",
            (code, debit, credit),
        )
        connection.execute("DELETE FROM excluded_events WHERE code = ?", (code,))
    return code


def remove_event_mapping(raw_code: str) -> None:
    code = _event_code(raw_code)
    path = _database_path()
    if path.exists():
        with _settings_connection(path) as connection:
            connection.execute("DELETE FROM monthly_event_accounts WHERE code = ?", (code,))
