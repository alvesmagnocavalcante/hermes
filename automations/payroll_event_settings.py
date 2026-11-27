"""Store the payroll event exclusions configured in HERMES."""

import os
import re
import sqlite3
from contextlib import closing
from pathlib import Path

_CREATE_TABLE = "CREATE TABLE IF NOT EXISTS excluded_events (code TEXT PRIMARY KEY)"


def _database_path() -> Path:
    directory = Path(os.environ.get("HERMES_DATA_DIR") or Path.home() / ".hermes")
    return directory / "payroll_events.sqlite3"


def configured_exclusions() -> frozenset[str]:
    path = _database_path()
    if not path.exists():
        return frozenset()
    with closing(sqlite3.connect(path)) as connection:
        connection.execute(_CREATE_TABLE)
        return frozenset(
            code for (code,) in connection.execute("SELECT code FROM excluded_events")
        )


def set_event_exclusion(raw_code: str, excluded: bool) -> bool:
    code = raw_code.strip()
    if not re.fullmatch(r"[0-9]{1,12}", code) or int(code) == 0:
        raise ValueError("Informe um código de evento válido, usando apenas números.")
    code = str(int(code))
    path = _database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(path)) as connection, connection:
        connection.execute(_CREATE_TABLE)
        if excluded:
            cursor = connection.execute(
                "INSERT OR IGNORE INTO excluded_events(code) VALUES (?)", (code,)
            )
        else:
            cursor = connection.execute(
                "DELETE FROM excluded_events WHERE code = ?", (code,)
            )
        return cursor.rowcount > 0
