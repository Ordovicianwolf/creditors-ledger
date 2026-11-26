"""SQLite helper: one connection, foreign keys on, numbered migrations."""
import sqlite3
from pathlib import Path


def connect(path: Path) -> sqlite3.Connection:
    con = sqlite3.connect(path)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.execute("PRAGMA journal_mode = WAL")
    return con


def migrate(con: sqlite3.Connection, migrations: list[str]) -> None:
    """migrations[i] is SQL for schema version i+1. Only new ones run. Never edit old entries; append."""
    have = con.execute("PRAGMA user_version").fetchone()[0]
    for i, sql in enumerate(migrations[have:], start=have + 1):
        with con:
            con.executescript(sql)
            con.execute(f"PRAGMA user_version = {i}")
