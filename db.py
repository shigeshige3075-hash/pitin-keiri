"""SQLite接続と共通ヘルパー。"""
import sqlite3
from contextlib import contextmanager
from pathlib import Path
from typing import Optional

DB_PATH = Path(__file__).parent / "keiri.db"


@contextmanager
def connect():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def get_id(con, table: str, name: str) -> Optional[int]:
    row = con.execute(f"SELECT id FROM {table} WHERE name = ?", (name,)).fetchone()
    return row["id"] if row else None


def require_id(con, table: str, name: str) -> int:
    rid = get_id(con, table, name)
    if rid is None:
        valid = [r["name"] for r in con.execute(f"SELECT name FROM {table} ORDER BY sort_order")]
        raise ValueError(f"{table} に '{name}' が見つかりません。候補: {valid}")
    return rid


def list_stores(con, include_inactive: bool = False):
    where = "" if include_inactive else "WHERE active = 1"
    return list(con.execute(f"SELECT * FROM stores {where} ORDER BY sort_order, id"))


def list_categories(con, include_inactive: bool = False):
    where = "" if include_inactive else "WHERE active = 1"
    return list(con.execute(f"SELECT * FROM categories {where} ORDER BY sort_order, id"))


def list_products(con, include_inactive: bool = False):
    where = "" if include_inactive else "WHERE active = 1"
    return list(con.execute(f"SELECT * FROM products {where} ORDER BY sort_order, id"))
