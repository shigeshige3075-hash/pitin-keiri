"""DBを初期化してマスタの初期データを投入する。

  python init_db.py            # DBが既にある場合はテーブル定義のみ追補
  python init_db.py --reset    # DBを削除して作り直す（データは全消去）
"""
import argparse
import sqlite3
from pathlib import Path

DB_PATH = Path(__file__).parent / "keiri.db"

SCHEMA = """
CREATE TABLE IF NOT EXISTS stores (
    id          INTEGER PRIMARY KEY,
    name        TEXT    NOT NULL UNIQUE,
    sort_order  INTEGER NOT NULL DEFAULT 0,
    active      INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS categories (
    id          INTEGER PRIMARY KEY,
    name        TEXT    NOT NULL UNIQUE,
    sort_order  INTEGER NOT NULL DEFAULT 0,
    active      INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS products (
    id          INTEGER PRIMARY KEY,
    name        TEXT    NOT NULL UNIQUE,
    unit_price  INTEGER NOT NULL DEFAULT 0,
    sort_order  INTEGER NOT NULL DEFAULT 0,
    active      INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS expenses (
    id              INTEGER PRIMARY KEY,
    date            TEXT    NOT NULL,
    store_id        INTEGER NOT NULL REFERENCES stores(id),
    category_id     INTEGER NOT NULL REFERENCES categories(id),
    payee           TEXT    NOT NULL DEFAULT '',
    item            TEXT    NOT NULL DEFAULT '',
    person          TEXT    NOT NULL DEFAULT '',
    amount          INTEGER NOT NULL,
    payment_method  TEXT    NOT NULL DEFAULT '',
    note            TEXT    NOT NULL DEFAULT '',
    pdf_path        TEXT    NOT NULL DEFAULT '',
    created_at      TEXT    NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS sales (
    id              INTEGER PRIMARY KEY,
    date            TEXT    NOT NULL,
    store_id        INTEGER NOT NULL REFERENCES stores(id),
    product_id      INTEGER          REFERENCES products(id),
    product_name    TEXT    NOT NULL DEFAULT '',
    quantity        INTEGER NOT NULL DEFAULT 1,
    unit_price      INTEGER NOT NULL DEFAULT 0,
    amount          INTEGER NOT NULL,
    payment_method  TEXT    NOT NULL DEFAULT '',
    customer        TEXT    NOT NULL DEFAULT '',
    note            TEXT    NOT NULL DEFAULT '',
    created_at      TEXT    NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS inventory (
    id                  INTEGER PRIMARY KEY,
    acquired_date       TEXT    NOT NULL,
    store_id            INTEGER NOT NULL REFERENCES stores(id),
    name                TEXT    NOT NULL,
    quantity            INTEGER NOT NULL DEFAULT 1,
    unit_cost           INTEGER NOT NULL DEFAULT 0,
    total_cost          INTEGER NOT NULL DEFAULT 0,
    useful_life_years   INTEGER NOT NULL DEFAULT 0,
    status              TEXT    NOT NULL DEFAULT '使用中',
    location            TEXT    NOT NULL DEFAULT '',
    note                TEXT    NOT NULL DEFAULT '',
    created_at          TEXT    NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_expenses_date     ON expenses(date);
CREATE INDEX IF NOT EXISTS idx_expenses_store    ON expenses(store_id);
CREATE INDEX IF NOT EXISTS idx_expenses_category ON expenses(category_id);
CREATE INDEX IF NOT EXISTS idx_sales_date        ON sales(date);
CREATE INDEX IF NOT EXISTS idx_sales_store       ON sales(store_id);
CREATE INDEX IF NOT EXISTS idx_inventory_store   ON inventory(store_id);
"""

STORES = [
    ("大久保", 10),
    ("加古川", 20),
    ("西神南", 30),
    ("本社",   90),
    ("共通",   99),
]

CATEGORIES = [
    ("水道光熱費",         10),
    ("家賃",               20),
    ("通信費",             30),
    ("給与・賞与",         40),
    ("社会保険料",         50),
    ("市民税（特別徴収）", 60),
    ("税金",               70),
    ("物販仕入",           80),
    ("消耗品費",           90),
    ("広告宣伝費",        100),
    ("修繕費",            110),
    ("接待交際費",        120),
    ("旅費交通費",        130),
    ("外注費",            140),
    ("会議費",            150),
    ("研修費",            160),
    ("保険料",            170),
    ("リース料",          180),
    ("支払手数料",        190),
    ("雑費",              900),
]


def init(reset: bool = False) -> None:
    if reset and DB_PATH.exists():
        DB_PATH.unlink()
        print(f"removed: {DB_PATH}")

    is_new = not DB_PATH.exists()
    con = sqlite3.connect(DB_PATH)
    try:
        con.executescript(SCHEMA)
        if is_new:
            con.executemany("INSERT INTO stores(name, sort_order) VALUES (?, ?)", STORES)
            con.executemany("INSERT INTO categories(name, sort_order) VALUES (?, ?)", CATEGORIES)
            con.commit()
            print(f"seeded: {len(STORES)} stores, {len(CATEGORIES)} categories")
        print(f"ready: {DB_PATH}")
    finally:
        con.close()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--reset", action="store_true")
    args = ap.parse_args()
    init(reset=args.reset)
