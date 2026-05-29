"""CSV取込ロジック。

  - 支出CSV   : EXPENSE_FIELDS 列
  - 売上CSV   : SALES_FIELDS 列
  - 銀行CSV   : BANK_FIELDS 列（摘要→区分の自動推定あり）
"""
import csv
import io
import re

EXPENSE_FIELDS = ["date", "store", "category", "payee", "item",
                  "person", "amount", "payment_method", "note", "pdf_path"]

SALES_FIELDS = ["date", "store", "product_name", "quantity", "unit_price",
                "amount", "payment_method", "customer", "note"]

BANK_FIELDS = ["date", "withdrawal", "deposit", "payee", "memo", "payment_method"]

# 摘要キーワード → 区分 のヒューリスティック
BANK_CATEGORY_RULES = [
    (r"電気|関西電力|TEPCO|九州電力|中部電力|東京電力|中国電力|デンキ|デンリヨク", "水道光熱費"),
    (r"ガス|オオサカガス|トウキヨウガス", "水道光熱費"),
    (r"水道|スイドウ", "水道光熱費"),
    (r"NTT|ドコモ|DOCOMO|ソフトバンク|SOFTBANK|AU|KDDI|楽天モバイル|RAKUTEN MOBILE", "通信費"),
    (r"家賃|チンタイ|賃貸|チンリヨウ", "家賃"),
    (r"アマゾン|AMAZON|アスクル|ASKUL|ヨドバシ|モノタロウ", "消耗品費"),
    (r"市民税|住民税|シミンゼイ", "市民税（特別徴収）"),
    (r"自動車税|固定資産税|消費税|法人税|印紙税|事業税", "税金"),
    (r"健康保険|厚生年金|協会けんぽ|ケンコウホケン|コウセイネンキン|労働保険|労災", "社会保険料"),
    (r"給与|給料|キユウヨ|賞与|ボーナス", "給与・賞与"),
    (r"リース|LEASE|オリックス", "リース料"),
    (r"保険|セイメイホケン|ソンガイホケン", "保険料"),
    (r"手数料|テスウリヨウ|FEE", "支払手数料"),
    (r"FACEBOOK|META|GOOGLE|ヤフー|YAHOO|広告|コウコク", "広告宣伝費"),
]


def sniff_csv(raw: bytes) -> tuple[list[dict], list[str]]:
    """生バイトからCSVを読み、(辞書リスト, 警告リスト) を返す。文字コードはutf-8-sig→cp932順で試す。"""
    errors: list[str] = []
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("文字コードを判定できません (utf-8/cp932 を試行)")

    reader = csv.DictReader(io.StringIO(text))
    if not reader.fieldnames:
        return [], ["ヘッダ行が見つかりません"]
    rows = [{k.strip(): (v or "").strip() for k, v in r.items() if k} for r in reader]
    rows = [r for r in rows if any(r.values())]
    return rows, errors


def _parse_int(v) -> int:
    if v is None:
        return 0
    s = re.sub(r"[,\s¥円]", "", str(v))
    if not s or s == "-":
        return 0
    try:
        return int(float(s))
    except ValueError:
        return 0


def _normalize_date(s: str) -> str:
    s = s.strip()
    if not s:
        return ""
    s = s.replace("/", "-").replace(".", "-")
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return s


def import_expense_rows(con, rows: list[dict]) -> tuple[int, list[str]]:
    errs: list[str] = []
    n = 0
    for i, r in enumerate(rows, 2):
        try:
            date = _normalize_date(r.get("date", ""))
            amount = _parse_int(r.get("amount"))
            if not date or amount <= 0:
                errs.append(f"{i}行目: date/amount不正")
                continue
            store_row = con.execute("SELECT id FROM stores WHERE name=?", (r.get("store", ""),)).fetchone()
            cat_row = con.execute("SELECT id FROM categories WHERE name=?", (r.get("category", ""),)).fetchone()
            if not store_row:
                errs.append(f"{i}行目: 店舗 '{r.get('store')}' が未登録")
                continue
            if not cat_row:
                errs.append(f"{i}行目: 区分 '{r.get('category')}' が未登録")
                continue
            con.execute(
                """INSERT INTO expenses
                   (date, store_id, category_id, payee, item, person, amount,
                    payment_method, note, pdf_path)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (date, store_row["id"], cat_row["id"],
                 r.get("payee", ""), r.get("item", ""), r.get("person", ""),
                 amount, r.get("payment_method", ""), r.get("note", ""),
                 r.get("pdf_path", "")),
            )
            n += 1
        except Exception as ex:
            errs.append(f"{i}行目: {ex}")
    return n, errs


def import_sales_rows(con, rows: list[dict]) -> tuple[int, list[str]]:
    errs: list[str] = []
    n = 0
    for i, r in enumerate(rows, 2):
        try:
            date = _normalize_date(r.get("date", ""))
            if not date:
                errs.append(f"{i}行目: date不正")
                continue
            store_row = con.execute("SELECT id FROM stores WHERE name=?", (r.get("store", ""),)).fetchone()
            if not store_row:
                errs.append(f"{i}行目: 店舗 '{r.get('store')}' が未登録")
                continue
            qty = max(1, _parse_int(r.get("quantity")) or 1)
            unit = _parse_int(r.get("unit_price"))
            amount = _parse_int(r.get("amount")) or qty * unit
            if amount <= 0:
                errs.append(f"{i}行目: amount不正")
                continue
            pname = r.get("product_name", "")
            prod_row = con.execute("SELECT id FROM products WHERE name=?", (pname,)).fetchone()
            con.execute(
                """INSERT INTO sales
                   (date, store_id, product_id, product_name, quantity, unit_price,
                    amount, payment_method, customer, note)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (date, store_row["id"], prod_row["id"] if prod_row else None,
                 pname, qty, unit, amount,
                 r.get("payment_method", ""), r.get("customer", ""), r.get("note", "")),
            )
            n += 1
        except Exception as ex:
            errs.append(f"{i}行目: {ex}")
    return n, errs


def guess_category(memo: str, payee: str) -> str:
    s = f"{memo} {payee}".upper()
    for pat, cat in BANK_CATEGORY_RULES:
        if re.search(pat, s, flags=re.IGNORECASE):
            return cat
    return "雑費"


def import_bank_rows(con, rows: list[dict], default_store: str = "共通") -> tuple[int, list[str]]:
    """銀行CSVから出金行をexpensesに、入金行は無視（売上は別系統で取り込む方針）。"""
    errs: list[str] = []
    n = 0
    store_row = con.execute("SELECT id FROM stores WHERE name=?", (default_store,)).fetchone()
    if not store_row:
        return 0, [f"既定店舗 '{default_store}' が未登録"]
    for i, r in enumerate(rows, 2):
        try:
            date = _normalize_date(r.get("date", ""))
            withdrawal = _parse_int(r.get("withdrawal"))
            if not date or withdrawal <= 0:
                continue  # 入金行や空行はスキップ
            payee = r.get("payee", "")
            memo = r.get("memo", "")
            cat_name = guess_category(memo, payee)
            cat_row = con.execute("SELECT id FROM categories WHERE name=?", (cat_name,)).fetchone()
            cat_id = cat_row["id"] if cat_row else con.execute("SELECT id FROM categories WHERE name='雑費'").fetchone()["id"]
            con.execute(
                """INSERT INTO expenses
                   (date, store_id, category_id, payee, item, amount, payment_method, note)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (date, store_row["id"], cat_id, payee, memo, withdrawal,
                 r.get("payment_method", "振込"), f"[銀行CSV取込/区分推定:{cat_name}]"),
            )
            n += 1
        except Exception as ex:
            errs.append(f"{i}行目: {ex}")
    return n, errs
