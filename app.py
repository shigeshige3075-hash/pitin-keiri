"""PIT IN 社内経理システム（Flask Webアプリ）。

起動:
  python app.py

ブラウザで http://127.0.0.1:5001/ を開く。
"""
import csv
import io
import re
from datetime import date, datetime
from pathlib import Path

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, url_for)

import db
from csv_importer import (BANK_FIELDS, EXPENSE_FIELDS, SALES_FIELDS,
                          import_bank_rows, import_expense_rows,
                          import_sales_rows, sniff_csv)
from pdf_reader import ai_status, extract_invoice, ocr_status
from report import build_monthly_excel, build_journal_csv

PAYMENT_METHODS = ["現金", "振込", "口座引落", "クレジット", "PayPay", "その他"]
INVENTORY_STATUSES = ["使用中", "予備", "修理中", "廃棄"]

BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)

app = Flask(__name__)
app.secret_key = "pitin-keiri-dev-only"


# ------------------------------- 共通ヘルパー -------------------------------

@app.template_filter("yen")
def yen(v):
    if v is None or v == "":
        return ""
    try:
        return f"{int(v):,}"
    except (TypeError, ValueError):
        return v


def current_month() -> str:
    return date.today().strftime("%Y-%m")


def parse_int(v, default: int = 0) -> int:
    if v is None:
        return default
    s = str(v).replace(",", "").strip()
    if not s:
        return default
    try:
        return int(float(s))
    except ValueError:
        return default


# --------------------------------- ダッシュボード ---------------------------------

@app.route("/")
def dashboard():
    month = request.args.get("month", current_month())
    with db.connect() as con:
        stores = db.list_stores(con)
        expense_total = con.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM expenses WHERE substr(date,1,7)=?",
            (month,),
        ).fetchone()[0]
        sales_total = con.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM sales WHERE substr(date,1,7)=?",
            (month,),
        ).fetchone()[0]
        expense_count = con.execute(
            "SELECT COUNT(*) FROM expenses WHERE substr(date,1,7)=?", (month,)
        ).fetchone()[0]
        sales_count = con.execute(
            "SELECT COUNT(*) FROM sales WHERE substr(date,1,7)=?", (month,)
        ).fetchone()[0]

        by_store = con.execute(
            """SELECT s.name AS store,
                      COALESCE(SUM(e.amount),0) AS expense,
                      (SELECT COALESCE(SUM(amount),0) FROM sales
                         WHERE store_id=s.id AND substr(date,1,7)=?) AS sales
               FROM stores s
               LEFT JOIN expenses e
                 ON e.store_id=s.id AND substr(e.date,1,7)=?
               WHERE s.active=1
               GROUP BY s.id
               ORDER BY s.sort_order""",
            (month, month),
        ).fetchall()

        by_category = con.execute(
            """SELECT c.name AS category, COALESCE(SUM(e.amount),0) AS amount
               FROM categories c
               LEFT JOIN expenses e
                 ON e.category_id=c.id AND substr(e.date,1,7)=?
               WHERE c.active=1
               GROUP BY c.id
               HAVING amount > 0
               ORDER BY amount DESC""",
            (month,),
        ).fetchall()

    return render_template(
        "dashboard.html", active="dashboard", month=month,
        expense_total=expense_total, sales_total=sales_total,
        expense_count=expense_count, sales_count=sales_count,
        diff=sales_total - expense_total,
        by_store=by_store, by_category=by_category,
    )


# --------------------------------- 支出 ---------------------------------

@app.route("/expenses")
def expenses_list():
    month = request.args.get("month", current_month())
    store = request.args.get("store", "")
    category = request.args.get("category", "")
    q = request.args.get("q", "").strip()

    sql = """SELECT e.*, s.name AS store_name, c.name AS category_name
             FROM expenses e
             JOIN stores s     ON s.id = e.store_id
             JOIN categories c ON c.id = e.category_id
             WHERE 1=1"""
    params: list = []
    if month:
        sql += " AND substr(e.date,1,7) = ?"
        params.append(month)
    if store:
        sql += " AND s.name = ?"
        params.append(store)
    if category:
        sql += " AND c.name = ?"
        params.append(category)
    if q:
        sql += " AND (e.payee LIKE ? OR e.item LIKE ? OR e.person LIKE ? OR e.note LIKE ?)"
        like = f"%{q}%"
        params.extend([like, like, like, like])
    sql += " ORDER BY e.date DESC, e.id DESC"

    with db.connect() as con:
        rows = con.execute(sql, params).fetchall()
        total = sum(r["amount"] for r in rows)
        stores = db.list_stores(con)
        cats = db.list_categories(con)

    return render_template(
        "expenses_list.html", active="expenses", rows=rows, total=total,
        stores=stores, categories=cats,
        month=month, store=store, category=category, q=q,
    )


@app.route("/expenses/new", methods=["GET", "POST"])
def expense_new():
    return _expense_form(None)


@app.route("/expenses/<int:eid>/edit", methods=["GET", "POST"])
def expense_edit(eid):
    return _expense_form(eid)


def _expense_form(eid):
    with db.connect() as con:
        stores = db.list_stores(con)
        cats = db.list_categories(con)

        row = None
        if eid is not None:
            row = con.execute("SELECT * FROM expenses WHERE id=?", (eid,)).fetchone()
            if row is None:
                abort(404)

        if request.method == "POST":
            f = request.form
            data = (
                f.get("date", "").strip(),
                db.require_id(con, "stores", f.get("store", "")),
                db.require_id(con, "categories", f.get("category", "")),
                f.get("payee", "").strip(),
                f.get("item", "").strip(),
                f.get("person", "").strip(),
                parse_int(f.get("amount")),
                f.get("payment_method", "").strip(),
                f.get("note", "").strip(),
                f.get("pdf_path", "").strip(),
            )
            if eid is None:
                con.execute(
                    """INSERT INTO expenses
                       (date, store_id, category_id, payee, item, person,
                        amount, payment_method, note, pdf_path)
                       VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    data,
                )
                flash("支出を登録しました", "success")
            else:
                con.execute(
                    """UPDATE expenses SET
                       date=?, store_id=?, category_id=?, payee=?, item=?,
                       person=?, amount=?, payment_method=?, note=?, pdf_path=?
                       WHERE id=?""",
                    (*data, eid),
                )
                flash("支出を更新しました", "success")
            return redirect(url_for("expenses_list", month=f.get("date", "")[:7]))

    return render_template(
        "expense_form.html", active="expenses", row=row,
        stores=stores, categories=cats, methods=PAYMENT_METHODS,
        today=date.today().isoformat(),
    )


@app.route("/expenses/<int:eid>/delete", methods=["POST"])
def expense_delete(eid):
    with db.connect() as con:
        con.execute("DELETE FROM expenses WHERE id=?", (eid,))
    flash("支出を削除しました", "info")
    return redirect(request.referrer or url_for("expenses_list"))


# --------------------------------- 物販売上 ---------------------------------

@app.route("/sales")
def sales_list():
    month = request.args.get("month", current_month())
    store = request.args.get("store", "")

    sql = """SELECT s.*, st.name AS store_name
             FROM sales s
             JOIN stores st ON st.id = s.store_id
             WHERE 1=1"""
    params: list = []
    if month:
        sql += " AND substr(s.date,1,7) = ?"
        params.append(month)
    if store:
        sql += " AND st.name = ?"
        params.append(store)
    sql += " ORDER BY s.date DESC, s.id DESC"

    with db.connect() as con:
        rows = con.execute(sql, params).fetchall()
        total = sum(r["amount"] for r in rows)
        qty = sum(r["quantity"] for r in rows)
        stores = db.list_stores(con)
        products = db.list_products(con)

        by_product = con.execute(
            """SELECT COALESCE(p.name, s.product_name) AS name,
                      SUM(s.quantity) AS qty, SUM(s.amount) AS amount
               FROM sales s
               LEFT JOIN products p ON p.id = s.product_id
               WHERE substr(s.date,1,7)=? """ + (" AND s.store_id=(SELECT id FROM stores WHERE name=?)" if store else "") + """
               GROUP BY name ORDER BY amount DESC""",
            ((month, store) if store else (month,)),
        ).fetchall() if month else []

    return render_template(
        "sales_list.html", active="sales", rows=rows, total=total, qty=qty,
        stores=stores, products=products, month=month, store=store,
        by_product=by_product,
    )


@app.route("/sales/new", methods=["GET", "POST"])
def sale_new():
    return _sale_form(None)


@app.route("/sales/<int:sid>/edit", methods=["GET", "POST"])
def sale_edit(sid):
    return _sale_form(sid)


def _sale_form(sid):
    with db.connect() as con:
        stores = db.list_stores(con)
        products = db.list_products(con)

        row = None
        if sid is not None:
            row = con.execute("SELECT * FROM sales WHERE id=?", (sid,)).fetchone()
            if row is None:
                abort(404)

        if request.method == "POST":
            f = request.form
            store_id = db.require_id(con, "stores", f.get("store", ""))
            product_name = f.get("product_name", "").strip()
            product_id = db.get_id(con, "products", product_name) if product_name else None
            qty = max(1, parse_int(f.get("quantity"), 1))
            unit = parse_int(f.get("unit_price"))
            amount_raw = parse_int(f.get("amount"))
            amount = amount_raw if amount_raw else qty * unit

            data = (
                f.get("date", "").strip(), store_id, product_id, product_name,
                qty, unit, amount,
                f.get("payment_method", "").strip(),
                f.get("customer", "").strip(),
                f.get("note", "").strip(),
            )
            if sid is None:
                con.execute(
                    """INSERT INTO sales
                       (date, store_id, product_id, product_name, quantity,
                        unit_price, amount, payment_method, customer, note)
                       VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    data,
                )
                flash("売上を登録しました", "success")
            else:
                con.execute(
                    """UPDATE sales SET
                       date=?, store_id=?, product_id=?, product_name=?,
                       quantity=?, unit_price=?, amount=?, payment_method=?,
                       customer=?, note=? WHERE id=?""",
                    (*data, sid),
                )
                flash("売上を更新しました", "success")
            return redirect(url_for("sales_list", month=f.get("date", "")[:7]))

    return render_template(
        "sale_form.html", active="sales", row=row,
        stores=stores, products=products, methods=PAYMENT_METHODS,
        today=date.today().isoformat(),
    )


@app.route("/sales/<int:sid>/delete", methods=["POST"])
def sale_delete(sid):
    with db.connect() as con:
        con.execute("DELETE FROM sales WHERE id=?", (sid,))
    flash("売上を削除しました", "info")
    return redirect(request.referrer or url_for("sales_list"))


# --------------------------------- 現金出納帳 ---------------------------------

@app.route("/cash")
def cash_book():
    month = request.args.get("month", current_month())
    store = request.args.get("store", "")

    where = "WHERE payment_method='現金'"
    params = []
    if month:
        where += " AND substr(date,1,7)=?"
        params.append(month)
    if store:
        where += " AND store_id=(SELECT id FROM stores WHERE name=?)"
        params.append(store)

    with db.connect() as con:
        stores = db.list_stores(con)
        rows = list(con.execute(
            f"""SELECT date, 'income' AS kind, st.name AS store_name,
                      ('物販: ' || COALESCE(NULLIF(s.product_name,''), '商品')) AS detail,
                      s.amount AS in_amt, 0 AS out_amt, s.note
               FROM sales s
               JOIN stores st ON st.id=s.store_id
               {where.replace('date','s.date').replace('store_id','s.store_id').replace('payment_method','s.payment_method')}
               UNION ALL
               SELECT e.date, 'expense', st.name,
                      (c.name || ' / ' || COALESCE(NULLIF(e.payee,''), '') ||
                       CASE WHEN e.item!='' THEN ' / ' || e.item ELSE '' END),
                      0, e.amount, e.note
               FROM expenses e
               JOIN stores st     ON st.id=e.store_id
               JOIN categories c  ON c.id=e.category_id
               {where.replace('date','e.date').replace('store_id','e.store_id').replace('payment_method','e.payment_method')}
               ORDER BY date, kind DESC""",
            params * 2,
        ))

    in_total = sum(r["in_amt"] for r in rows)
    out_total = sum(r["out_amt"] for r in rows)
    balance = in_total - out_total
    return render_template(
        "cash.html", active="cash", rows=rows,
        stores=stores, month=month, store=store,
        in_total=in_total, out_total=out_total, balance=balance,
    )


# --------------------------------- 雑費 ---------------------------------

@app.route("/petty")
def petty():
    month = request.args.get("month", current_month())
    with db.connect() as con:
        rows = con.execute(
            """SELECT e.*, s.name AS store_name, c.name AS category_name
               FROM expenses e
               JOIN stores s     ON s.id=e.store_id
               JOIN categories c ON c.id=e.category_id
               WHERE c.name='雑費' AND substr(e.date,1,7)=?
               ORDER BY e.date DESC, e.id DESC""",
            (month,),
        ).fetchall()
        total = sum(r["amount"] for r in rows)
    return render_template("petty.html", active="petty", rows=rows, total=total, month=month)


# --------------------------------- 備品台帳 ---------------------------------

@app.route("/inventory")
def inventory_list():
    store = request.args.get("store", "")
    status = request.args.get("status", "")
    sql = """SELECT i.*, s.name AS store_name
             FROM inventory i JOIN stores s ON s.id=i.store_id
             WHERE 1=1"""
    params: list = []
    if store:
        sql += " AND s.name = ?"; params.append(store)
    if status:
        sql += " AND i.status = ?"; params.append(status)
    sql += " ORDER BY i.acquired_date DESC, i.id DESC"

    with db.connect() as con:
        rows = con.execute(sql, params).fetchall()
        stores = db.list_stores(con)
        total_cost = sum(r["total_cost"] for r in rows)
    return render_template(
        "inventory_list.html", active="inventory", rows=rows,
        stores=stores, statuses=INVENTORY_STATUSES,
        store=store, status=status, total_cost=total_cost,
    )


@app.route("/inventory/new", methods=["GET", "POST"])
def inventory_new():
    return _inventory_form(None)


@app.route("/inventory/<int:iid>/edit", methods=["GET", "POST"])
def inventory_edit(iid):
    return _inventory_form(iid)


def _inventory_form(iid):
    with db.connect() as con:
        stores = db.list_stores(con)
        row = None
        if iid is not None:
            row = con.execute("SELECT * FROM inventory WHERE id=?", (iid,)).fetchone()
            if row is None:
                abort(404)
        if request.method == "POST":
            f = request.form
            qty = max(1, parse_int(f.get("quantity"), 1))
            unit = parse_int(f.get("unit_cost"))
            total = parse_int(f.get("total_cost")) or (qty * unit)
            data = (
                f.get("acquired_date", "").strip(),
                db.require_id(con, "stores", f.get("store", "")),
                f.get("name", "").strip(),
                qty, unit, total,
                parse_int(f.get("useful_life_years")),
                f.get("status", "使用中"),
                f.get("location", "").strip(),
                f.get("note", "").strip(),
            )
            if iid is None:
                con.execute(
                    """INSERT INTO inventory
                       (acquired_date, store_id, name, quantity, unit_cost,
                        total_cost, useful_life_years, status, location, note)
                       VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    data,
                )
                flash("備品を登録しました", "success")
            else:
                con.execute(
                    """UPDATE inventory SET
                       acquired_date=?, store_id=?, name=?, quantity=?,
                       unit_cost=?, total_cost=?, useful_life_years=?,
                       status=?, location=?, note=? WHERE id=?""",
                    (*data, iid),
                )
                flash("備品を更新しました", "success")
            return redirect(url_for("inventory_list"))
    return render_template(
        "inventory_form.html", active="inventory", row=row,
        stores=stores, statuses=INVENTORY_STATUSES,
        today=date.today().isoformat(),
    )


@app.route("/inventory/<int:iid>/delete", methods=["POST"])
def inventory_delete(iid):
    with db.connect() as con:
        con.execute("DELETE FROM inventory WHERE id=?", (iid,))
    flash("備品を削除しました", "info")
    return redirect(url_for("inventory_list"))


# --------------------------------- CSV取込 ---------------------------------

@app.route("/import")
def csv_import():
    return render_template(
        "csv_import.html", active="csv",
        expense_fields=EXPENSE_FIELDS,
        sales_fields=SALES_FIELDS,
        bank_fields=BANK_FIELDS,
    )


@app.route("/import/expenses", methods=["POST"])
def csv_import_expenses():
    return _do_csv_import(request, kind="expenses")


@app.route("/import/sales", methods=["POST"])
def csv_import_sales():
    return _do_csv_import(request, kind="sales")


@app.route("/import/bank", methods=["POST"])
def csv_import_bank():
    return _do_csv_import(request, kind="bank")


def _do_csv_import(req, kind: str):
    f = req.files.get("file")
    if not f or not f.filename:
        flash("CSVファイルを選択してください", "error")
        return redirect(url_for("csv_import"))
    raw = f.read()
    try:
        rows, errors = sniff_csv(raw)
    except Exception as ex:
        flash(f"CSV読込エラー: {ex}", "error")
        return redirect(url_for("csv_import"))
    if not rows:
        flash("有効な行が見つかりません", "error")
        return redirect(url_for("csv_import"))

    with db.connect() as con:
        if kind == "expenses":
            n, errs = import_expense_rows(con, rows)
        elif kind == "sales":
            n, errs = import_sales_rows(con, rows)
        else:
            default_store = req.form.get("default_store", "共通")
            n, errs = import_bank_rows(con, rows, default_store=default_store)
    errors.extend(errs)
    if errors:
        flash(f"{n}件取り込みました。{len(errors)}件スキップ: " + " / ".join(errors[:5]), "info")
    else:
        flash(f"{n}件取り込みました", "success")
    return redirect(url_for("csv_import"))


@app.route("/import/sample/<kind>.csv")
def csv_sample(kind):
    if kind == "expenses":
        header = EXPENSE_FIELDS
        sample = [["2026-05-01", "大久保", "水道光熱費", "関西電力", "電気代",
                   "", "32000", "口座引落", "", ""]]
    elif kind == "sales":
        header = SALES_FIELDS
        sample = [["2026-05-01", "大久保", "プロテイン1kg", "2", "5500", "11000",
                   "現金", "", ""]]
    elif kind == "bank":
        header = BANK_FIELDS
        sample = [["2026-05-01", "-", "32000", "カンサイデンリヨク",
                   "電気代5月分", "口座引落"]]
    else:
        abort(404)
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(header)
    w.writerows(sample)
    data = out.getvalue().encode("utf-8-sig")
    return send_file(
        io.BytesIO(data), mimetype="text/csv",
        as_attachment=True, download_name=f"sample_{kind}.csv",
    )


# --------------------------------- PDF読取 ---------------------------------

@app.route("/pdf", methods=["GET", "POST"])
def pdf_upload():
    parsed_list: list = []
    with db.connect() as con:
        stores = db.list_stores(con)
        cats = db.list_categories(con)
    category_names = [c["name"] for c in cats]

    if request.method == "POST":
        files = request.files.getlist("file")
        files = [f for f in files if f and f.filename]
        if not files:
            flash("PDFファイルを選択してください", "error")
            return redirect(url_for("pdf_upload"))
        for f in files:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            safe_name = re.sub(r"[^\w.\-]", "_", f.filename)
            dest = UPLOAD_DIR / f"{ts}_{safe_name}"
            f.save(dest)
            try:
                p = extract_invoice(dest, categories=category_names,
                                    payment_methods=PAYMENT_METHODS)
            except Exception as ex:
                p = {"text": "", "candidates": {}, "date": "", "amount": 0,
                     "payee": "", "source": "error", "method": "error",
                     "suggested_category": "", "payment_method": "",
                     "item": "", "confidence": "", "notes": ""}
                flash(f"{f.filename}: 解析失敗 ({ex})", "error")
            p["saved_path"] = str(dest)
            p["filename"] = f.filename
            parsed_list.append(p)

    return render_template(
        "pdf_upload.html", active="pdf",
        parsed_list=parsed_list,
        is_bulk=len(parsed_list) > 1,
        single=parsed_list[0] if len(parsed_list) == 1 else None,
        ai=ai_status(),
        ocr=ocr_status(),
        stores=stores, categories=cats, methods=PAYMENT_METHODS,
        today=date.today().isoformat(),
    )


@app.route("/pdf/bulk-register", methods=["POST"])
def pdf_bulk_register():
    indices = request.form.getlist("include")
    n = 0
    with db.connect() as con:
        for idx in indices:
            try:
                store = request.form.get(f"store_{idx}", "")
                category = request.form.get(f"category_{idx}", "")
                amount = parse_int(request.form.get(f"amount_{idx}"))
                if not store or not category or amount <= 0:
                    continue
                con.execute(
                    """INSERT INTO expenses
                       (date, store_id, category_id, payee, item, amount,
                        payment_method, note, pdf_path)
                       VALUES (?,?,?,?,?,?,?,?,?)""",
                    (request.form.get(f"date_{idx}", ""),
                     db.require_id(con, "stores", store),
                     db.require_id(con, "categories", category),
                     request.form.get(f"payee_{idx}", ""),
                     request.form.get(f"item_{idx}", ""),
                     amount,
                     request.form.get(f"payment_method_{idx}", ""),
                     request.form.get(f"note_{idx}", "[PDF一括取込]"),
                     request.form.get(f"pdf_path_{idx}", "")),
                )
                n += 1
            except Exception as ex:
                flash(f"行{idx}: {ex}", "error")
    flash(f"{n} 件の支出を登録しました", "success")
    return redirect(url_for("expenses_list"))


# --------------------------------- 仕訳・月次出力 ---------------------------------

@app.route("/export")
def export():
    return render_template(
        "export.html", active="export",
        month=request.args.get("month", current_month()),
    )


@app.route("/export/journal.csv")
def export_journal():
    month = request.args.get("month", current_month())
    fmt = request.args.get("fmt", "generic")
    if fmt not in ("generic", "freee", "mf", "yayoi"):
        fmt = "generic"
    data = build_journal_csv(month, fmt=fmt)
    label = {"generic": "汎用", "freee": "freee", "mf": "MF", "yayoi": "弥生"}[fmt]
    return send_file(
        io.BytesIO(data), mimetype="text/csv",
        as_attachment=True, download_name=f"仕訳_{label}_{month}.csv",
    )


@app.route("/export/monthly.xlsx")
def export_monthly():
    month = request.args.get("month", current_month())
    data = build_monthly_excel(month)
    return send_file(
        io.BytesIO(data),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=f"月次レポート_{month}.xlsx",
    )


# --------------------------------- マスタ管理 ---------------------------------

@app.route("/settings")
def settings():
    with db.connect() as con:
        stores = db.list_stores(con, include_inactive=True)
        cats = db.list_categories(con, include_inactive=True)
        products = db.list_products(con, include_inactive=True)
    return render_template(
        "settings.html", active="settings",
        stores=stores, categories=cats, products=products,
    )


@app.route("/settings/<table>/add", methods=["POST"])
def master_add(table):
    if table not in ("stores", "categories", "products"):
        abort(404)
    name = request.form.get("name", "").strip()
    if not name:
        flash("名前を入力してください", "error")
        return redirect(url_for("settings"))
    sort_order = parse_int(request.form.get("sort_order"), 100)
    with db.connect() as con:
        try:
            if table == "products":
                unit = parse_int(request.form.get("unit_price"))
                con.execute(
                    "INSERT INTO products(name, unit_price, sort_order) VALUES (?,?,?)",
                    (name, unit, sort_order),
                )
            else:
                con.execute(
                    f"INSERT INTO {table}(name, sort_order) VALUES (?,?)",
                    (name, sort_order),
                )
            flash(f"{name} を追加しました", "success")
        except Exception as ex:
            flash(f"追加できません: {ex}", "error")
    return redirect(url_for("settings"))


@app.route("/settings/<table>/<int:rid>/update", methods=["POST"])
def master_update(table, rid):
    if table not in ("stores", "categories", "products"):
        abort(404)
    name = request.form.get("name", "").strip()
    sort_order = parse_int(request.form.get("sort_order"), 100)
    active = 1 if request.form.get("active") == "1" else 0
    with db.connect() as con:
        try:
            if table == "products":
                unit = parse_int(request.form.get("unit_price"))
                con.execute(
                    "UPDATE products SET name=?, unit_price=?, sort_order=?, active=? WHERE id=?",
                    (name, unit, sort_order, active, rid),
                )
            else:
                con.execute(
                    f"UPDATE {table} SET name=?, sort_order=?, active=? WHERE id=?",
                    (name, sort_order, active, rid),
                )
            flash("更新しました", "success")
        except Exception as ex:
            flash(f"更新できません: {ex}", "error")
    return redirect(url_for("settings"))


@app.route("/settings/<table>/<int:rid>/delete", methods=["POST"])
def master_delete(table, rid):
    if table not in ("stores", "categories", "products"):
        abort(404)
    with db.connect() as con:
        try:
            con.execute(f"DELETE FROM {table} WHERE id=?", (rid,))
            flash("削除しました", "info")
        except Exception as ex:
            flash(f"削除できません（関連データあり）: {ex}", "error")
    return redirect(url_for("settings"))


# ----------------------------------------------------------------------------

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5001, debug=True)
