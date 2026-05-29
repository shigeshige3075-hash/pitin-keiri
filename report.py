"""月次レポートExcel生成 と 仕訳CSV出力。"""
import csv
import io
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import db


HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
SUB_FILL = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
THIN = Side(border_style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _style_header(cell):
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = CENTER
    cell.border = BORDER


def build_monthly_excel(month: str) -> bytes:
    """月次レポートxlsxを生成しbytesで返す。"""
    with db.connect() as con:
        expenses = list(con.execute(
            """SELECT e.date, s.name AS store, c.name AS category, e.payee, e.item,
                      e.person, e.amount, e.payment_method, e.note,
                      s.sort_order AS s_ord, c.sort_order AS c_ord
               FROM expenses e
               JOIN stores s     ON s.id=e.store_id
               JOIN categories c ON c.id=e.category_id
               WHERE substr(e.date,1,7)=?
               ORDER BY e.date, s.sort_order, c.sort_order, e.id""",
            (month,),
        ))
        sales = list(con.execute(
            """SELECT s.date, st.name AS store, s.product_name, s.quantity,
                      s.unit_price, s.amount, s.payment_method, s.customer, s.note
               FROM sales s JOIN stores st ON st.id=s.store_id
               WHERE substr(s.date,1,7)=?
               ORDER BY s.date, st.sort_order, s.id""",
            (month,),
        ))

    wb = Workbook()
    _write_summary(wb.active, month, expenses, sales)
    _write_expense_cross(wb.create_sheet("経費集計"), expenses)
    _write_expense_detail(wb.create_sheet("経費明細"), expenses)
    _write_sales_detail(wb.create_sheet("売上明細"), sales)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_summary(ws, month, expenses, sales):
    ws.title = "サマリー"
    ws.cell(row=1, column=1, value=f"{month} 月次サマリー").font = Font(bold=True, size=14)

    ws.cell(row=3, column=1, value="区分").font = Font(bold=True)
    ws.cell(row=3, column=2, value="件数").font = Font(bold=True)
    ws.cell(row=3, column=3, value="金額").font = Font(bold=True)
    for c in range(1, 4):
        _style_header(ws.cell(row=3, column=c))

    sales_total = sum(r["amount"] for r in sales)
    exp_total = sum(r["amount"] for r in expenses)
    rows = [
        ("物販売上", len(sales), sales_total),
        ("経費合計", len(expenses), exp_total),
        ("差引（売上−経費）", "", sales_total - exp_total),
    ]
    for i, (label, cnt, amt) in enumerate(rows):
        r = 4 + i
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=cnt).alignment = RIGHT
        amt_cell = ws.cell(row=r, column=3, value=amt)
        amt_cell.number_format = "#,##0"
        amt_cell.alignment = RIGHT
        if label.startswith("差引"):
            amt_cell.font = Font(bold=True)
            amt_cell.fill = TOTAL_FILL
        for c in range(1, 4):
            ws.cell(row=r, column=c).border = BORDER

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 16


def _write_expense_cross(ws, expenses):
    stores = sorted({(r["s_ord"], r["store"]) for r in expenses})
    categories = sorted({(r["c_ord"], r["category"]) for r in expenses})
    store_names = [s[1] for s in stores]
    cat_names = [c[1] for c in categories]

    if not expenses:
        ws.cell(row=1, column=1, value="経費データなし")
        return

    grid = defaultdict(int)
    for r in expenses:
        grid[(r["category"], r["store"])] += r["amount"]

    ws.cell(row=1, column=1, value="区分")
    for i, name in enumerate(store_names, start=2):
        ws.cell(row=1, column=i, value=name)
    ws.cell(row=1, column=len(store_names) + 2, value="合計")
    for c in range(1, len(store_names) + 3):
        _style_header(ws.cell(row=1, column=c))

    col_total = defaultdict(int)
    grand = 0
    for r_idx, cat in enumerate(cat_names, start=2):
        ws.cell(row=r_idx, column=1, value=cat)
        row_sum = 0
        for c_idx, store in enumerate(store_names, start=2):
            v = grid.get((cat, store), 0)
            cell = ws.cell(row=r_idx, column=c_idx, value=v if v else None)
            cell.number_format = "#,##0"
            cell.alignment = RIGHT
            row_sum += v
            col_total[store] += v
        total_cell = ws.cell(row=r_idx, column=len(store_names) + 2, value=row_sum)
        total_cell.number_format = "#,##0"
        total_cell.font = Font(bold=True)
        total_cell.fill = SUB_FILL
        total_cell.alignment = RIGHT
        grand += row_sum
        for c in range(1, len(store_names) + 3):
            ws.cell(row=r_idx, column=c).border = BORDER

    tr = len(cat_names) + 2
    ws.cell(row=tr, column=1, value="合計").font = Font(bold=True)
    for c_idx, store in enumerate(store_names, start=2):
        cell = ws.cell(row=tr, column=c_idx, value=col_total[store])
        cell.number_format = "#,##0"
        cell.font = Font(bold=True)
        cell.alignment = RIGHT
    g = ws.cell(row=tr, column=len(store_names) + 2, value=grand)
    g.number_format = "#,##0"
    g.font = Font(bold=True)
    g.alignment = RIGHT
    for c in range(1, len(store_names) + 3):
        ws.cell(row=tr, column=c).fill = TOTAL_FILL
        ws.cell(row=tr, column=c).border = BORDER

    ws.column_dimensions["A"].width = 22
    for i in range(2, len(store_names) + 3):
        ws.column_dimensions[get_column_letter(i)].width = 14
    ws.freeze_panes = "B2"


def _write_expense_detail(ws, rows):
    headers = ["No.", "日付", "店舗", "区分", "支払先", "項目", "対象者",
               "金額", "支払方法", "備考"]
    for i, h in enumerate(headers, 1):
        _style_header(ws.cell(row=1, column=i, value=h))
    for i, r in enumerate(rows, 1):
        rr = i + 1
        vals = [i, r["date"], r["store"], r["category"], r["payee"],
                r["item"], r["person"], r["amount"], r["payment_method"], r["note"]]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c_idx, value=v)
            cell.border = BORDER
            if c_idx == 8:
                cell.number_format = "#,##0"
                cell.alignment = RIGHT
    if rows:
        tr = len(rows) + 2
        ws.cell(row=tr, column=1, value="合計").font = Font(bold=True)
        ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=7)
        tot = ws.cell(row=tr, column=8, value=f"=SUM(H2:H{tr - 1})")
        tot.number_format = "#,##0"
        tot.font = Font(bold=True)
        for c in range(1, len(headers) + 1):
            ws.cell(row=tr, column=c).fill = TOTAL_FILL
            ws.cell(row=tr, column=c).border = BORDER
    for col, w in {1: 5, 2: 12, 3: 10, 4: 18, 5: 20, 6: 24, 7: 14, 8: 12, 9: 10, 10: 28}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"


def _write_sales_detail(ws, rows):
    headers = ["No.", "日付", "店舗", "商品", "数量", "単価", "金額",
               "支払方法", "顧客", "備考"]
    for i, h in enumerate(headers, 1):
        _style_header(ws.cell(row=1, column=i, value=h))
    for i, r in enumerate(rows, 1):
        rr = i + 1
        vals = [i, r["date"], r["store"], r["product_name"], r["quantity"],
                r["unit_price"], r["amount"], r["payment_method"], r["customer"], r["note"]]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c_idx, value=v)
            cell.border = BORDER
            if c_idx in (5, 6, 7):
                cell.number_format = "#,##0"
                cell.alignment = RIGHT
    if rows:
        tr = len(rows) + 2
        ws.cell(row=tr, column=1, value="合計").font = Font(bold=True)
        ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=6)
        tot = ws.cell(row=tr, column=7, value=f"=SUM(G2:G{tr - 1})")
        tot.number_format = "#,##0"
        tot.font = Font(bold=True)
        for c in range(1, len(headers) + 1):
            ws.cell(row=tr, column=c).fill = TOTAL_FILL
            ws.cell(row=tr, column=c).border = BORDER
    for col, w in {1: 5, 2: 12, 3: 10, 4: 24, 5: 8, 6: 12, 7: 12, 8: 12, 9: 14, 10: 22}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"


# 弥生公式の税区分表記
TAX_TAXABLE_PURCHASE = "課対仕入込10%"
TAX_TAXABLE_SALES = "課対売上込10%"
TAX_NONTAXABLE_PURCHASE = "非課税仕入"
TAX_OUT_OF_SCOPE = "対象外"

# カテゴリ別の税区分（経費）。給与/税金/社保は対象外、保険料は非課税仕入、その他は課税仕入10%
EXPENSE_TAX = {
    "給与・賞与":         TAX_OUT_OF_SCOPE,
    "社会保険料":         TAX_OUT_OF_SCOPE,
    "市民税（特別徴収）": TAX_OUT_OF_SCOPE,
    "税金":               TAX_OUT_OF_SCOPE,
    "保険料":             TAX_NONTAXABLE_PURCHASE,
}


def _expense_tax(category: str) -> str:
    return EXPENSE_TAX.get(category, TAX_TAXABLE_PURCHASE)


def _calc_tax_amount(amount: int, tax_code: str) -> int:
    """税込金額から内税額を算出。10%税込なら round(金額/11)。"""
    if tax_code == TAX_TAXABLE_PURCHASE or tax_code == TAX_TAXABLE_SALES:
        return round(amount / 11)
    return 0


def _payment_account(method: str) -> str:
    if method == "現金":
        return "現金"
    if method == "クレジット":
        return "未払金"
    return "普通預金"


def _journal_entries(month: str):
    """全形式共通の中間表現を生成。各エントリは dict。"""
    with db.connect() as con:
        expenses = list(con.execute(
            """SELECT e.date, c.name AS category, e.amount, e.payment_method,
                      s.name AS store, e.payee, e.item
               FROM expenses e JOIN categories c ON c.id=e.category_id
               JOIN stores s ON s.id=e.store_id
               WHERE substr(e.date,1,7)=? ORDER BY e.date, e.id""",
            (month,),
        ))
        sales = list(con.execute(
            """SELECT s.date, s.amount, s.payment_method, st.name AS store, s.product_name
               FROM sales s JOIN stores st ON st.id=s.store_id
               WHERE substr(s.date,1,7)=? ORDER BY s.date, s.id""",
            (month,),
        ))

    entries = []
    for r in expenses:
        memo = " / ".join(x for x in [r["payee"], r["item"]] if x)
        debit_tax = _expense_tax(r["category"])
        entries.append({
            "date": r["date"], "debit": r["category"], "debit_tax": debit_tax,
            "debit_tax_amt": _calc_tax_amount(r["amount"], debit_tax),
            "credit": _payment_account(r["payment_method"]), "credit_tax": TAX_OUT_OF_SCOPE,
            "credit_tax_amt": 0,
            "amount": r["amount"], "memo": memo, "store": r["store"],
        })
    for r in sales:
        entries.append({
            "date": r["date"], "debit": _payment_account(r["payment_method"]), "debit_tax": TAX_OUT_OF_SCOPE,
            "debit_tax_amt": 0,
            "credit": "売上高（物販）", "credit_tax": TAX_TAXABLE_SALES,
            "credit_tax_amt": _calc_tax_amount(r["amount"], TAX_TAXABLE_SALES),
            "amount": r["amount"], "memo": r["product_name"], "store": r["store"],
        })
    entries.sort(key=lambda x: x["date"])
    return entries


def build_journal_csv(month: str, fmt: str = "yayoi") -> bytes:
    entries = _journal_entries(month)
    out = io.StringIO(newline="")
    w = csv.writer(out, lineterminator="\r\n" if fmt == "yayoi" else "\n")

    if fmt == "freee":
        # freee 公式の「振替伝票」インポート形式に準拠した代表的な列
        w.writerow(["日付", "借方勘定科目", "借方金額", "借方税区分", "借方備考",
                    "貸方勘定科目", "貸方金額", "貸方税区分", "貸方備考", "摘要", "部門"])
        for e in entries:
            w.writerow([e["date"], e["debit"], e["amount"], e["debit_tax"], "",
                        e["credit"], e["amount"], e["credit_tax"], "", e["memo"], e["store"]])

    elif fmt == "mf":
        # マネーフォワードクラウド会計「仕訳帳CSV」形式
        w.writerow(["取引No", "取引日", "借方勘定科目", "借方補助科目", "借方部門",
                    "借方取引先", "借方税区分", "借方金額(円)", "借方税額",
                    "貸方勘定科目", "貸方補助科目", "貸方部門", "貸方取引先",
                    "貸方税区分", "貸方金額(円)", "貸方税額",
                    "摘要", "仕訳メモ", "タグ", "MF仕訳タイプ", "決算整理仕訳",
                    "作成日時", "作成者", "最終更新日時", "最終更新者"])
        for i, e in enumerate(entries, 1):
            w.writerow([i, e["date"], e["debit"], "", e["store"], "",
                        e["debit_tax"], e["amount"], 0,
                        e["credit"], "", e["store"], "",
                        e["credit_tax"], e["amount"], 0,
                        e["memo"], "", "", "", "",
                        "", "", "", ""])

    elif fmt == "yayoi":
        # 弥生会計 仕訳日記帳インポート形式（識別フラグ2000=仕訳行、25列）
        # 文字コード cp932 / 改行 CRLF / ヘッダ行なし
        for e in entries:
            w.writerow([
                "2000",                              # 1.  識別フラグ
                "",                                  # 2.  伝票No.
                "",                                  # 3.  決算（空欄=通常仕訳）
                e["date"].replace("-", "/"),        # 4.  取引日付 YYYY/MM/DD
                e["debit"],                          # 5.  借方勘定科目
                "",                                  # 6.  借方補助科目
                e["store"],                          # 7.  借方部門
                e["debit_tax"],                      # 8.  借方税区分
                e["amount"],                         # 9.  借方金額（税込）
                e["debit_tax_amt"],                  # 10. 借方税金額
                e["credit"],                         # 11. 貸方勘定科目
                "",                                  # 12. 貸方補助科目
                e["store"],                          # 13. 貸方部門
                e["credit_tax"],                     # 14. 貸方税区分
                e["amount"],                         # 15. 貸方金額（税込）
                e["credit_tax_amt"],                 # 16. 貸方税金額
                e["memo"][:64],                      # 17. 摘要（64文字以内）
                "",                                  # 18. 番号
                "",                                  # 19. 期日
                "0",                                 # 20. タイプ（0=通常）
                "0",                                 # 21. 生成元（0=手入力扱い）
                "",                                  # 22. 仕訳メモ
                "0",                                 # 23. 付箋1
                "0",                                 # 24. 付箋2
                "no",                                # 25. 調整
            ])

    else:  # generic
        w.writerow(["日付", "借方勘定", "借方金額", "貸方勘定", "貸方金額",
                    "摘要", "店舗", "借方税区分", "貸方税区分"])
        for e in entries:
            w.writerow([e["date"], e["debit"], e["amount"], e["credit"], e["amount"],
                        e["memo"], e["store"], e["debit_tax"], e["credit_tax"]])

    # 弥生は cp932 (Shift_JIS)、それ以外は UTF-8 BOM 付き
    if fmt == "yayoi":
        return out.getvalue().encode("cp932", errors="replace")
    return out.getvalue().encode("utf-8-sig")
