#!/usr/bin/env python3
"""재고관리 발주시스템 (오리진웍스 조명 재고 관리)

실행
  python inventory_order_system.py                          # 화면(GUI) 실행
  python inventory_order_system.py --import-xlsx 재고관리.xlsx  # 엑셀 품목/재고 가져오기 (기존 데이터 교체)
  python inventory_order_system.py --order-csv 발주서.csv      # 발주 추천 목록을 CSV로 저장

요구사항
  - Python 3.8 이상. 화면/DB는 표준 라이브러리(tkinter, sqlite3)만 사용 -> 추가 비용 없음
  - 엑셀 가져오기만 openpyxl 필요: pip install openpyxl

데이터
  - 같은 폴더의 inventory.db (SQLite). 환경변수 INVENTORY_DB 로 경로 변경 가능.

발주 로직
  - 재고 <= 안전재고 인 품목이 발주 대상
  - 추천수량 = 최대재고 - 현재고, 발주단위의 배수로 올림
"""
import argparse
import csv
import datetime as dt
import os
import sqlite3
import sys

APP_TITLE = "재고관리 발주시스템"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("INVENTORY_DB", os.path.join(BASE_DIR, "inventory.db"))

DEFAULT_SAFETY = 10   # 안전재고 기본값 (엑셀에 없던 항목 -> 품목별로 수정)
DEFAULT_MAX = 30      # 최대재고 기본값 (발주 목표 재고)

KIND_SIGN = {"매입": 1, "반품": 1, "매출": -1}   # 조정은 부호를 직접 입력
KINDS = ["매입", "매출", "반품", "조정"]
ITEM_EDITABLE = ("category", "name", "size", "safety_stock", "max_stock",
                 "order_unit", "supplier", "unit_cost", "memo")
NUM_KEYS = ("stock", "safety_stock", "max_stock", "order_unit", "unit_cost")

SCHEMA = """
CREATE TABLE IF NOT EXISTS items (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    category     TEXT    NOT NULL DEFAULT '',
    name         TEXT    NOT NULL,
    size         TEXT    NOT NULL DEFAULT '',
    stock        INTEGER NOT NULL DEFAULT 0,
    safety_stock INTEGER NOT NULL DEFAULT 10,
    max_stock    INTEGER NOT NULL DEFAULT 30,
    order_unit   INTEGER NOT NULL DEFAULT 1,
    supplier     TEXT    NOT NULL DEFAULT '',
    unit_cost    INTEGER NOT NULL DEFAULT 0,
    memo         TEXT    NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS movements (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    item_id     INTEGER NOT NULL REFERENCES items(id),
    kind        TEXT    NOT NULL,
    qty         INTEGER NOT NULL,          -- 증감량(부호 포함)
    stock_after INTEGER NOT NULL,
    created_at  TEXT    NOT NULL,
    note        TEXT    NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_mov_item ON movements(item_id);
"""


# ---------------------------------------------------------------- DB 기본
def connect(path=DB_PATH):
    con = sqlite3.connect(path)
    con.row_factory = sqlite3.Row
    con.executescript(SCHEMA)
    return con


def get_item(con, item_id):
    return con.execute("SELECT * FROM items WHERE id=?", (item_id,)).fetchone()


def count_items(con):
    return con.execute("SELECT COUNT(*) FROM items").fetchone()[0]


def list_items(con, keyword="", only_low=False):
    sql = "SELECT * FROM items WHERE 1=1"
    params = []
    if keyword:
        sql += " AND (name LIKE ? OR category LIKE ? OR size LIKE ? OR supplier LIKE ?)"
        params += [f"%{keyword}%"] * 4
    if only_low:
        sql += " AND stock <= safety_stock"
    sql += " ORDER BY id"
    return con.execute(sql, params).fetchall()


def status_of(stock, safety):
    if stock <= 0:
        return "품절"
    if stock <= safety:
        return "발주필요"
    return "정상"


# ---------------------------------------------------------------- 품목
def clean_item_values(vals):
    """폼 입력(문자열) -> DB 값. 잘못된 입력은 사람이 읽을 수 있는 ValueError."""
    out = {}
    for k, v in vals.items():
        if k in NUM_KEYS:
            text = str(v).replace(",", "").strip() or "0"
            try:
                out[k] = int(text)
            except ValueError:
                raise ValueError(f"'{v}' 은(는) 숫자가 아닙니다.") from None
            if out[k] < 0:
                raise ValueError("숫자 항목은 0 이상이어야 합니다.")
        else:
            out[k] = str(v).strip()
    if not out.get("name"):
        raise ValueError("품목명을 입력하세요.")
    if "order_unit" in out and out["order_unit"] < 1:
        raise ValueError("발주단위는 1 이상이어야 합니다.")
    return out


def add_item(con, **vals):
    vals = clean_item_values(vals)
    cols = list(vals)
    sql = f"INSERT INTO items ({','.join(cols)}) VALUES ({','.join('?' for _ in cols)})"
    with con:
        cur = con.execute(sql, [vals[c] for c in cols])
    return cur.lastrowid


def update_item(con, item_id, **vals):
    vals = {k: v for k, v in clean_item_values(vals).items() if k in ITEM_EDITABLE}
    if not vals:
        return
    sets = ",".join(f"{k}=?" for k in vals)
    with con:
        con.execute(f"UPDATE items SET {sets} WHERE id=?", [*vals.values(), item_id])


# ---------------------------------------------------------------- 입출고
def record_movement(con, item_id, kind, qty, note=""):
    """매입(+), 반품(+), 매출(-), 조정(±) 기록 후 재고 반영. 반환: 변경 후 재고."""
    if kind == "조정":
        delta = qty
        if delta == 0:
            raise ValueError("조정 수량은 0이 될 수 없습니다.")
    elif kind in KIND_SIGN:
        if qty <= 0:
            raise ValueError("수량은 1 이상이어야 합니다.")
        delta = KIND_SIGN[kind] * qty
    else:
        raise ValueError(f"알 수 없는 구분: {kind}")

    item = get_item(con, item_id)
    if item is None:
        raise ValueError("품목을 찾을 수 없습니다.")
    new_stock = item["stock"] + delta
    if new_stock < 0:
        raise ValueError(f"재고가 부족합니다. 현재고 {item['stock']}개 / 요청 {-delta}개")

    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with con:
        con.execute("UPDATE items SET stock=? WHERE id=?", (new_stock, item_id))
        con.execute(
            "INSERT INTO movements (item_id, kind, qty, stock_after, created_at, note)"
            " VALUES (?,?,?,?,?,?)",
            (item_id, kind, delta, new_stock, now, note),
        )
    return new_stock


def list_movements(con, limit=500):
    return con.execute(
        "SELECT m.created_at, i.name, i.size, m.kind, m.qty, m.stock_after, m.note"
        " FROM movements m JOIN items i ON i.id = m.item_id"
        " ORDER BY m.id DESC LIMIT ?",
        (limit,),
    ).fetchall()


# ---------------------------------------------------------------- 발주
def order_suggestions(con):
    rows = con.execute(
        "SELECT * FROM items WHERE stock <= safety_stock ORDER BY supplier, id"
    ).fetchall()
    out = []
    for r in rows:
        need = max(r["max_stock"] - r["stock"], 0)
        unit = max(r["order_unit"], 1)
        qty = -(-need // unit) * unit          # 발주단위 배수로 올림
        if qty == 0:
            continue
        out.append({
            "supplier": r["supplier"], "category": r["category"], "name": r["name"],
            "size": r["size"], "stock": r["stock"], "qty": qty,
            "unit_cost": r["unit_cost"], "amount": qty * r["unit_cost"],
        })
    return out


def export_order_csv(con, path):
    rows = order_suggestions(con)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:   # 엑셀에서 한글 깨짐 방지
        w = csv.writer(f)
        w.writerow(["공급처", "분류", "품목", "사이즈", "현재고", "발주수량", "단가", "예상금액"])
        for s in rows:
            w.writerow([s["supplier"], s["category"], s["name"], s["size"],
                        s["stock"], s["qty"], s["unit_cost"], s["amount"]])
    return len(rows)


# ---------------------------------------------------------------- 엑셀 가져오기
def import_xlsx(con, path, replace=True):
    """'재고관리.xlsx' 일일 시트 -> 품목 + 현재고.
    현재고 = 전일수량 + 매입 - 매출 + 반품 (원본 시트 I열 공식과 동일, 값 기준으로 계산)
    원본 시트의 #REF! 깨진 수식 및 잘못된 참조(I124, I134, I135)는 무시하고 값으로 재계산.
    """
    try:
        import openpyxl
    except ImportError as e:
        raise RuntimeError("엑셀 가져오기에는 openpyxl이 필요합니다. (pip install openpyxl)") from e

    ws = openpyxl.load_workbook(path, data_only=False).worksheets[0]

    def num(v):
        return int(v) if isinstance(v, (int, float)) else 0

    def text(v):
        if v is None or (isinstance(v, (int, float)) and v == 0):
            return ""
        return str(v).strip()

    rows, category = [], ""
    for r in range(6, ws.max_row + 1):          # 6행부터 데이터 (3~4행 헤더)
        b = text(ws.cell(r, 2).value)           # B열: 분류 (병합셀 -> 위 값 이어받기)
        if b:
            category = b
        name = text(ws.cell(r, 3).value)        # C열: 품목
        if not name:
            continue
        size = text(ws.cell(r, 4).value)        # D열: 사이즈
        prev, buy, sold, ret = (num(ws.cell(r, c).value) for c in (5, 6, 7, 8))  # E,F,G,H
        stock = prev + buy - sold + ret
        memo = text(ws.cell(r, 12).value)       # L열: 비고
        rows.append((category, name, size, stock, memo))

    with con:
        if replace:
            con.execute("DELETE FROM movements")
            con.execute("DELETE FROM items")
        con.executemany(
            "INSERT INTO items (category, name, size, stock, memo) VALUES (?,?,?,?,?)", rows
        )
    return len(rows)


# ---------------------------------------------------------------- GUI
STOCK_COLS = ("분류", "품목", "사이즈", "재고", "안전재고", "최대재고", "공급처", "상태")
STOCK_WIDTHS = (120, 330, 110, 70, 80, 80, 120, 90)
ORDER_COLS = ("공급처", "분류", "품목", "사이즈", "현재고", "발주수량", "예상금액")
ORDER_WIDTHS = (120, 120, 330, 110, 80, 90, 110)
HIST_COLS = ("일시", "품목", "사이즈", "구분", "증감", "재고", "비고")
HIST_WIDTHS = (150, 300, 110, 70, 70, 70, 200)


def run_gui():
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog

    con = connect()
    root = tk.Tk()
    root.title(APP_TITLE)
    root.geometry("1180x720")

    notebook = ttk.Notebook(root)
    notebook.pack(fill="both", expand=True, padx=6, pady=6)
    status_var = tk.StringVar()
    ttk.Label(root, textvariable=status_var, anchor="w").pack(fill="x", padx=8, pady=(0, 6))

    def make_tree(parent, columns, widths):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, padx=6, pady=6)
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for col, w in zip(columns, widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="w" if w >= 90 else "center")
        ysb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=ysb.set)
        tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        return tree

    def ask_form(title, fields):
        """fields: [(라벨, 키, 기본값, 선택목록 or None)] -> {키: 문자열} 또는 None(취소)"""
        win = tk.Toplevel(root)
        win.title(title)
        win.transient(root)
        frm = ttk.Frame(win, padding=12)
        frm.pack(fill="both", expand=True)
        variables, result = {}, {}
        for i, (label, key, default, choices) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=i, column=0, sticky="w", pady=4, padx=(0, 10))
            var = tk.StringVar(value=str(default))
            if choices:
                widget = ttk.Combobox(frm, textvariable=var, values=choices,
                                      state="readonly", width=28)
            else:
                widget = ttk.Entry(frm, textvariable=var, width=30)
            widget.grid(row=i, column=1, pady=4)
            variables[key] = var

        def ok():
            result.update({k: v.get() for k, v in variables.items()})
            win.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=len(fields), column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="취소", command=win.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="저장", command=ok).pack(side="right")
        win.bind("<Return>", lambda e: ok())
        win.grab_set()
        win.wait_window()
        return result or None

    def selected_id():
        sel = stock_tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "품목을 먼저 선택하세요.")
            return None
        return int(sel[0])

    def item_form(title, item=None):
        def cur(key, default=""):
            return item[key] if item is not None else default
        fields = []
        if item is None:
            fields.append(("현재고(시작 수량)", "stock", 0, None))
        fields += [
            ("분류", "category", cur("category"), None),
            ("품목명", "name", cur("name"), None),
            ("사이즈", "size", cur("size"), None),
            ("안전재고 (이하면 발주대상)", "safety_stock", cur("safety_stock", DEFAULT_SAFETY), None),
            ("최대재고 (발주 목표)", "max_stock", cur("max_stock", DEFAULT_MAX), None),
            ("발주단위", "order_unit", cur("order_unit", 1), None),
            ("공급처", "supplier", cur("supplier"), None),
            ("단가(원)", "unit_cost", cur("unit_cost", 0), None),
            ("비고", "memo", cur("memo"), None),
        ]
        return ask_form(title, fields)

    # ---- 액션
    def do_add():
        f = item_form("품목 추가")
        if not f:
            return
        try:
            add_item(con, **f)
        except ValueError as e:
            messagebox.showerror(APP_TITLE, str(e))
            return
        refresh_all()

    def do_edit():
        iid = selected_id()
        if iid is None:
            return
        f = item_form("품목 설정", get_item(con, iid))
        if not f:
            return
        try:
            update_item(con, iid, **f)
        except ValueError as e:
            messagebox.showerror(APP_TITLE, str(e))
            return
        refresh_all()

    def do_movement():
        iid = selected_id()
        if iid is None:
            return
        item = get_item(con, iid)
        f = ask_form(f"입출고 기록 - {item['name']} {item['size']}".strip(), [
            ("구분", "kind", "매입", KINDS),
            ("수량 (조정은 +/- 입력)", "qty", "", None),
            ("비고", "note", "", None),
        ])
        if not f:
            return
        try:
            qty = int(f["qty"].replace(",", "").strip())
        except ValueError:
            messagebox.showerror(APP_TITLE, "수량은 숫자로 입력하세요.")
            return
        try:
            record_movement(con, iid, f["kind"], qty, f["note"].strip())
        except ValueError as e:
            messagebox.showerror(APP_TITLE, str(e))
            return
        refresh_all()

    def do_import():
        path = filedialog.askopenfilename(filetypes=[("Excel 파일", "*.xlsx")])
        if not path:
            return
        if count_items(con) and not messagebox.askyesno(
                APP_TITLE, "기존 품목과 입출고 이력을 모두 지우고\n엑셀 기준으로 다시 가져올까요?"):
            return
        try:
            n = import_xlsx(con, path, replace=True)
        except Exception as e:  # 파일 형식 오류 등 모두 안내
            messagebox.showerror(APP_TITLE, f"가져오기 실패: {e}")
            return
        messagebox.showinfo(APP_TITLE, f"{n}개 품목을 가져왔습니다.")
        refresh_all()

    def do_save_order_csv():
        path = filedialog.asksaveasfilename(defaultextension=".csv",
                                            initialfile="발주서.csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        n = export_order_csv(con, path)
        messagebox.showinfo(APP_TITLE, f"발주서 {n}건을 저장했습니다.\n{path}")

    # ---- 새로고침
    def refresh_stock(*_):
        stock_tree.delete(*stock_tree.get_children())
        for r in list_items(con, search_var.get().strip(), low_var.get()):
            st = status_of(r["stock"], r["safety_stock"])
            tag = "out" if st == "품절" else ("low" if st == "발주필요" else "")
            stock_tree.insert("", "end", iid=str(r["id"]), tags=(tag,), values=(
                r["category"], r["name"], r["size"], r["stock"], r["safety_stock"],
                r["max_stock"], r["supplier"], st))

    def refresh_order(*_):
        order_tree.delete(*order_tree.get_children())
        rows = order_suggestions(con)
        for s in rows:
            order_tree.insert("", "end", values=(
                s["supplier"] or "(미지정)", s["category"], s["name"], s["size"],
                s["stock"], s["qty"], f"{s['amount']:,}"))
        total = sum(s["amount"] for s in rows)
        order_total_var.set(f"발주 대상 {len(rows)}건 · 예상 금액 {total:,}원"
                            "  (단가 미입력 품목은 0원으로 계산)")

    def refresh_history(*_):
        hist_tree.delete(*hist_tree.get_children())
        for r in list_movements(con):
            hist_tree.insert("", "end", values=(
                r["created_at"], r["name"], r["size"], r["kind"],
                f"{r['qty']:+d}", r["stock_after"], r["note"]))

    def refresh_all():
        refresh_stock()
        refresh_order()
        refresh_history()
        total = count_items(con)
        low = sum(1 for r in list_items(con) if r["stock"] <= r["safety_stock"])
        status_var.set(f"품목 {total}개 · 발주필요 {low}개 · 상태: 품절 / 발주필요(안전재고 이하) / 정상"
                       f" · DB: {DB_PATH}")

    # ---- 재고현황 탭
    tab_stock = ttk.Frame(notebook)
    notebook.add(tab_stock, text="재고현황")
    bar = ttk.Frame(tab_stock)
    bar.pack(fill="x", padx=6, pady=6)
    search_var = tk.StringVar()
    low_var = tk.BooleanVar(value=False)
    ttk.Label(bar, text="검색").pack(side="left")
    ttk.Entry(bar, textvariable=search_var, width=28).pack(side="left", padx=4)
    ttk.Checkbutton(bar, text="발주필요만", variable=low_var,
                    command=refresh_stock).pack(side="left", padx=6)
    ttk.Button(bar, text="입출고 기록", command=do_movement).pack(side="left", padx=(16, 2))
    ttk.Button(bar, text="품목 추가", command=do_add).pack(side="left", padx=2)
    ttk.Button(bar, text="품목 설정", command=do_edit).pack(side="left", padx=2)
    ttk.Button(bar, text="엑셀 가져오기", command=do_import).pack(side="left", padx=2)
    stock_tree = make_tree(tab_stock, STOCK_COLS, STOCK_WIDTHS)
    stock_tree.tag_configure("low", background="#FFF4CC")
    stock_tree.tag_configure("out", background="#F8D7DA")
    stock_tree.bind("<Double-1>", lambda e: do_movement())
    search_var.trace_add("write", lambda *a: refresh_stock())

    # ---- 발주추천 탭
    tab_order = ttk.Frame(notebook)
    notebook.add(tab_order, text="발주추천")
    obar = ttk.Frame(tab_order)
    obar.pack(fill="x", padx=6, pady=6)
    order_total_var = tk.StringVar()
    ttk.Label(obar, textvariable=order_total_var).pack(side="left")
    ttk.Button(obar, text="발주서 CSV 저장", command=do_save_order_csv).pack(side="right", padx=2)
    ttk.Button(obar, text="새로고침", command=refresh_all).pack(side="right", padx=2)
    order_tree = make_tree(tab_order, ORDER_COLS, ORDER_WIDTHS)

    # ---- 입출고 이력 탭
    tab_hist = ttk.Frame(notebook)
    notebook.add(tab_hist, text="입출고 이력")
    hist_tree = make_tree(tab_hist, HIST_COLS, HIST_WIDTHS)

    refresh_all()
    root.mainloop()
    con.close()


# ---------------------------------------------------------------- 실행
def main(argv=None):
    ap = argparse.ArgumentParser(description=APP_TITLE)
    ap.add_argument("--import-xlsx", metavar="FILE",
                    help="재고관리 엑셀을 가져옵니다 (기존 품목/이력은 교체)")
    ap.add_argument("--order-csv", metavar="FILE",
                    help="발주 추천 목록을 CSV로 저장합니다")
    args = ap.parse_args(argv)

    if args.import_xlsx or args.order_csv:
        con = connect()
        if args.import_xlsx:
            n = import_xlsx(con, args.import_xlsx, replace=True)
            print(f"품목 {n}개 가져오기 완료 -> {DB_PATH}")
        if args.order_csv:
            n = export_order_csv(con, args.order_csv)
            print(f"발주 대상 {n}건 저장 -> {args.order_csv}")
        con.close()
        return 0

    run_gui()
    return 0


if __name__ == "__main__":
    sys.exit(main())
