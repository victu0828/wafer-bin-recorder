#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Wafer Bin 記錄工具

用途：手動記錄每片 wafer 上各顆 die 的 bin 等級，
     並自動整理成「每個 bin 有哪些 die」的統計表，方便和機台資料庫比對。

執行方式：直接雙擊本檔，或在命令列輸入  python bin_recorder.py
需求：Python 3.7 以上（使用內建的 tkinter，不需要另外安裝套件）
資料：自動存成同一個資料夾下的 bin_records.json
"""

import csv
import json
import os
import re
import sys
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, datetime
from tkinter import filedialog, messagebox, ttk

APP_TITLE = "Wafer Bin 記錄工具"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "bin_records.json")
ALL = "全部"
MAX_RANGE = 5000  # 單一範圍 (例如 1-5000) 最多允許的顆數，避免打錯字一次塞進太多

_FULLWIDTH = str.maketrans("０１２３４５６７８９，、；～－—–", "0123456789,,;~---")


# ----------------------------------------------------------------------------
# 純邏輯（不依賴視窗，方便測試）
# ----------------------------------------------------------------------------

def parse_dies(text):
    """把 '3, 5 7-9、12' 這類輸入解析成 die 編號清單。

    回傳 (dies, bad)：dies 為不重複、保持輸入順序的整數清單；bad 為看不懂的片段。
    """
    text = text.translate(_FULLWIDTH)
    text = re.sub(r"\s*([-~])\s*", r"\1", text)  # '1 - 5' 視為 '1-5'
    dies, bad, seen = [], [], set()
    for token in re.split(r"[,;\s]+", text):
        if not token:
            continue
        m = re.fullmatch(r"(\d+)[-~](\d+)", token)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            if b - a + 1 > MAX_RANGE:
                bad.append(token)
                continue
            values = range(a, b + 1)
        elif re.fullmatch(r"\d+", token):
            values = [int(token)]
        else:
            bad.append(token)
            continue
        for v in values:
            if v not in seen:
                seen.add(v)
                dies.append(v)
    return dies, bad


def parse_bin(text):
    """接受 '2'、'bin2'、'Bin 2'，回傳整數；看不懂則回傳 None。"""
    m = re.fullmatch(r"(?:bin)?\s*(\d+)", text.translate(_FULLWIDTH).strip(), re.I)
    return int(m.group(1)) if m else None


def parse_date(text):
    """接受 2026-12-10、2026/12/10、2026.12.10、20261210，回傳 'YYYY-MM-DD' 或 None。"""
    text = text.translate(_FULLWIDTH).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def natural_key(s):
    """讓 W2 排在 W10 前面的排序鍵。"""
    return [(0, int(p)) if p.isdigit() else (1, p.lower()) for p in re.split(r"(\d+)", str(s)) if p]


def build_summary(records, wafer=None):
    """整理成 [(wafer, bin, [die...]), ...]，依 wafer、bin 排序，die 由小到大。"""
    groups = {}
    for r in records:
        if wafer is not None and r["wafer"] != wafer:
            continue
        groups.setdefault((r["wafer"], r["bin"]), []).append(r["die"])
    keys = sorted(groups, key=lambda k: (natural_key(k[0]), k[1]))
    return [(w, b, sorted(groups[(w, b)])) for w, b in keys]


def load_records(path=DATA_FILE):
    if not os.path.exists(path):
        return []
    with open(path, "r", encoding="utf-8") as f:
        raw = json.load(f)
    records = []
    for r in raw.get("records", []):
        records.append({
            "date": str(r["date"]),
            "wafer": str(r["wafer"]),
            "die": int(r["die"]),
            "bin": int(r["bin"]),
        })
    return records


def save_records(records, path=DATA_FILE):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"version": 1, "records": records}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)  # 先寫暫存檔再取代，避免寫到一半當機把資料弄壞


# ----------------------------------------------------------------------------
# 視窗
# ----------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1280x720")
        self.minsize(900, 520)

        self.records = []
        self.sort_col = "wafer"
        self.sort_desc = False
        self.summary_rows = {}  # Treeview iid -> (wafer, bin, dies)
        self.font_size = 11

        self._setup_style()
        self._build_ui()
        self._load()
        self._refresh()
        self.ent_wafer.focus_set()

    # ---- 外觀 ---------------------------------------------------------------

    def _setup_style(self):
        self.style = ttk.Style(self)
        families = set(tkfont.families(self))
        family = None
        for name in ("Microsoft JhengHei UI", "Microsoft JhengHei", "PingFang TC", "Noto Sans CJK TC"):
            if name in families:
                family = name
                break
        self.fonts = [tkfont.nametofont(n) for n in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont")]
        for f in self.fonts:
            if family:
                f.configure(family=family)
        self.bold_font = tkfont.nametofont("TkDefaultFont").copy()
        self.bold_font.configure(weight="bold")
        self.option_add("*TCombobox*Listbox.font", "TkDefaultFont")

        # Tk 8.6.9 的 Treeview 列底色不生效問題的修正
        def fixed_map(option):
            return [e for e in self.style.map("Treeview", query_opt=option)
                    if e[:2] != ("!disabled", "!selected")]
        self.style.map("Treeview", foreground=fixed_map("foreground"), background=fixed_map("background"))

        self._apply_font_size()

    def _apply_font_size(self):
        for f in self.fonts:
            f.configure(size=self.font_size)
        self.bold_font.configure(size=self.font_size)
        row_h = tkfont.nametofont("TkDefaultFont").metrics("linespace") + 10
        self.style.configure("Treeview", rowheight=row_h)
        self.style.configure("Treeview.Heading", font=self.bold_font)
        self.style.configure("Add.TButton", font=self.bold_font)
        self._apply_column_widths()

    def _apply_column_widths(self):
        """欄寬跟著字體大小算，放大字體時內容才不會被切掉。"""
        if not hasattr(self, "tree_rec"):
            return
        m = self.bold_font.measure
        w_date = m("2026-12-10") + 28
        w_num = m("Bin 888") + 28
        w_wafer = m("WAFER-ID-000") + 28
        w_small = m("Bin ▼") + 30
        for tree, col, width, stretch in (
            (self.tree_sum, "wafer", w_wafer, False),
            (self.tree_sum, "bin", w_num, False),
            (self.tree_sum, "count", w_num, False),
            (self.tree_sum, "dies", m("0") * 40, True),
            (self.tree_rec, "date", w_date, False),
            (self.tree_rec, "wafer", w_wafer, True),
            (self.tree_rec, "die", w_small, False),
            (self.tree_rec, "bin", w_small, False),
        ):
            tree.column(col, width=width, minwidth=width if not stretch else 60, stretch=stretch)

    def _zoom(self, delta):
        self.font_size = max(8, min(28, self.font_size + delta))
        self._apply_font_size()

    # ---- 版面 ---------------------------------------------------------------

    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)  # 中間的表格區跟著視窗縮放

        # 輸入列
        box = ttk.LabelFrame(self, text="新增記錄", padding=8)
        box.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        box.columnconfigure(6, weight=1)  # Die 輸入欄跟著視窗變寬

        self.var_date = tk.StringVar(value=date.today().isoformat())
        self.var_wafer = tk.StringVar()
        self.var_bin = tk.StringVar()
        self.var_dies = tk.StringVar()

        ttk.Label(box, text="日期").grid(row=0, column=0, sticky="w", padx=(0, 4))
        self.ent_date = ttk.Entry(box, textvariable=self.var_date, width=11)
        self.ent_date.grid(row=0, column=1, padx=(0, 12))

        ttk.Label(box, text="Wafer ID").grid(row=0, column=2, padx=(0, 4))
        self.ent_wafer = ttk.Combobox(box, textvariable=self.var_wafer, width=18)
        self.ent_wafer.grid(row=0, column=3, padx=(0, 12))

        ttk.Label(box, text="Bin").grid(row=0, column=4, padx=(0, 4))
        self.ent_bin = ttk.Entry(box, textvariable=self.var_bin, width=6)
        self.ent_bin.grid(row=0, column=5, sticky="w")

        ttk.Label(box, text="Die 編號").grid(row=1, column=0, sticky="w", padx=(0, 4), pady=(8, 0))
        self.ent_dies = ttk.Entry(box, textvariable=self.var_dies)
        self.ent_dies.grid(row=1, column=1, columnspan=6, sticky="ew", padx=(0, 8), pady=(8, 0))

        ttk.Button(box, text="新增 (Enter)", style="Add.TButton", command=self._add) \
            .grid(row=1, column=7, pady=(8, 0))

        ttk.Label(
            box, foreground="#555555",
            text="Die 可一次輸入多顆：用逗號或空白分隔，連續編號可寫成 1-5。例如  3, 5, 7-9, 12",
        ).grid(row=2, column=0, columnspan=8, sticky="w", pady=(6, 0))

        for w in (self.ent_date, self.ent_wafer, self.ent_bin, self.ent_dies):
            w.bind("<Return>", lambda e: self._add())

        # 工具列
        bar = ttk.Frame(self, padding=(10, 2))
        bar.grid(row=1, column=0, sticky="ew")
        bar.columnconfigure(2, weight=1)

        ttk.Label(bar, text="顯示 Wafer").grid(row=0, column=0, padx=(0, 4))
        self.var_filter = tk.StringVar(value=ALL)
        self.cmb_filter = ttk.Combobox(bar, textvariable=self.var_filter, state="readonly", width=18)
        self.cmb_filter.grid(row=0, column=1)
        self.cmb_filter.bind("<<ComboboxSelected>>", lambda e: self._refresh())
        ttk.Button(bar, text="刪除整片 Wafer", command=self._delete_wafer).grid(row=0, column=2, sticky="w", padx=8)

        right = ttk.Frame(bar)
        right.grid(row=0, column=3, sticky="e")
        ttk.Button(right, text="匯出統計 CSV", command=self._export_summary).pack(side="left", padx=2)
        ttk.Button(right, text="匯出明細 CSV", command=self._export_detail).pack(side="left", padx=2)
        ttk.Button(right, text="A-", width=3, command=lambda: self._zoom(-1)).pack(side="left", padx=(12, 2))
        ttk.Button(right, text="A+", width=3, command=lambda: self._zoom(1)).pack(side="left", padx=2)

        # 中間：左邊統計表、右邊明細表，中間的分隔線可以拖
        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.grid(row=2, column=0, sticky="nsew", padx=10, pady=4)

        left = ttk.LabelFrame(paned, text="Bin 統計（每個 Bin 有哪些 Die）", padding=6)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=3)
        left.rowconfigure(2, weight=1)

        self.tree_sum = ttk.Treeview(left, columns=("wafer", "bin", "count", "dies"),
                                     show="headings", selectmode="browse")
        for col, text, width, anchor, stretch in (
            ("wafer", "Wafer ID", 130, "w", False),
            ("bin", "Bin", 70, "center", False),
            ("count", "數量", 70, "center", False),
            ("dies", "Die 編號", 400, "w", True),
        ):
            self.tree_sum.heading(col, text=text, anchor=anchor)
            self.tree_sum.column(col, width=width, minwidth=50, anchor=anchor, stretch=stretch)
        self.tree_sum.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree_sum.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree_sum.configure(yscrollcommand=sb.set)
        self.tree_sum.tag_configure("g0", background="#ffffff")
        self.tree_sum.tag_configure("g1", background="#eef4fb")
        self.tree_sum.tag_configure("total", background="#dfe6ee", font=self.bold_font)
        self.tree_sum.bind("<<TreeviewSelect>>", lambda e: self._show_selected_summary())

        head = ttk.Frame(left)
        head.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 2))
        head.columnconfigure(0, weight=1)
        self.lbl_sel = ttk.Label(head, text="點一下上面的列，這裡會列出完整的 Die 清單", font=self.bold_font)
        self.lbl_sel.grid(row=0, column=0, sticky="w")
        ttk.Button(head, text="複製 Die 清單", command=self._copy_dies).grid(row=0, column=1)

        self.txt_dies = tk.Text(left, height=4, wrap="word", state="disabled",
                                font="TkTextFont", relief="solid", borderwidth=1, padx=6, pady=4)
        self.txt_dies.grid(row=2, column=0, sticky="nsew")
        sb2 = ttk.Scrollbar(left, orient="vertical", command=self.txt_dies.yview)
        sb2.grid(row=2, column=1, sticky="ns")
        self.txt_dies.configure(yscrollcommand=sb2.set)

        rightf = ttk.LabelFrame(paned, text="明細（點欄位名稱可排序）", padding=6)
        rightf.columnconfigure(0, weight=1)
        rightf.rowconfigure(0, weight=1)

        self.tree_rec = ttk.Treeview(rightf, columns=("date", "wafer", "die", "bin"),
                                     show="headings", selectmode="extended")
        for col, text, width, anchor in (
            ("date", "日期", 110, "center"),
            ("wafer", "Wafer ID", 130, "w"),
            ("die", "Die", 70, "center"),
            ("bin", "Bin", 70, "center"),
        ):
            self.tree_rec.heading(col, text=text, anchor=anchor, command=lambda c=col: self._sort_by(c))
            self.tree_rec.column(col, width=width, minwidth=50, anchor=anchor)
        self.tree_rec.grid(row=0, column=0, sticky="nsew")
        sb3 = ttk.Scrollbar(rightf, orient="vertical", command=self.tree_rec.yview)
        sb3.grid(row=0, column=1, sticky="ns")
        self.tree_rec.configure(yscrollcommand=sb3.set)
        self.tree_rec.tag_configure("odd", background="#f5f7fa")
        self.tree_rec.bind("<Delete>", lambda e: self._delete_selected())
        ttk.Button(rightf, text="刪除選取的明細 (Delete)", command=self._delete_selected) \
            .grid(row=1, column=0, columnspan=2, sticky="e", pady=(6, 0))

        # 視窗縮放時由左邊的統計表吸收寬度變化，右邊明細維持剛好放得下四個欄位
        paned.add(left, weight=1)
        paned.add(rightf, weight=0)

        # 狀態列
        self.var_status = tk.StringVar()
        ttk.Label(self, textvariable=self.var_status, relief="sunken", anchor="w", padding=(8, 3)) \
            .grid(row=3, column=0, sticky="ew")

        self._apply_column_widths()

        self.bind("<Control-plus>", lambda e: self._zoom(1))
        self.bind("<Control-equal>", lambda e: self._zoom(1))
        self.bind("<Control-minus>", lambda e: self._zoom(-1))

    # ---- 資料存取 -----------------------------------------------------------

    def _load(self):
        try:
            self.records = load_records()
        except Exception as exc:  # 檔案壞掉時不要直接覆蓋，先留一份備份
            backup = DATA_FILE + datetime.now().strftime(".壞檔_%Y%m%d_%H%M%S")
            try:
                os.replace(DATA_FILE, backup)
            except OSError:
                backup = "(備份失敗)"
            messagebox.showwarning(
                APP_TITLE,
                "讀取資料檔失敗，已改用空白資料開始。\n\n原因：%s\n原檔已另存為：\n%s" % (exc, backup))
            self.records = []

    def _save(self):
        try:
            save_records(self.records)
            return True
        except OSError as exc:
            messagebox.showerror(APP_TITLE, "存檔失敗：%s\n\n資料檔位置：%s" % (exc, DATA_FILE))
            return False

    def _wafers(self):
        return sorted({r["wafer"] for r in self.records}, key=natural_key)

    def _current_filter(self):
        v = self.var_filter.get()
        return None if v == ALL else v

    # ---- 新增 ---------------------------------------------------------------

    def _add(self):
        d = parse_date(self.var_date.get())
        if d is None:
            messagebox.showwarning(APP_TITLE, "日期格式看不懂，請用 2026-12-10 這種格式。")
            self.ent_date.focus_set()
            return

        wafer = self.var_wafer.get().strip()
        if not wafer:
            messagebox.showwarning(APP_TITLE, "請輸入 Wafer ID。")
            self.ent_wafer.focus_set()
            return
        for existing in self._wafers():  # 大小寫不同視為同一片，沿用原本的寫法
            if existing.lower() == wafer.lower():
                wafer = existing
                break

        bin_no = parse_bin(self.var_bin.get())
        if bin_no is None:
            messagebox.showwarning(APP_TITLE, "Bin 請輸入數字，例如 2。")
            self.ent_bin.focus_set()
            return

        dies, bad = parse_dies(self.var_dies.get())
        if bad:
            messagebox.showwarning(
                APP_TITLE,
                "下面這些看不懂，請修正後再新增（沒有任何資料被寫入）：\n\n" + "、".join(bad[:20]))
            self.ent_dies.focus_set()
            return
        if not dies:
            messagebox.showwarning(APP_TITLE, "請輸入至少一個 Die 編號。")
            self.ent_dies.focus_set()
            return

        index = {(r["wafer"], r["die"]): r for r in self.records}
        new, same, conflict = [], [], []
        for die in dies:
            r = index.get((wafer, die))
            if r is None:
                new.append(die)
            elif r["bin"] == bin_no:
                same.append(die)
            else:
                conflict.append(r)

        overwrite = False
        if conflict:
            lines = ["Die %d：目前是 Bin %d" % (r["die"], r["bin"]) for r in conflict[:15]]
            if len(conflict) > 15:
                lines.append("...另外還有 %d 顆" % (len(conflict) - 15))
            ans = messagebox.askyesnocancel(
                APP_TITLE,
                "Wafer %s 有 %d 顆 die 已經記錄成別的 bin：\n\n%s\n\n"
                "要把它們改成 Bin %d 嗎？\n\n"
                "是：改成 Bin %d\n否：這幾顆維持原樣，其他照常新增\n取消：全部都不要新增"
                % (wafer, len(conflict), "\n".join(lines), bin_no, bin_no))
            if ans is None:
                return
            overwrite = ans

        for die in new:
            self.records.append({"date": d, "wafer": wafer, "die": die, "bin": bin_no})
        updated = 0
        if overwrite:
            for r in conflict:
                r["bin"] = bin_no
                r["date"] = d
                updated += 1

        if not self._save():
            return

        parts = ["Wafer %s / Bin %d：新增 %d 顆" % (wafer, bin_no, len(new))]
        if updated:
            parts.append("改 bin %d 顆" % updated)
        if conflict and not overwrite:
            parts.append("維持原 bin %d 顆" % len(conflict))
        if same:
            parts.append("已存在略過 %d 顆" % len(same))

        if self._current_filter() not in (None, wafer):
            self.var_filter.set(wafer)
        self.var_date.set(d)
        self.var_wafer.set(wafer)
        self.var_dies.set("")
        self._refresh(select=(wafer, bin_no))
        self.var_status.set("，".join(parts))
        self.ent_dies.focus_set()

    # ---- 刪除 ---------------------------------------------------------------

    def _delete_selected(self):
        sel = self.tree_rec.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "請先在右邊的明細表選取要刪除的列（可按住 Ctrl 或 Shift 多選）。")
            return
        keys = set()
        for iid in sel:
            v = self.tree_rec.item(iid, "values")
            keys.add((str(v[1]), int(v[2])))
        if not messagebox.askyesno(APP_TITLE, "確定要刪除選取的 %d 筆記錄嗎？" % len(keys)):
            return
        self.records = [r for r in self.records if (r["wafer"], r["die"]) not in keys]
        if self._save():
            self._refresh()
            self.var_status.set("已刪除 %d 筆" % len(keys))

    def _delete_wafer(self):
        wafer = self._current_filter()
        if wafer is None:
            messagebox.showinfo(APP_TITLE, "請先在「顯示 Wafer」選一片 wafer，再按這個按鈕。")
            return
        n = sum(1 for r in self.records if r["wafer"] == wafer)
        if not messagebox.askyesno(APP_TITLE, "確定要刪除 Wafer %s 的全部 %d 筆記錄嗎？\n這個動作無法復原。" % (wafer, n)):
            return
        self.records = [r for r in self.records if r["wafer"] != wafer]
        if self._save():
            self.var_filter.set(ALL)
            self._refresh()
            self.var_status.set("已刪除 Wafer %s（%d 筆）" % (wafer, n))

    # ---- 顯示 ---------------------------------------------------------------

    def _sort_by(self, col):
        if self.sort_col == col:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col, self.sort_desc = col, False
        self._refresh_records()

    def _refresh(self, select=None):
        wafers = self._wafers()
        self.ent_wafer["values"] = wafers
        self.cmb_filter["values"] = [ALL] + wafers
        if self.var_filter.get() not in [ALL] + wafers:
            self.var_filter.set(ALL)
        self._refresh_summary(select)
        self._refresh_records()
        shown = self._current_filter()
        n = sum(1 for r in self.records if shown is None or r["wafer"] == shown)
        self.var_status.set("共 %d 片 wafer、%d 筆記錄；目前顯示 %d 筆。資料檔：%s"
                            % (len(wafers), len(self.records), n, DATA_FILE))

    def _refresh_summary(self, select=None):
        if select is None:  # 重新整理後盡量維持原本選取的那一列
            cur = self.tree_sum.selection()
            if cur and cur[0] in self.summary_rows:
                select = self.summary_rows[cur[0]][:2]
        self.tree_sum.delete(*self.tree_sum.get_children())
        self.summary_rows = {}
        rows = build_summary(self.records, self._current_filter())
        target = None
        group = -1
        i = 0
        while i < len(rows):
            wafer = rows[i][0]
            group += 1
            tag = "g%d" % (group % 2)
            total = 0
            while i < len(rows) and rows[i][0] == wafer:
                _, b, dies = rows[i]
                iid = self.tree_sum.insert(
                    "", "end", tags=(tag,),
                    values=(wafer, "Bin %d" % b, len(dies), ", ".join(map(str, dies))))
                self.summary_rows[iid] = (wafer, b, dies)
                if select == (wafer, b):
                    target = iid
                total += len(dies)
                i += 1
            self.tree_sum.insert("", "end", tags=("total",), values=(wafer, "合計", total, ""))
        if target:
            self.tree_sum.selection_set(target)
            self.tree_sum.see(target)
        self._show_selected_summary()

    def _refresh_records(self):
        self.tree_rec.delete(*self.tree_rec.get_children())
        shown = self._current_filter()
        rows = [r for r in self.records if shown is None or r["wafer"] == shown]
        rows.sort(key=lambda r: (natural_key(r["wafer"]), r["die"]))
        keyfn = {
            "date": lambda r: r["date"],
            "wafer": lambda r: natural_key(r["wafer"]),
            "die": lambda r: r["die"],
            "bin": lambda r: r["bin"],
        }[self.sort_col]
        rows.sort(key=keyfn, reverse=self.sort_desc)  # 穩定排序：同值時維持 wafer、die 順序
        for n, r in enumerate(rows):
            self.tree_rec.insert("", "end", tags=(("odd",) if n % 2 else ()),
                                 values=(r["date"], r["wafer"], r["die"], r["bin"]))
        names = {"date": "日期", "wafer": "Wafer ID", "die": "Die", "bin": "Bin"}
        for col, text in names.items():
            mark = (" ▼" if self.sort_desc else " ▲") if col == self.sort_col else ""
            self.tree_rec.heading(col, text=text + mark)

    def _selected_summary(self):
        sel = self.tree_sum.selection()
        return self.summary_rows.get(sel[0]) if sel else None

    def _show_selected_summary(self):
        row = self._selected_summary()
        if row:
            wafer, b, dies = row
            title = "Wafer %s　Bin %d　共 %d 顆" % (wafer, b, len(dies))
            body = ", ".join(map(str, dies))
        else:
            title = "點一下上面的列，這裡會列出完整的 Die 清單"
            body = ""
        self.lbl_sel.configure(text=title)
        self.txt_dies.configure(state="normal")
        self.txt_dies.delete("1.0", "end")
        self.txt_dies.insert("1.0", body)
        self.txt_dies.configure(state="disabled")

    def _copy_dies(self):
        row = self._selected_summary()
        if not row:
            messagebox.showinfo(APP_TITLE, "請先在統計表點選一個 Bin 的列。")
            return
        self.clipboard_clear()
        self.clipboard_append(", ".join(map(str, row[2])))
        self.var_status.set("已複製 Wafer %s / Bin %d 的 %d 顆 die 編號" % (row[0], row[1], len(row[2])))

    # ---- 匯出 ---------------------------------------------------------------

    def _ask_csv_path(self, kind):
        shown = self._current_filter()
        name = "bin_%s_%s_%s.csv" % (kind, re.sub(r"[^\w.-]+", "_", shown) if shown else "all",
                                     date.today().strftime("%Y%m%d"))
        return filedialog.asksaveasfilename(
            parent=self, title="匯出 CSV", initialdir=BASE_DIR, initialfile=name,
            defaultextension=".csv", filetypes=[("CSV 檔", "*.csv")])

    def _write_csv(self, path, header, rows):
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:  # utf-8-sig 讓 Excel 直接開不會亂碼
                w = csv.writer(f)
                w.writerow(header)
                w.writerows(rows)
        except OSError as exc:
            messagebox.showerror(APP_TITLE, "匯出失敗：%s\n（檔案如果正在 Excel 開著，請先關掉）" % exc)
            return
        self.var_status.set("已匯出 %d 列到 %s" % (len(rows), path))

    def _export_summary(self):
        rows = [(w, b, len(dies), ", ".join(map(str, dies)))
                for w, b, dies in build_summary(self.records, self._current_filter())]
        if not rows:
            messagebox.showinfo(APP_TITLE, "目前沒有資料可以匯出。")
            return
        path = self._ask_csv_path("summary")
        if path:
            self._write_csv(path, ("Wafer ID", "Bin", "數量", "Die 編號"), rows)

    def _export_detail(self):
        shown = self._current_filter()
        recs = [r for r in self.records if shown is None or r["wafer"] == shown]
        recs.sort(key=lambda r: (natural_key(r["wafer"]), r["die"]))
        if not recs:
            messagebox.showinfo(APP_TITLE, "目前沒有資料可以匯出。")
            return
        path = self._ask_csv_path("detail")
        if path:
            self._write_csv(path, ("日期", "Wafer ID", "Die", "Bin"),
                            [(r["date"], r["wafer"], r["die"], r["bin"]) for r in recs])


def main():
    if sys.platform == "win32":  # 高解析度螢幕上字才不會糊
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()
