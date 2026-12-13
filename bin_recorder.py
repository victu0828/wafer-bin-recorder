#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Wafer Bin 記錄工具 v2

用途：手動記錄每片 wafer 在哪一台 Tool、哪一天量測時，各顆 die 的 bin 等級，
     並自動整理成「每個 bin 有哪些 die」的統計表，方便和機台資料庫比對。

執行方式：雙擊 run_bin_recorder.bat（會自動找 Python），或  python bin_recorder.py
需求：Python 3.7 以上、內建的 tkinter（不需要另外安裝套件）
資料：自動存成同一個資料夾下的 bin_records.json（可直接沿用 v1 的資料檔）

v2 和 v1 的差別：
  * 每筆記錄多一個 Tool 編號
  * 「日期 + Tool + Wafer」視為一次獨立的量測，同一片 wafer 可以在不同機台、不同日期各記一次
  * 匯出 CSV 多一種「Bin 數量表」：日期、Tool、Wafer ID、Bin、數量
"""

import csv
import json
import os
import re
import sys
import traceback
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

APP_VERSION = "v2"
APP_TITLE = "Wafer Bin 記錄工具 " + APP_VERSION
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "bin_records.json")
ERROR_LOG = os.path.join(BASE_DIR, "bin_recorder_error.log")
ALL = "全部"
NO_TOOL = "(未填)"  # v1 舊資料沒有 Tool 編號時的顯示文字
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


def run_key(r):
    """一次量測 = 日期 + Tool + Wafer。"""
    return (r["date"], r["tool"], r["wafer"])


def run_sort_key(run):
    return (run[0], natural_key(run[1]), natural_key(run[2]))


def tool_text(tool):
    return tool if tool else NO_TOOL


def build_summary(records):
    """整理成 [(date, tool, wafer, bin, [die...]), ...]。

    依日期、Tool、Wafer、Bin 排序，die 由小到大。
    """
    groups = {}
    for r in records:
        groups.setdefault(run_key(r) + (r["bin"],), []).append(r["die"])
    keys = sorted(groups, key=lambda k: run_sort_key(k[:3]) + (k[3],))
    return [k + (sorted(groups[k]),) for k in keys]


def load_records(path=DATA_FILE):
    """讀取資料檔。v1 的檔案沒有 tool 欄位，讀進來時 tool 會是空字串。"""
    if not os.path.exists(path):
        return []
    with open(path, "r", encoding="utf-8") as f:
        raw = json.load(f)
    records = []
    for r in raw.get("records", []):
        records.append({
            "date": str(r["date"]),
            "tool": str(r.get("tool", "")),
            "wafer": str(r["wafer"]),
            "die": int(r["die"]),
            "bin": int(r["bin"]),
        })
    return records


def save_records(records, path=DATA_FILE):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"version": 2, "records": records}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)  # 先寫暫存檔再取代，避免寫到一半當機把資料弄壞


def match_existing(value, existing):
    """大小寫不同視為同一個，沿用原本已經存在的寫法。"""
    for e in existing:
        if e.lower() == value.lower():
            return e
    return value


# ----------------------------------------------------------------------------
# 視窗
# ----------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1400x780")
        self.minsize(1100, 600)

        self.records = []
        self.sort_col = "date"
        self.sort_desc = False
        self.sum_runs = {}  # 統計表 iid -> (date, tool, wafer)
        self.sum_bins = {}  # 統計表 iid -> (bin, dies)
        self.font_size = 11

        self._setup_style()
        self._build_ui()
        self._load()
        if self.records:  # 預設帶入上次用的 Tool
            self.var_tool.set(self.records[-1]["tool"])
        self._refresh()
        (self.ent_wafer if self.var_tool.get() else self.ent_tool).focus_set()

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
        w_date = m("2026-12-10") + 22
        w_tool = m("TOOL-00") + 22
        w_wafer = m("WAFER-00") + 22
        w_small = m("Bin ▼") + 24
        self.tree_sum.column("#0", width=m("2026-12-10　TOOL-00　WAFER-00") + 44, minwidth=120, stretch=False)
        self.tree_sum.column("count", width=m("數量") + 30, minwidth=50, stretch=False)
        self.tree_sum.column("dies", width=m("0") * 40, minwidth=60, stretch=True)
        for col, width, stretch in (
            ("date", w_date, False), ("tool", w_tool, False), ("wafer", w_wafer, True),
            ("die", w_small, False), ("bin", w_small, False),
        ):
            self.tree_rec.column(col, width=width, minwidth=width if not stretch else 60, stretch=stretch)

    def _zoom(self, delta):
        self.font_size = max(8, min(28, self.font_size + delta))
        self._apply_font_size()
        self.after_idle(self._fit_detail_pane)

    def _fit_detail_pane(self):
        """字體變大或變小後，把分隔線移到右邊明細表剛好放得下所有欄位的位置。"""
        self.update_idletasks()
        need = sum(int(self.tree_rec.column(c, "width")) for c in self.rec_names) + 70
        total = self.paned.winfo_width()
        if total > need + 200:
            self.paned.sashpos(0, total - need)

    # ---- 版面 ---------------------------------------------------------------

    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)  # 中間的表格區跟著視窗縮放

        # 輸入列
        box = ttk.LabelFrame(self, text="新增記錄", padding=8)
        box.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        box.columnconfigure(8, weight=1)  # Die 輸入欄跟著視窗變寬

        self.var_date = tk.StringVar(value=date.today().isoformat())
        self.var_tool = tk.StringVar()
        self.var_wafer = tk.StringVar()
        self.var_bin = tk.StringVar()
        self.var_dies = tk.StringVar()

        ttk.Label(box, text="日期").grid(row=0, column=0, sticky="w", padx=(0, 4))
        self.ent_date = ttk.Entry(box, textvariable=self.var_date, width=11)
        self.ent_date.grid(row=0, column=1, padx=(0, 12))

        ttk.Label(box, text="Tool 編號").grid(row=0, column=2, padx=(0, 4))
        self.ent_tool = ttk.Combobox(box, textvariable=self.var_tool, width=14)
        self.ent_tool.grid(row=0, column=3, padx=(0, 12))

        ttk.Label(box, text="Wafer ID").grid(row=0, column=4, padx=(0, 4))
        self.ent_wafer = ttk.Combobox(box, textvariable=self.var_wafer, width=18)
        self.ent_wafer.grid(row=0, column=5, padx=(0, 12))

        ttk.Label(box, text="Bin").grid(row=0, column=6, padx=(0, 4))
        self.ent_bin = ttk.Entry(box, textvariable=self.var_bin, width=6)
        self.ent_bin.grid(row=0, column=7, sticky="w")

        ttk.Label(box, text="Die 編號").grid(row=1, column=0, sticky="w", padx=(0, 4), pady=(8, 0))
        self.ent_dies = ttk.Entry(box, textvariable=self.var_dies)
        self.ent_dies.grid(row=1, column=1, columnspan=8, sticky="ew", padx=(0, 8), pady=(8, 0))

        ttk.Button(box, text="新增 (Enter)", style="Add.TButton", command=self._add) \
            .grid(row=1, column=9, pady=(8, 0))

        ttk.Label(
            box, foreground="#555555",
            text="Die 可一次輸入多顆：用逗號或空白分隔，連續編號可寫成 1-5。例如  3, 5, 7-9, 12",
        ).grid(row=2, column=0, columnspan=10, sticky="w", pady=(6, 0))

        for w in (self.ent_date, self.ent_tool, self.ent_wafer, self.ent_bin, self.ent_dies):
            w.bind("<Return>", lambda e: self._add())

        # 工具列：篩選 + 匯出
        bar = ttk.Frame(self, padding=(10, 2))
        bar.grid(row=1, column=0, sticky="ew")
        bar.columnconfigure(8, weight=1)

        ttk.Label(bar, text="篩選　日期").grid(row=0, column=0, padx=(0, 4))
        self.var_f_date = tk.StringVar(value=ALL)
        self.cmb_f_date = ttk.Combobox(bar, textvariable=self.var_f_date, state="readonly", width=11)
        self.cmb_f_date.grid(row=0, column=1, padx=(0, 10))

        ttk.Label(bar, text="Tool").grid(row=0, column=2, padx=(0, 4))
        self.var_f_tool = tk.StringVar(value=ALL)
        self.cmb_f_tool = ttk.Combobox(bar, textvariable=self.var_f_tool, state="readonly", width=12)
        self.cmb_f_tool.grid(row=0, column=3, padx=(0, 10))

        ttk.Label(bar, text="Wafer").grid(row=0, column=4, padx=(0, 4))
        self.var_f_wafer = tk.StringVar(value=ALL)
        self.cmb_f_wafer = ttk.Combobox(bar, textvariable=self.var_f_wafer, state="readonly", width=14)
        self.cmb_f_wafer.grid(row=0, column=5, padx=(0, 10))

        for cmb in (self.cmb_f_date, self.cmb_f_tool, self.cmb_f_wafer):
            cmb.bind("<<ComboboxSelected>>", lambda e: self._refresh())
        ttk.Button(bar, text="清除篩選", command=self._clear_filters).grid(row=0, column=6)

        right = ttk.Frame(bar)
        right.grid(row=0, column=9, sticky="e")
        mb = ttk.Menubutton(right, text="匯出 CSV ▾")
        menu = tk.Menu(mb, tearoff=False)
        menu.add_command(label="Bin 數量表（日期、Tool、Wafer ID、Bin、數量）", command=self._export_counts)
        menu.add_command(label="Bin 統計表（多一欄 Die 編號清單）", command=self._export_summary)
        menu.add_command(label="明細（每顆 die 一列）", command=self._export_detail)
        mb["menu"] = menu
        mb.pack(side="left", padx=2)
        ttk.Button(right, text="A-", width=3, command=lambda: self._zoom(-1)).pack(side="left", padx=(12, 2))
        ttk.Button(right, text="A+", width=3, command=lambda: self._zoom(1)).pack(side="left", padx=2)

        # 中間：左邊統計表、右邊明細表，中間的分隔線可以拖
        paned = self.paned = ttk.PanedWindow(self, orient="horizontal")
        paned.grid(row=2, column=0, sticky="nsew", padx=10, pady=4)

        left = ttk.LabelFrame(paned, text="Bin 統計（每次量測的每個 Bin 有哪些 Die）", padding=6)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=3)
        left.rowconfigure(2, weight=1)  # 列 0 統計表、列 1 標題、列 2 Die 清單、列 3 按鈕

        self.tree_sum = ttk.Treeview(left, columns=("count", "dies"), show="tree headings", selectmode="browse")
        self.tree_sum.heading("#0", text="日期　Tool　Wafer ID  /  Bin", anchor="w")
        self.tree_sum.heading("count", text="數量", anchor="center")
        self.tree_sum.heading("dies", text="Die 編號", anchor="w")
        self.tree_sum.column("count", anchor="center")
        self.tree_sum.column("dies", anchor="w")
        self.tree_sum.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree_sum.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree_sum.configure(yscrollcommand=sb.set)
        self.tree_sum.tag_configure("run", background="#dfe6ee", font=self.bold_font)
        self.tree_sum.tag_configure("bin", background="#ffffff")
        self.tree_sum.bind("<<TreeviewSelect>>", lambda e: self._show_selected_summary())

        self.lbl_sel = ttk.Label(left, font=self.bold_font)
        self.lbl_sel.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 2))

        btns = ttk.Frame(left)
        btns.grid(row=3, column=0, columnspan=2, sticky="e", pady=(6, 0))
        ttk.Button(btns, text="複製 Die 清單", command=self._copy_dies).pack(side="left", padx=2)
        ttk.Button(btns, text="修改 Tool 編號", command=self._rename_tool).pack(side="left", padx=2)
        ttk.Button(btns, text="刪除這次量測", command=self._delete_run).pack(side="left", padx=2)

        self.txt_dies = tk.Text(left, height=4, wrap="word", state="disabled",
                                font="TkTextFont", relief="solid", borderwidth=1, padx=6, pady=4)
        self.txt_dies.grid(row=2, column=0, sticky="nsew")
        sb2 = ttk.Scrollbar(left, orient="vertical", command=self.txt_dies.yview)
        sb2.grid(row=2, column=1, sticky="ns")
        self.txt_dies.configure(yscrollcommand=sb2.set)

        rightf = ttk.LabelFrame(paned, text="明細（點欄位名稱可排序）", padding=6)
        rightf.columnconfigure(0, weight=1)
        rightf.rowconfigure(0, weight=1)

        self.rec_names = {"date": "日期", "tool": "Tool", "wafer": "Wafer ID", "die": "Die", "bin": "Bin"}
        self.tree_rec = ttk.Treeview(rightf, columns=tuple(self.rec_names), show="headings", selectmode="extended")
        for col, text in self.rec_names.items():
            anchor = "w" if col in ("tool", "wafer") else "center"
            self.tree_rec.heading(col, text=text, anchor=anchor, command=lambda c=col: self._sort_by(c))
            self.tree_rec.column(col, anchor=anchor)
        self.tree_rec.grid(row=0, column=0, sticky="nsew")
        sb3 = ttk.Scrollbar(rightf, orient="vertical", command=self.tree_rec.yview)
        sb3.grid(row=0, column=1, sticky="ns")
        self.tree_rec.configure(yscrollcommand=sb3.set)
        self.tree_rec.tag_configure("odd", background="#f5f7fa")
        self.tree_rec.bind("<Delete>", lambda e: self._delete_selected())
        ttk.Button(rightf, text="刪除選取的明細 (Delete)", command=self._delete_selected) \
            .grid(row=1, column=0, columnspan=2, sticky="e", pady=(6, 0))

        # 視窗縮放時由左邊的統計表吸收寬度變化，右邊明細維持剛好放得下所有欄位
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
            backup = DATA_FILE + datetime.now().strftime(".bad_%Y%m%d_%H%M%S")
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

    def _tools(self):
        return sorted({r["tool"] for r in self.records if r["tool"]}, key=natural_key)

    def _wafers(self):
        return sorted({r["wafer"] for r in self.records}, key=natural_key)

    def _dates(self):
        return sorted({r["date"] for r in self.records}, reverse=True)

    def _shown(self):
        """目前篩選條件下要顯示的記錄。"""
        fd, ft, fw = self.var_f_date.get(), self.var_f_tool.get(), self.var_f_wafer.get()
        return [r for r in self.records
                if (fd == ALL or r["date"] == fd)
                and (ft == ALL or tool_text(r["tool"]) == ft)
                and (fw == ALL or r["wafer"] == fw)]

    def _clear_filters(self):
        for v in (self.var_f_date, self.var_f_tool, self.var_f_wafer):
            v.set(ALL)
        self._refresh()

    # ---- 新增 ---------------------------------------------------------------

    def _add(self):
        d = parse_date(self.var_date.get())
        if d is None:
            messagebox.showwarning(APP_TITLE, "日期格式看不懂，請用 2026-12-10 這種格式。")
            self.ent_date.focus_set()
            return

        tool = self.var_tool.get().strip()
        if not tool:
            messagebox.showwarning(APP_TITLE, "請輸入 Tool 編號（在哪一台機台跑的）。")
            self.ent_tool.focus_set()
            return
        tool = match_existing(tool, self._tools())

        wafer = self.var_wafer.get().strip()
        if not wafer:
            messagebox.showwarning(APP_TITLE, "請輸入 Wafer ID。")
            self.ent_wafer.focus_set()
            return
        wafer = match_existing(wafer, self._wafers())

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

        run = (d, tool, wafer)
        index = {r["die"]: r for r in self.records if run_key(r) == run}
        new, same, conflict = [], [], []
        for die in dies:
            r = index.get(die)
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
                "%s / Tool %s / Wafer %s 這次量測裡，有 %d 顆 die 已經記錄成別的 bin：\n\n%s\n\n"
                "要把它們改成 Bin %d 嗎？\n\n"
                "是：改成 Bin %d\n否：這幾顆維持原樣，其他照常新增\n取消：全部都不要新增"
                % (d, tool, wafer, len(conflict), "\n".join(lines), bin_no, bin_no))
            if ans is None:
                return
            overwrite = ans

        for die in new:
            self.records.append({"date": d, "tool": tool, "wafer": wafer, "die": die, "bin": bin_no})
        updated = 0
        if overwrite:
            for r in conflict:
                r["bin"] = bin_no
                updated += 1

        if not self._save():
            return

        parts = ["%s / Tool %s / Wafer %s / Bin %d：新增 %d 顆" % (d, tool, wafer, bin_no, len(new))]
        if updated:
            parts.append("改 bin %d 顆" % updated)
        if conflict and not overwrite:
            parts.append("維持原 bin %d 顆" % len(conflict))
        if same:
            parts.append("已存在略過 %d 顆" % len(same))

        # 如果目前的篩選會把剛新增的資料藏起來，就把那個篩選條件放開
        for var, value in ((self.var_f_date, d), (self.var_f_tool, tool), (self.var_f_wafer, wafer)):
            if var.get() not in (ALL, value):
                var.set(ALL)
        self.var_date.set(d)
        self.var_tool.set(tool)
        self.var_wafer.set(wafer)
        self.var_dies.set("")
        self._refresh(select=(run, bin_no))
        self.var_status.set("，".join(parts))
        self.ent_dies.focus_set()

    # ---- 刪除 / 修改 --------------------------------------------------------

    def _delete_selected(self):
        sel = self.tree_rec.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "請先在右邊的明細表選取要刪除的列（可按住 Ctrl 或 Shift 多選）。")
            return
        keys = {self.rec_rows[iid] for iid in sel}
        if not messagebox.askyesno(APP_TITLE, "確定要刪除選取的 %d 筆記錄嗎？" % len(keys)):
            return
        self.records = [r for r in self.records if run_key(r) + (r["die"],) not in keys]
        if self._save():
            self._refresh()
            self.var_status.set("已刪除 %d 筆" % len(keys))

    def _selected_run(self):
        sel = self.tree_sum.selection()
        return self.sum_runs.get(sel[0]) if sel else None

    def _delete_run(self):
        run = self._selected_run()
        if run is None:
            messagebox.showinfo(APP_TITLE, "請先在左邊的統計表點選要刪除的那次量測（點量測那一列或它底下任一個 Bin 都可以）。")
            return
        n = sum(1 for r in self.records if run_key(r) == run)
        if not messagebox.askyesno(
                APP_TITLE,
                "確定要刪除這次量測的全部 %d 筆記錄嗎？\n\n日期 %s\nTool %s\nWafer %s\n\n這個動作無法復原。"
                % (n, run[0], tool_text(run[1]), run[2])):
            return
        self.records = [r for r in self.records if run_key(r) != run]
        if self._save():
            self._refresh()
            self.var_status.set("已刪除 %s / Tool %s / Wafer %s（%d 筆）" % (run[0], tool_text(run[1]), run[2], n))

    def _rename_tool(self):
        run = self._selected_run()
        if run is None:
            messagebox.showinfo(APP_TITLE, "請先在左邊的統計表點選要修改的那次量測。")
            return
        new = simpledialog.askstring(
            APP_TITLE,
            "日期 %s　Wafer %s\n目前的 Tool 編號：%s\n\n請輸入新的 Tool 編號：" % (run[0], run[2], tool_text(run[1])),
            initialvalue=run[1], parent=self)
        if new is None:
            return
        new = match_existing(new.strip(), self._tools())
        if not new:
            messagebox.showwarning(APP_TITLE, "Tool 編號不能是空白。")
            return
        if new == run[1]:
            return
        target = (run[0], new, run[2])
        if any(run_key(r) == target for r in self.records):
            messagebox.showwarning(
                APP_TITLE,
                "%s / Tool %s / Wafer %s 已經有另一次量測的記錄，無法合併。\n請先確認是不是同一次量測。"
                % target)
            return
        n = 0
        for r in self.records:
            if run_key(r) == run:
                r["tool"] = new
                n += 1
        if self._save():
            if self.var_f_tool.get() != ALL:
                self.var_f_tool.set(ALL)
            self._refresh(select=(target, None))
            self.var_status.set("已把 %d 筆記錄的 Tool 編號改成 %s" % (n, new))

    # ---- 顯示 ---------------------------------------------------------------

    def _sort_by(self, col):
        if self.sort_col == col:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col, self.sort_desc = col, False
        self._refresh_records()

    def _refresh(self, select=None):
        tools, wafers, dates = self._tools(), self._wafers(), self._dates()
        self.ent_tool["values"] = tools
        self.ent_wafer["values"] = wafers
        f_tools = tools + ([NO_TOOL] if any(not r["tool"] for r in self.records) else [])
        for cmb, var, values in ((self.cmb_f_date, self.var_f_date, dates),
                                 (self.cmb_f_tool, self.var_f_tool, f_tools),
                                 (self.cmb_f_wafer, self.var_f_wafer, wafers)):
            cmb["values"] = [ALL] + values
            if var.get() not in [ALL] + values:
                var.set(ALL)
        shown = self._shown()
        self._refresh_summary(shown, select)
        self._refresh_records(shown)
        runs = {run_key(r) for r in self.records}
        self.var_status.set("共 %d 次量測、%d 筆記錄；目前顯示 %d 筆。資料檔：%s"
                            % (len(runs), len(self.records), len(shown), DATA_FILE))

    def _refresh_summary(self, shown, select=None):
        if select is None:  # 重新整理後盡量維持原本選取的那一列
            cur = self.tree_sum.selection()
            if cur and cur[0] in self.sum_runs:
                select = (self.sum_runs[cur[0]], self.sum_bins.get(cur[0], (None,))[0])
        self.tree_sum.delete(*self.tree_sum.get_children())
        self.sum_runs, self.sum_bins = {}, {}
        target = None
        parent, cur_run, total = None, None, 0
        for d, tool, wafer, b, dies in build_summary(shown) + [(None,) * 5]:
            run = (d, tool, wafer)
            if run != cur_run:
                if parent is not None:  # 上一組結束，補上合計
                    self.tree_sum.set(parent, "count", total)
                if d is None:
                    break
                parent = self.tree_sum.insert(
                    "", "end", open=True, tags=("run",),
                    text="%s　%s　%s" % (d, tool_text(tool), wafer))
                self.sum_runs[parent] = run
                cur_run, total = run, 0
                if select and select[0] == run and select[1] is None:
                    target = parent
            iid = self.tree_sum.insert(parent, "end", tags=("bin",), text="Bin %d" % b,
                                       values=(len(dies), ", ".join(map(str, dies))))
            self.sum_runs[iid] = run
            self.sum_bins[iid] = (b, dies)
            total += len(dies)
            if select and select == (run, b):
                target = iid
        if target is None and select:  # 原本選的 bin 不見了，退回選那次量測
            for iid, run in self.sum_runs.items():
                if run == select[0] and iid not in self.sum_bins:
                    target = iid
        if target:
            self.tree_sum.selection_set(target)
            self.tree_sum.see(target)
        self._show_selected_summary()

    def _refresh_records(self, shown=None):
        if shown is None:
            shown = self._shown()
        self.tree_rec.delete(*self.tree_rec.get_children())
        self.rec_rows = {}  # 明細表 iid -> (date, tool, wafer, die)
        rows = sorted(shown, key=lambda r: run_sort_key(run_key(r)) + (r["die"],))
        keyfn = {
            "date": lambda r: r["date"],
            "tool": lambda r: natural_key(r["tool"]),
            "wafer": lambda r: natural_key(r["wafer"]),
            "die": lambda r: r["die"],
            "bin": lambda r: r["bin"],
        }[self.sort_col]
        rows.sort(key=keyfn, reverse=self.sort_desc)  # 穩定排序：同值時維持日期、Tool、Wafer、Die 順序
        for n, r in enumerate(rows):
            iid = self.tree_rec.insert(
                "", "end", tags=(("odd",) if n % 2 else ()),
                values=(r["date"], tool_text(r["tool"]), r["wafer"], r["die"], r["bin"]))
            self.rec_rows[iid] = run_key(r) + (r["die"],)
        for col, text in self.rec_names.items():
            mark = (" ▼" if self.sort_desc else " ▲") if col == self.sort_col else ""
            self.tree_rec.heading(col, text=text + mark)

    def _show_selected_summary(self):
        sel = self.tree_sum.selection()
        iid = sel[0] if sel else None
        body = ""
        if iid in self.sum_bins:
            d, tool, wafer = self.sum_runs[iid]
            b, dies = self.sum_bins[iid]
            title = "%s　Tool %s　Wafer %s　Bin %d　共 %d 顆" % (d, tool_text(tool), wafer, b, len(dies))
            body = ", ".join(map(str, dies))
        elif iid in self.sum_runs:
            d, tool, wafer = self.sum_runs[iid]
            title = "%s　Tool %s　Wafer %s（點底下的 Bin 看 Die 清單）" % (d, tool_text(tool), wafer)
        else:
            title = "點一下上面的 Bin，這裡會列出完整的 Die 清單"
        self.lbl_sel.configure(text=title)
        self.txt_dies.configure(state="normal")
        self.txt_dies.delete("1.0", "end")
        self.txt_dies.insert("1.0", body)
        self.txt_dies.configure(state="disabled")

    def _copy_dies(self):
        sel = self.tree_sum.selection()
        if not sel or sel[0] not in self.sum_bins:
            messagebox.showinfo(APP_TITLE, "請先在統計表點選一個 Bin 的列。")
            return
        b, dies = self.sum_bins[sel[0]]
        self.clipboard_clear()
        self.clipboard_append(", ".join(map(str, dies)))
        self.var_status.set("已複製 Bin %d 的 %d 顆 die 編號" % (b, len(dies)))

    # ---- 匯出 ---------------------------------------------------------------

    def _ask_csv_path(self, kind):
        name = "bin_%s_%s.csv" % (kind, datetime.now().strftime("%Y%m%d_%H%M"))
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

    def _export(self, kind, header, rows):
        if not rows:
            messagebox.showinfo(APP_TITLE, "目前沒有資料可以匯出。")
            return
        path = self._ask_csv_path(kind)
        if path:
            self._write_csv(path, header, rows)

    def _export_counts(self):
        """Bin 數量表：每次量測的每個 bin 一列。匯出的是目前篩選後顯示的資料。"""
        self._export("count", ("日期", "Tool", "Wafer ID", "Bin", "數量"),
                     [(d, tool_text(t), w, b, len(dies)) for d, t, w, b, dies in build_summary(self._shown())])

    def _export_summary(self):
        self._export("summary", ("日期", "Tool", "Wafer ID", "Bin", "數量", "Die 編號"),
                     [(d, tool_text(t), w, b, len(dies), ", ".join(map(str, dies)))
                      for d, t, w, b, dies in build_summary(self._shown())])

    def _export_detail(self):
        recs = sorted(self._shown(), key=lambda r: run_sort_key(run_key(r)) + (r["die"],))
        self._export("detail", ("日期", "Tool", "Wafer ID", "Die", "Bin"),
                     [(r["date"], tool_text(r["tool"]), r["wafer"], r["die"], r["bin"]) for r in recs])


def main():
    if sys.platform == "win32":  # 高解析度螢幕上字才不會糊
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    try:
        App().mainloop()
    except Exception:
        # 用 pythonw 啟動時沒有黑視窗可以看錯誤，所以寫進記錄檔並跳出訊息
        detail = traceback.format_exc()
        try:
            with open(ERROR_LOG, "a", encoding="utf-8") as f:
                f.write("\n[%s]\n%s" % (datetime.now().isoformat(timespec="seconds"), detail))
        except OSError:
            pass
        try:
            messagebox.showerror(APP_TITLE, "程式發生錯誤，已記錄到：\n%s\n\n%s" % (ERROR_LOG, detail[-1500:]))
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
