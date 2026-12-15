#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Wafer Bin 記錄工具 v6

用途：手動記錄每片 wafer 在哪一台 Tool、哪一天量測時，各顆 die 的 bin 等級，
     並自動整理成「每個 bin 有哪些 die」的統計表，方便和機台資料庫比對。

執行方式：雙擊 run_bin_recorder.bat（會自動找 Python），或  python bin_recorder.py
需求：Python 3.7 以上、內建的 tkinter（不需要另外安裝套件）
資料：自動存成同一個資料夾下的 bin_records.json（可直接沿用 v1、v2 的資料檔）
設定：視窗大小、字體、外觀存成同一個資料夾下的 bin_recorder_settings.json

v6 新增：
  * 「使用說明」分頁：顯示版本號、資料檔位置和操作說明
  * 可以用 build_exe.bat 打包成單一 .exe（不需要安裝 Python）；
    打包後記錄資料和設定存在 .exe 所在的資料夾

v5 新增：
  * Run 編號：同一片 wafer 重測時用 Run 1、Run 2... 區分（日期 + Tool + Wafer + Run 算一次量測）
  * 「對比」分頁：選兩次量測，看每顆 die 前後的 bin、各種 bin 變化的顆數，並可匯出對比 Excel

v4.1 新增：
  * 「匯出」選單依用途分成兩區並加上說明，另有「匯出說明」視窗

v4 新增：
  * 匯出 Excel 報表（.xlsx）：欄寬調好、每片 wafer 一組深淺底色交錯、
    每組最後一行是這片各個 bin 的顆數小計

v3 新增：
  * 匯入 CSV（讀回本程式匯出的「明細」或「Bin 統計表」）
  * 編輯：改選取 die 的 bin、直接編輯某個 bin 的 die 清單
  * 字體跟著視窗大小縮放，並記住上次的視窗大小、位置和字體
  * 自動跟隨電腦的深色 / 淺色模式
"""

import csv
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import traceback
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, datetime
from tkinter import filedialog, messagebox, ttk

APP_VERSION = "v6"
APP_TITLE = "Wafer Bin 記錄工具 " + APP_VERSION
# 打包成 .exe（PyInstaller）之後，程式本身會被解到暫存資料夾，
# 所以記錄資料和設定要改存在 .exe 所在的資料夾，才不會每次執行都不見
FROZEN = bool(getattr(sys, "frozen", False))
BASE_DIR = os.path.dirname(os.path.abspath(sys.executable if FROZEN else __file__))
DATA_FILE = os.path.join(BASE_DIR, "bin_records.json")
SETTINGS_FILE = os.path.join(BASE_DIR, "bin_recorder_settings.json")
ERROR_LOG = os.path.join(BASE_DIR, "bin_recorder_error.log")
ALL = "全部"
NO_TOOL = "(未填)"  # 沒有 Tool 編號的舊資料的顯示文字
MAX_RANGE = 5000  # 單一範圍 (例如 1-5000) 最多允許的顆數，避免打錯字一次塞進太多

# 字體縮放的基準：視窗是這個大小時，字體等於「基準字體」
REF_W, REF_H = 1400, 780
DEFAULT_BASE_FONT = 11
MIN_FONT, MAX_FONT = 7, 36

_FULLWIDTH = str.maketrans("０１２３４５６７８９，、；～－—–", "0123456789,,;~---")

THEMES = {
    "light": {
        "bg": "#f1f3f5", "field": "#ffffff", "fg": "#1b1f24", "muted": "#5b6470",
        "border": "#bfc5ce", "btn": "#e4e7eb", "btn_hover": "#d5dae1", "btn_press": "#c4cad3",
        "sel": "#2f6fb5", "sel_fg": "#ffffff", "head": "#e1e5ea", "run": "#dbe4ee",
        "odd": "#f5f7fa", "status": "#e6e9ed",
        "cmp_changed": "#ffe699", "cmp_missing": "#f8cbad", "cmp_skipped": "#e4e6ea",
        "accent": "#1f5a9e",
    },
    "dark": {
        "bg": "#1e2126", "field": "#282c33", "fg": "#e6e8eb", "muted": "#9aa3ad",
        "border": "#474d57", "btn": "#343943", "btn_hover": "#414754", "btn_press": "#4d5463",
        "sel": "#3d74b8", "sel_fg": "#ffffff", "head": "#30353e", "run": "#363e4b",
        "odd": "#2d3139", "status": "#272b32",
        "cmp_changed": "#6a5718", "cmp_missing": "#743d2b", "cmp_skipped": "#3a3e46",
        "accent": "#8ab8ee",
    },
}


# ----------------------------------------------------------------------------
# 使用說明（顯示在「使用說明」分頁）
#
# 格式很簡單，只有四種行：
#   # 大標題      ## 小標題      - 條列      其他都是一般文字（「1. 」開頭的是步驟）
# 空行用來分段。改這裡的文字，分頁的內容就會跟著變。
# ----------------------------------------------------------------------------

# HELP_TEXT_BEGIN
HELP_TEXT = r"""
# 這個工具做什麼
在機台旁手動記錄每片 wafer 各顆 die 的 Bin。
程式會自動整理成每個 Bin 有哪些 die，方便和機台資料核對。
同一片 wafer 重測後，可以對比每顆 die 前後的 Bin 變化。
程式有三個分頁：「記錄」、「對比」、「使用說明」。

# 快速開始：記一片 wafer
1. 在「記錄」分頁填「日期」。預設是今天，格式像 2026-12-10。
2. 填「Tool 編號」和「Wafer ID」。兩個都必填，用過的可以從下拉選單選。
3. 填「Run」。第一次量測填 1，預設就是 1。
4. 填「Bin」，例如 2。
5. 在「Die 編號」輸入這個 Bin 的所有 die，例如 3, 5, 7-9, 12。
6. 按 Enter 或「新增 (Enter)」。
7. 記下一個 Bin：改「Bin」，輸入 die，再按 Enter。其他欄位會保留。
- Die 編號用逗號或空白分隔，連續編號寫成 7-9。
- 有看不懂的內容時，整批都不會寫入，修正後再新增。
- Tool 編號和 Wafer ID 大小寫不同視為同一個，例如 w01 和 W01。

# 一次量測是什麼
日期 + Tool + Wafer + Run 都相同，就是同一次量測。
換一天、換一台 Tool、或換一個 Run，都會分開記錄，不會互相覆蓋。
同一次量測裡，同一顆 die 只會有一個 Bin。
同一顆 die 重複輸入不同的 Bin 時，程式會先問：
- 是：改成新的 Bin
- 否：這幾顆維持原樣，其他照常新增
- 取消：全部都不要新增
重複輸入相同的 Bin 會自動略過。

# Run 和重測
Run 用來區分同一片 wafer 的第幾次量測。
- 第一次量測填 1，重測填 2，再測填 3。
- 重測的結果要用新的 Run 記，不要直接改 Run 1 的 Bin。
- 兩次的結果都留著，才能在「對比」分頁比較。
- 重測時可以只記有重測的那幾顆 die。

# 看結果
左邊「Bin 統計」：每次量測一組，底下每個 Bin 一列，有數量和 Die 編號。
- 點一個 Bin，下方會列出完整的 die 清單。
- 按「複製 Die 清單」，可以把這個 Bin 的 die 編號貼到別的地方。
右邊「明細」：每顆 die 一列。點欄位名稱排序，再點一次反過來排。
篩選：用上方的日期、「Tool」、「Wafer」下拉選單，左右兩邊會一起篩。
- 按「清除篩選」回到顯示全部。
視窗最下面會顯示共有幾次量測、幾筆記錄、目前顯示幾筆。

# 修改和刪除
## 改某幾顆 die 的 Bin
1. 在右邊「明細」選取 die。按住 Ctrl 或 Shift 可以多選。
2. 按「改選取的 Bin」，或直接雙擊那一列。
3. 輸入新的 Bin，按確定。
## 編輯某個 Bin 的 die 清單
1. 在左邊「Bin 統計」點一個 Bin，按「編輯 Die 清單」，或直接雙擊。
2. 在跳出的視窗增加或刪掉 die 編號，按確定。
- 刪掉的 die：記錄會被刪除，程式會先問。
- 新加的 die 已經在同一次量測的別的 Bin：程式會問要不要搬過來。
## 改 Tool 編號或 Run
在「Bin 統計」點那次量測，按「修改 Tool 編號」或「修改 Run」。
改完如果和另一次量測重複，程式不會合併，會請你換一個編號。
## 刪除
- 刪幾顆 die：在「明細」選取後按「刪除選取 (Delete)」，或按鍵盤 Delete。
- 刪整次量測：在「Bin 統計」點那次量測，按「刪除這次量測」。
- 刪除前都會先問。刪掉之後不能復原。

# 對比兩次量測
用來看同一片 wafer 重測前後，哪幾顆 die 的 Bin 變了。
1. 到「對比」分頁，在「Wafer ID」選要看的那片。
2. 程式會把最早的那次放在「之前 (A)」，最晚的放在「之後 (B)」。可以自己從下拉選單改。
3. 選反了就按「A、B 對調」。
4. 左邊「Bin 變化統計」：每種變化一列，例如 Bin 2 → Bin 1，有數量和 Die 編號。
5. 點其中一列，下方會列出完整的 die 清單，可以按「複製 Die 清單」。
6. 右邊「每顆 Die 前後對照」：每顆 die 一列，有之前的 Bin、之後的 Bin 和結果。
7. 勾「只看有差異的」，右邊只留下有差異的 die。
## 「B 沒出現的 die」怎麼算
依重測時的記法選一種：
- 「視為沒重測（B 只記重測的那幾顆）」：B 沒出現的 die 不算差異，用灰色顯示。
- 「視為 B 沒有記錄（兩次都整片記）」：B 沒出現的 die 算差異，用橘色顯示。
## 底色代表什麼
- 黃：Bin 有變
- 橘：其中一次沒有記錄
- 灰：沒重測
- 沒有底色：不變
## 匯出對比結果
按「匯出對比 Excel」會存成一個 .xlsx，底色和畫面相同，可以直接列印。
- 工作表「對比摘要」：A、B 是哪兩次、結果、Bin 變化統計。
- 工作表「每顆 Die 對照」：每顆 die 一列。
- 有勾「只看有差異的」時，第二個工作表只放有差異的 die。

# 匯出和匯入
## 匯出
按「記錄」分頁右上的「匯出」，選一種：
- 「Excel 報表 (.xlsx)」：給人看和列印用，已經排好版。不能再匯入。
- 「CSV 明細」：每顆 die 一列。可以再匯入。
- 「CSV Bin 統計表」：每個 Bin 一列，附 Die 編號清單。可以再匯入。
- 「CSV Bin 數量表」：只有各 Bin 的顆數，沒有 die 編號。不能匯入。
匯出的是目前篩選後顯示的資料。要匯出全部，先按「清除篩選」。
選單最下面的「匯出說明：哪一種做什麼用...」有對照表。
## 匯入
1. 按「匯入 CSV」，選本程式匯出的「CSV 明細」或「CSV Bin 統計表」檔案。
2. 程式會先顯示：新的記錄幾顆、Bin 相同的幾顆、Bin 不同的幾顆。
3. 有 Bin 不同的時候，選用檔案覆蓋、保留現有、或不匯入。
- 匯入只會加入和更新，不會刪掉現有的記錄。
- 檔案裡只要有一列看不懂，整個檔案都不會匯入，程式會說是第幾列。
- 匯入前會自動備份一份目前的資料。

# 資料存在哪裡
- 記錄存在程式（或 exe）同一個資料夾的 bin_records.json。
- 每次新增、修改、刪除都會自動存檔，不用另外按儲存。
- 資料檔的完整位置顯示在本分頁最上面。
- 建議定期把 bin_records.json 複製一份到別的地方備份。
- 匯入前的自動備份在同一個資料夾，檔名是 bin_records.before_import_日期_時間.json。

# 視窗和外觀
- 視窗可以自由拉大小，字和表格會跟著放大縮小。
- 「記錄」分頁右上的「A-」和「A+」調整字體大小，也可以按 Ctrl 加減號。
- 外觀預設跟著電腦的深色或淺色設定。
- 要固定，在「設定」選「外觀：固定淺色」或「外觀：固定深色」。
- 不想讓字體跟著視窗變，在「設定」取消勾選「字體跟著視窗大小縮放」。
- 關閉程式時會記住視窗大小、位置、字體和外觀，下次開啟自動還原。

# 打包成 .exe
打包成單一 exe 之後，機台電腦不用安裝 Python 就能執行。
1. 找一台有 Python 的電腦，在程式資料夾雙擊 build_exe.bat。
2. 第一次打包時，它會問要不要安裝打包工具 PyInstaller，按 Enter 同意。這一步要能上網。
3. 等一兩分鐘。完成後，dist 資料夾裡會有 WaferBinRecorder-版本號.exe。
4. 把 exe 複製到機台電腦，雙擊就能執行。
- 用 exe 執行時，bin_records.json 和設定檔存在 exe 所在的資料夾。
- 建議把 exe 放在專用的資料夾，資料檔會產生在它旁邊。
- 換新版時，把新的 exe 放進同一個資料夾，資料會接續使用。
- 程式每出一個新版本都要重新打包一次。

# 常見問題
## 重測的結果記到 Run 1 去了怎麼辦
重測和第一次不同天或不同 Tool：它已經是分開的一次量測，只是 Run 不對。
在「Bin 統計」點重測的那次量測，按「修改 Run」，改成 2。
重測和第一次同一天、同一台 Tool，新增時又按了是：第一次的 Bin 已經被改掉。
1. 在「明細」選那幾顆 die，按「改選取的 Bin」，改回第一次的 Bin。
2. 把「Run」改成 2，重新輸入重測的結果。
## 對比分頁說只有一次量測
這片 wafer 目前只記了一次量測，沒有東西可以比。
重測時在「記錄」分頁把「Run」改成 2 再記一次，就能回來對比。
兩次的 Wafer ID 要一樣，才會算同一片。
## 用 Excel 開 CSV，資料擠在一起
這是正常的。CSV 沒有欄寬和底色，是給「匯入 CSV」讀的。
要給人看或列印，請匯出「Excel 報表 (.xlsx)」。
## 要把資料搬到另一台電腦
整份搬過去：先關掉另一台的程式，把 bin_records.json 複製到它的程式（或 exe）資料夾。
另一台原本的記錄會被取代。
要和另一台現有的記錄合併：
1. 在這台按「清除篩選」，再按「匯出」選「CSV 明細」。
2. 在另一台按「匯入 CSV」，選這個檔案。
## 匯錯了怎麼還原
1. 關掉程式。
2. 在資料夾找到匯入前的備份 bin_records.before_import_日期_時間.json。
3. 把現在的 bin_records.json 改成別的檔名。
4. 把備份改名成 bin_records.json，再開啟程式。
## 視窗跑到畫面外或大小怪怪的
關掉程式，刪除資料夾裡的 bin_recorder_settings.json，再重新開啟。記錄不會受影響。
"""
# HELP_TEXT_END


def parse_help(text):
    """把使用說明文字拆成 [(種類, 文字), ...]，種類是 h1、h2、bullet、step、body、gap。"""
    out = []
    for line in text.strip("\n").split("\n"):
        line = line.rstrip()
        if not line:
            if out and out[-1][0] != "gap":  # 連續空行只算一個
                out.append(("gap", ""))
        elif line.startswith("## "):
            out.append(("h2", line[3:].strip()))
        elif line.startswith("# "):
            out.append(("h1", line[2:].strip()))
        elif line.startswith("- "):
            out.append(("bullet", line[2:].strip()))
        elif re.match(r"\d+\. ", line):
            out.append(("step", line))
        else:
            out.append(("body", line))
    return out


# ----------------------------------------------------------------------------
# 純邏輯（不依賴視窗，方便測試）
# ----------------------------------------------------------------------------

def parse_dies(text):
    """把 '3, 5 7-9、12' 這類輸入解析成 die 編號清單。

    回傳 (dies, bad)：dies 為不重複、保持輸入順序的整數清單；bad 為看不懂的片段。
    """
    text = str(text).translate(_FULLWIDTH)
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
    m = re.fullmatch(r"(?:bin)?\s*(\d+)", str(text).translate(_FULLWIDTH).strip(), re.I)
    return int(m.group(1)) if m else None


def parse_date(text):
    """接受 2026-12-10、2026/12/10、2026.12.10、20261210，回傳 'YYYY-MM-DD' 或 None。"""
    text = str(text).translate(_FULLWIDTH).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def natural_key(s):
    """讓 W2 排在 W10 前面的排序鍵。"""
    return [(0, int(p)) if p.isdigit() else (1, p.lower()) for p in re.split(r"(\d+)", str(s)) if p]


def parse_run(text):
    """Run 編號：接受 '2'、'run2'、'R2'，空白當成 1。回傳正整數；看不懂則回傳 None。"""
    text = str(text).translate(_FULLWIDTH).strip()
    if not text:
        return 1
    m = re.fullmatch(r"(?:run|r)?\s*(\d+)", text, re.I)
    return int(m.group(1)) if m and int(m.group(1)) >= 1 else None


def run_key(r):
    """一次量測 = 日期 + Tool + Wafer + Run。"""
    return (r["date"], r["tool"], r["wafer"], r["run"])


def rec_key(r):
    return (r["date"], r["tool"], r["wafer"], r["run"], r["die"])


def run_sort_key(run):
    return (run[0], natural_key(run[1]), natural_key(run[2]), run[3])


def run_text(run):
    """一次量測的顯示文字，例如「2026-12-11　T01　W01　Run 2」。"""
    return "%s　%s　%s　Run %d" % (run[0], tool_text(run[1]), run[2], run[3])


def tool_text(tool):
    return tool if tool else NO_TOOL


def build_summary(records):
    """整理成 [(date, tool, wafer, run, bin, [die...]), ...]。

    依日期、Tool、Wafer、Run、Bin 排序，die 由小到大。
    """
    groups = {}
    for r in records:
        groups.setdefault(run_key(r) + (r["bin"],), []).append(r["die"])
    keys = sorted(groups, key=lambda k: run_sort_key(k[:4]) + (k[4],))
    return [k + (sorted(groups[k]),) for k in keys]


def load_records(path=DATA_FILE):
    """讀取資料檔。舊版的檔案沒有 tool 或 run 欄位：tool 當成空字串，run 當成第 1 次。"""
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
            "run": max(1, int(r.get("run", 1))),
            "die": int(r["die"]),
            "bin": int(r["bin"]),
        })
    return records


def save_records(records, path=DATA_FILE):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"version": 3, "records": records}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)  # 先寫暫存檔再取代，避免寫到一半當機把資料弄壞


def match_existing(value, existing):
    """大小寫不同視為同一個，沿用原本已經存在的寫法。"""
    for e in existing:
        if e.lower() == value.lower():
            return e
    return value


def load_settings(path=SETTINGS_FILE):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(settings, path=SETTINGS_FILE):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=1)
    except OSError:
        pass  # 設定存不了不影響記錄資料，安靜略過


def system_is_dark():
    """讀電腦目前是不是深色模式。讀不到（例如 Windows 7）就當作淺色。"""
    try:
        if sys.platform == "win32":
            import winreg
            with winreg.OpenKey(
                    winreg.HKEY_CURRENT_USER,
                    r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as key:
                return winreg.QueryValueEx(key, "AppsUseLightTheme")[0] == 0
        if sys.platform == "darwin":
            out = subprocess.run(["defaults", "read", "-g", "AppleInterfaceStyle"],
                                 capture_output=True, text=True, timeout=2).stdout
            return "dark" in out.lower()
        out = subprocess.run(["gsettings", "get", "org.gnome.desktop.interface", "color-scheme"],
                             capture_output=True, text=True, timeout=2).stdout
        return "dark" in out.lower()
    except Exception:
        return False


# ---- CSV 匯入 ---------------------------------------------------------------

_HEADER_NAMES = {
    "date": ("日期", "date"),
    "tool": ("tool", "tool編號", "tool id", "toolid"),
    "wafer": ("wafer id", "waferid", "wafer"),
    "run": ("run", "run編號", "run 編號"),
    "bin": ("bin",),
    "die": ("die",),
    "dies": ("die編號", "die 編號", "dies"),
    "count": ("數量", "count"),
}


def read_csv_rows(path):
    """讀 CSV。Excel 存的 CSV 可能是 UTF-8 也可能是 Big5，兩種都試。"""
    with open(path, "rb") as f:
        raw = f.read()
    text = None
    for enc in ("utf-8-sig", "cp950"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    if text is None:
        raise ValueError("檔案編碼看不懂（不是 UTF-8 也不是 Big5）")
    first = text.split("\n", 1)[0]
    delim = "\t" if first.count("\t") > first.count(",") else ","
    return list(csv.reader(text.splitlines(), delimiter=delim))


def parse_import_rows(rows):
    """把 CSV 內容轉成記錄。

    接受本程式匯出的「明細」（每顆 die 一列）和「Bin 統計表」（Die 編號清單一欄）。
    回傳 (records, errors, notes)。errors 不是空的就代表檔案有問題，不應該匯入。
    """
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return [], ["檔案是空的。"], []

    cols = {}
    for i, name in enumerate(rows[0]):
        norm = re.sub(r"\s+", " ", name.replace("﻿", "").strip().lower())
        for key, names in _HEADER_NAMES.items():
            if norm in names or norm.replace(" ", "") in names:
                cols.setdefault(key, i)
    die_col = cols.get("dies", cols.get("die"))
    missing = [label for key, label in (("date", "日期"), ("wafer", "Wafer ID"), ("bin", "Bin")) if key not in cols]
    if die_col is None:
        if "count" in cols and not missing:
            return [], ["這個檔案是「Bin 數量表」，裡面只有數量、沒有 die 編號，無法匯入。\n"
                        "請改用「明細」或「Bin 統計表」的 CSV。"], []
        missing.append("Die 或 Die 編號")
    if missing:
        return [], ["第一列找不到這些欄位：%s。\n請使用本程式匯出的「明細」或「Bin 統計表」CSV。" % "、".join(missing)], []

    def cell(row, key_or_idx):
        idx = cols.get(key_or_idx) if isinstance(key_or_idx, str) else key_or_idx
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    records, errors, notes = [], [], []
    seen = {}  # (date, tool, wafer, run, die) -> (bin, 列號)
    mismatch = 0
    for n, row in enumerate(rows[1:], start=2):
        d = parse_date(cell(row, "date"))
        wafer = cell(row, "wafer")
        b = parse_bin(cell(row, "bin"))
        tool = cell(row, "tool")
        if tool == NO_TOOL:
            tool = ""
        run = parse_run(cell(row, "run"))  # 舊版匯出的 CSV 沒有 Run 欄，當成第 1 次
        dies, bad = parse_dies(cell(row, die_col))
        problems = []
        if run is None:
            problems.append("Run「%s」不是正整數" % cell(row, "run"))
        if d is None:
            problems.append("日期「%s」看不懂" % cell(row, "date"))
        if not wafer:
            problems.append("Wafer ID 是空的")
        if b is None:
            problems.append("Bin「%s」不是數字" % cell(row, "bin"))
        if bad:
            problems.append("Die「%s」看不懂" % "、".join(bad[:5]))
        elif not dies:
            problems.append("沒有 Die 編號")
        if problems:
            errors.append("第 %d 列：%s" % (n, "；".join(problems)))
            continue
        cnt = cell(row, "count")
        if cnt and cnt.isdigit() and int(cnt) != len(dies):
            mismatch += 1
        for die in dies:
            key = (d, tool.lower(), wafer.lower(), run, die)
            if key in seen:
                if seen[key][0] != b:
                    errors.append("第 %d 列：die %d 在第 %d 列已經是 Bin %d，這裡又寫成 Bin %d"
                                  % (n, die, seen[key][1], seen[key][0], b))
                continue
            seen[key] = (b, n)
            records.append({"date": d, "tool": tool, "wafer": wafer, "run": run, "die": die, "bin": b})
    if mismatch:
        notes.append("有 %d 列的「數量」和 Die 清單的顆數不一樣，以 Die 清單為準。" % mismatch)
    if not records and not errors:
        errors.append("檔案裡沒有任何資料列。")
    return records, errors, notes


# ---- Excel 報表（只用 Python 內建功能寫 .xlsx，不需要安裝套件）------------------

XLSX_FONT = "Microsoft JhengHei"
# 底色（編號從 2 開始）：2 表頭、3 淺色組、4 深色組、5 淺色組小計、6 深色組小計、
#                     7 對比：有變（黃）、8 對比：沒重測（灰）、9 對比：缺記錄（橘）、10 對比：說明欄
XLSX_FILLS = ("305496", "F3F7FC", "D3E1F2", "E2ECF8", "B9CDE8", "FFE699", "EDEDED", "F8CBAD", "E2ECF8")
# 樣式名稱 -> (字型, 底色編號, 水平對齊, 是否自動換行)。字型 0 一般、1 粗體、2 粗體白字；底色 0 是沒有底色
XLSX_STYLES = (
    ("head", 2, 2, "center", True),
    ("a_text", 0, 3, "left", False), ("a_center", 0, 3, "center", False),
    ("a_wrap", 0, 3, "left", True), ("a_sub", 1, 5, "left", True),
    ("b_text", 0, 4, "left", False), ("b_center", 0, 4, "center", False),
    ("b_wrap", 0, 4, "left", True), ("b_sub", 1, 6, "left", True),
    ("title", 2, 2, "left", True), ("label", 1, 10, "left", True), ("value", 0, 0, "left", True),
    ("same_text", 0, 0, "left", False), ("same_center", 0, 0, "center", False), ("same_wrap", 0, 0, "left", True),
    ("changed_text", 1, 7, "left", False), ("changed_center", 1, 7, "center", False), ("changed_wrap", 0, 7, "left", True),
    ("skipped_text", 0, 8, "left", False), ("skipped_center", 0, 8, "center", False), ("skipped_wrap", 0, 8, "left", True),
    ("missing_text", 1, 9, "left", False), ("missing_center", 1, 9, "center", False), ("missing_wrap", 0, 9, "left", True),
)
XLSX_STYLE_ID = {name: i + 1 for i, (name, _, _, _, _) in enumerate(XLSX_STYLES)}
XLSX_ROW_PT = 18.0  # 一行字的列高（點）


def display_len(text):
    """字串在表格裡大概佔幾個半形字寬（中文字算 2）。"""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in str(text))


def _xml_text(value):
    s = str(value)
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)  # XML 不允許的控制字元
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _col_name(index):
    """0 -> A、25 -> Z、26 -> AA。"""
    name = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def _wrapped_lines(text, width, bold=False):
    """文字放進寬度 width 的儲存格、自動換行後大概有幾行（寧可多估，字才不會被切掉）。"""
    # Excel 的欄寬單位是一個數字的寬度；中文字大約 1.8 個數字寬，空白和逗號比較窄，粗體再寬一點
    units = sum(1.8 if ord(ch) > 0x2E7F else (0.45 if ch in " ,.:" else 1.0) for ch in str(text))
    if bold:
        units *= 1.12
    usable = max(4.0, width - 1.0)
    return max(1, int(-(-units // usable)))


def subtotal_text(wafer, run, bin_counts):
    """小計那一行的文字，例如「W01 Run 1 小計　Bin 2: 9 顆　Bin 3: 4 顆　合計 13 顆」。"""
    parts = ["Bin %d: %d 顆" % (b, n) for b, n in sorted(bin_counts.items())]
    return "%s Run %d 小計　%s　合計 %d 顆" % (wafer, run, "　".join(parts), sum(bin_counts.values()))


def build_report_sheets(records):
    """把記錄整理成兩個工作表的內容。

    每次量測（日期 + Tool + Wafer + Run）一組，一組淺色、下一組深色交錯；
    每組最後多一行小計，寫這片各個 bin 有幾顆。
    回傳 [sheet, ...]，sheet = {"name", "widths", "rows", "merges"}；
    rows 的每一列是 (cells, 列高或 None)，cells 是 [(值, 樣式名稱), ...]。
    """
    summary = build_summary(records)
    runs = []  # [(run, [(bin, dies), ...]), ...]，順序同畫面上的統計表
    for d, tool, wafer, run, b, dies in summary:
        if not runs or runs[-1][0] != (d, tool, wafer, run):
            runs.append(((d, tool, wafer, run), []))
        runs[-1][1].append((b, dies))

    def new_sheet(name, header, widths):
        return {"name": name, "widths": list(widths), "merges": [],
                "rows": [([(h, "head") for h in header], None)]}

    def fit(sheet, col, text, cap=40):
        sheet["widths"][col] = min(cap, max(sheet["widths"][col], display_len(text) + 3))

    def add_subtotal(sheet, band, wafer, run, bins):
        text = subtotal_text(wafer, run, {b: len(dies) for b, dies in bins})
        ncols = len(sheet["widths"])
        row = len(sheet["rows"]) + 1
        sheet["rows"].append(([(text, band + "_sub")] + [("", band + "_sub")] * (ncols - 1), text))
        sheet["merges"].append((row, 0, row, ncols - 1))

    detail = new_sheet("明細", ("日期", "Tool", "Wafer ID", "Run", "Die", "Bin"), (15, 12, 16, 8, 11, 11))
    stats = new_sheet("Bin 統計", ("日期", "Tool", "Wafer ID", "Run", "Bin", "數量", "Die 編號"),
                      (15, 12, 16, 8, 9, 9, 72))
    for n, ((d, tool, wafer, run), bins) in enumerate(runs):
        band = "ab"[n % 2]
        tool_s = tool_text(tool)
        for sheet in (detail, stats):
            fit(sheet, 1, tool_s)
            fit(sheet, 2, wafer)
        for b, dies in bins:  # 明細：同一片裡先依 bin、再依 die 排，同一個 bin 的 die 會排在一起
            for die in dies:
                detail["rows"].append(([(d, band + "_center"), (tool_s, band + "_text"), (wafer, band + "_text"),
                                        (run, band + "_center"), (die, band + "_center"), (b, band + "_center")], None))
            die_text = ", ".join(map(str, dies))
            lines = _wrapped_lines(die_text, stats["widths"][6])
            stats["rows"].append(([(d, band + "_center"), (tool_s, band + "_text"), (wafer, band + "_text"),
                                   (run, band + "_center"), (b, band + "_center"), (len(dies), band + "_center"),
                                   (die_text, band + "_wrap")],
                                  XLSX_ROW_PT * lines if lines > 1 else None))
        add_subtotal(detail, band, wafer, run, bins)
        add_subtotal(stats, band, wafer, run, bins)

    for sheet in (detail, stats):  # 小計列是合併儲存格，依合併後的總寬度算要幾行高
        total_width = sum(sheet["widths"])
        rows = []
        for cells, height in sheet["rows"]:
            if isinstance(height, str):
                lines = _wrapped_lines(height, total_width, bold=True)
                height = XLSX_ROW_PT * lines if lines > 1 else None
            rows.append((cells, height))
        sheet["rows"] = rows
    return [detail, stats]


# ---- 兩次量測的對比 ---------------------------------------------------------

# 每顆 die 的對比結果種類
CMP_CHANGED, CMP_SAME, CMP_A_ONLY, CMP_B_ONLY = "changed", "same", "a_only", "b_only"


def compare_runs(records, run_a, run_b, partial=True):
    """比較兩次量測（A 是之前、B 是之後）。

    partial=True ：B 只記了重測的 die，B 沒出現的 die 視為「沒重測」，不算差異。
    partial=False：兩次都是整片記錄，B 沒出現的 die 視為「B 沒有記錄」，算差異。
    回傳 dict：
      rows   = [(die, A 的 bin 或 None, B 的 bin 或 None, 種類), ...]，依 die 排序
      groups = [(種類, A 的 bin, B 的 bin, [die...]), ...]，有變的排最前面
      counts = 各種類的顆數，另有 total_a、total_b
    """
    a = {r["die"]: r["bin"] for r in records if run_key(r) == run_a}
    b = {r["die"]: r["bin"] for r in records if run_key(r) == run_b}
    rows, groups = [], {}
    for die in sorted(set(a) | set(b)):
        ba, bb = a.get(die), b.get(die)
        if ba is None:
            kind = CMP_B_ONLY
        elif bb is None:
            kind = CMP_A_ONLY
        else:
            kind = CMP_SAME if ba == bb else CMP_CHANGED
        rows.append((die, ba, bb, kind))
        groups.setdefault((kind, ba, bb), []).append(die)
    order = {CMP_CHANGED: 0, CMP_B_ONLY: 1, CMP_A_ONLY: 2 if not partial else 4, CMP_SAME: 3}
    keys = sorted(groups, key=lambda k: (order[k[0]], k[1] if k[1] is not None else -1, k[2] if k[2] is not None else -1))
    counts = {k: sum(1 for r in rows if r[3] == k) for k in (CMP_CHANGED, CMP_SAME, CMP_A_ONLY, CMP_B_ONLY)}
    counts["total_a"], counts["total_b"] = len(a), len(b)
    return {"rows": rows, "groups": [k + (groups[k],) for k in keys], "counts": counts, "partial": partial}


def cmp_is_difference(kind, partial):
    """這個種類算不算「有差異」（「只看有變的」會留下來的）。"""
    return kind in (CMP_CHANGED, CMP_B_ONLY) or (kind == CMP_A_ONLY and not partial)


def cmp_style(kind, partial):
    """對比結果在畫面和 Excel 用哪一種底色：changed 黃、missing 橘、skipped 灰、same 無。"""
    if kind == CMP_CHANGED:
        return "changed"
    if kind == CMP_B_ONLY or (kind == CMP_A_ONLY and not partial):
        return "missing"
    return "skipped" if kind == CMP_A_ONLY else "same"


def cmp_change_text(kind, bin_a, bin_b, partial):
    """變化統計每一列的名稱，例如「Bin 2 → Bin 1」。"""
    if kind == CMP_CHANGED:
        return "Bin %d → Bin %d" % (bin_a, bin_b)
    if kind == CMP_SAME:
        return "Bin %d → Bin %d（不變）" % (bin_a, bin_b)
    if kind == CMP_A_ONLY:
        return "Bin %d（沒重測）" % bin_a if partial else "Bin %d → B 沒有記錄" % bin_a
    return "A 沒有記錄 → Bin %d" % bin_b


def cmp_result_text(kind, partial):
    """每顆 die 的結果欄文字。"""
    if kind == CMP_CHANGED:
        return "有變"
    if kind == CMP_SAME:
        return "不變"
    if kind == CMP_A_ONLY:
        return "沒重測" if partial else "B 沒有記錄"
    return "A 沒有記錄"


def cmp_headline(result):
    """一句話總結。"""
    c, partial = result["counts"], result["partial"]
    both = c[CMP_CHANGED] + c[CMP_SAME]
    text = "A 共 %d 顆，B 共 %d 顆。" % (c["total_a"], c["total_b"])
    if partial:
        text += "重測 %d 顆：有變 %d 顆、不變 %d 顆；沒重測 %d 顆" % (both, c[CMP_CHANGED], c[CMP_SAME], c[CMP_A_ONLY])
    else:
        text += "兩次都有 %d 顆：有變 %d 顆、不變 %d 顆；B 沒有記錄 %d 顆" % (
            both, c[CMP_CHANGED], c[CMP_SAME], c[CMP_A_ONLY])
    if c[CMP_B_ONLY]:
        text += "；A 沒有記錄 %d 顆" % c[CMP_B_ONLY]
    return text


def cmp_mode_text(partial):
    return ("B 只記重測的 die：B 沒出現的視為沒重測，沿用 A 的 bin" if partial
            else "兩次都是整片記錄：B 沒出現的視為 B 沒有記錄")


def build_compare_sheets(result, run_a, run_b, only_diff=False):
    """把對比結果整理成 Excel 的兩個工作表：「對比摘要」和「每顆 Die 對照」。"""
    partial = result["partial"]
    wafer = run_a[2] if run_a[2] == run_b[2] else "%s / %s" % (run_a[2], run_b[2])

    top = {"name": "對比摘要", "widths": [30, 10, 78], "merges": [], "rows": [], "freeze": 0}

    def info(label, value, style="value"):
        row = len(top["rows"]) + 1
        lines = _wrapped_lines(value, top["widths"][1] + top["widths"][2])
        top["rows"].append(([(label, "label"), (value, style), ("", style)], XLSX_ROW_PT * lines if lines > 1 else None))
        top["merges"].append((row, 1, row, 2))

    top["rows"].append(([("Bin 對比　Wafer %s" % wafer, "title"), ("", "title"), ("", "title")], XLSX_ROW_PT + 6))
    top["merges"].append((1, 0, 1, 2))
    info("之前 (A)", "%s（%d 顆）" % (run_text(run_a), result["counts"]["total_a"]))
    info("之後 (B)", "%s（%d 顆）" % (run_text(run_b), result["counts"]["total_b"]))
    info("對比方式", cmp_mode_text(partial))
    info("結果", cmp_headline(result))
    info("底色說明", "黃色：bin 有變　橘色：其中一次沒有記錄　灰色：沒重測　無底色：不變")
    top["rows"].append(([], None))
    top["rows"].append(([("變化", "head"), ("數量", "head"), ("Die 編號", "head")], XLSX_ROW_PT + 4))
    for kind, ba, bb, dies in result["groups"]:
        st = cmp_style(kind, partial)
        die_text = ", ".join(map(str, dies))
        lines = _wrapped_lines(die_text, top["widths"][2])
        top["rows"].append(([(cmp_change_text(kind, ba, bb, partial), st + "_text"), (len(dies), st + "_center"),
                             (die_text, st + "_wrap")], XLSX_ROW_PT * lines if lines > 1 else None))
    if not result["groups"]:
        top["rows"].append(([("（兩次量測都沒有記錄）", "same_text"), ("", "same_center"), ("", "same_wrap")], None))

    dies = {"name": "每顆 Die 對照", "widths": [10, 16, 16, 22], "merges": [],
            "rows": [([("Die", "head"), ("之前 (A) Bin", "head"), ("之後 (B) Bin", "head"), ("結果", "head")], None)]}
    for die, ba, bb, kind in result["rows"]:
        if only_diff and not cmp_is_difference(kind, partial):
            continue
        st = cmp_style(kind, partial)
        text = cmp_result_text(kind, partial)
        if kind == CMP_CHANGED:
            text = "有變　Bin %d → Bin %d" % (ba, bb)
        dies["rows"].append(([(die, st + "_center"),
                              (ba if ba is not None else "沒有記錄", st + "_center"),
                              (bb if bb is not None else ("沒重測" if partial else "沒有記錄"), st + "_center"),
                              (text, st + "_text")], None))
    if only_diff:
        dies["name"] = "有差異的 Die"
    return [top, dies]


def _xlsx_styles_xml():
    fonts = "".join(
        '<font>%s<sz val="11"/>%s<name val="%s"/><family val="2"/></font>' % (bold, color, XLSX_FONT)
        for bold, color in (("", ""), ("<b/>", ""), ("<b/>", '<color rgb="FFFFFFFF"/>')))
    fills = ('<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
             + "".join('<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/><bgColor indexed="64"/>'
                       '</patternFill></fill>' % rgb for rgb in XLSX_FILLS))
    side = "".join('<%s style="thin"><color rgb="FF8E9AAB"/></%s>' % (s, s) for s in ("left", "right", "top", "bottom"))
    borders = ('<border><left/><right/><top/><bottom/><diagonal/></border>'
               '<border>%s<diagonal/></border>' % side)
    xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']
    for _, font, fill, align, wrap in XLSX_STYLES:
        xfs.append('<xf numFmtId="0" fontId="%d" fillId="%d" borderId="1" xfId="0" applyFont="1" applyFill="1" '
                   'applyBorder="1" applyAlignment="1"><alignment horizontal="%s" vertical="center"%s/></xf>'
                   % (font, fill, align, ' wrapText="1"' if wrap else ""))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="3">%s</fonts><fills count="%d">%s</fills><borders count="2">%s</borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="%d">%s</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>' % (fonts, len(XLSX_FILLS) + 2, fills, borders, len(xfs), "".join(xfs)))


def _xlsx_sheet_xml(sheet):
    ncols = len(sheet["widths"])
    freeze = sheet.get("freeze", 1)
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
           '<dimension ref="A1:%s%d"/>' % (_col_name(ncols - 1), len(sheet["rows"])),
           # 欄位名稱那一列凍結，往下捲的時候還看得到（freeze = 要凍結幾列，0 是不凍結）
           ('<sheetViews><sheetView workbookViewId="0"><pane ySplit="%d" topLeftCell="A%d" activePane="bottomLeft" '
            'state="frozen"/><selection pane="bottomLeft" activeCell="A%d" sqref="A%d"/></sheetView></sheetViews>'
            % (freeze, freeze + 1, freeze + 1, freeze + 1)) if freeze else
           '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
           '<sheetFormatPr defaultRowHeight="%g" customHeight="1"/>' % XLSX_ROW_PT,
           "<cols>"]
    for i, width in enumerate(sheet["widths"]):
        out.append('<col min="%d" max="%d" width="%g" customWidth="1"/>' % (i + 1, i + 1, width))
    out.append("</cols><sheetData>")
    for r, (cells, height) in enumerate(sheet["rows"], start=1):
        ht = ' ht="%g" customHeight="1"' % (height if height else (XLSX_ROW_PT + 4 if r == max(1, freeze) else XLSX_ROW_PT))
        out.append('<row r="%d"%s>' % (r, ht))
        for c, (value, style) in enumerate(cells):
            ref = "%s%d" % (_col_name(c), r)
            sid = XLSX_STYLE_ID[style]
            if isinstance(value, int) and not isinstance(value, bool):
                out.append('<c r="%s" s="%d"><v>%d</v></c>' % (ref, sid, value))
            elif value == "":
                out.append('<c r="%s" s="%d"/>' % (ref, sid))
            else:
                out.append('<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                           % (ref, sid, _xml_text(value)))
        out.append("</row>")
    out.append("</sheetData>")
    if sheet["merges"]:
        out.append('<mergeCells count="%d">' % len(sheet["merges"]))
        for r1, c1, r2, c2 in sheet["merges"]:
            out.append('<mergeCell ref="%s%d:%s%d"/>' % (_col_name(c1), r1, _col_name(c2), r2))
        out.append("</mergeCells>")
    out.append('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
               # 列印時自動縮到一頁寬
               '<pageSetup paperSize="9" orientation="%s" fitToWidth="1" fitToHeight="0"/>'
               '</worksheet>' % ("landscape" if sum(sheet["widths"]) > 95 else "portrait"))
    return "".join(out)


def write_xlsx(path, sheets):
    """把 build_report_sheets 的結果寫成 Excel 檔。"""
    import zipfile
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    n = len(sheets)
    files = {
        "[Content_Types].xml": head + (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="%ssheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="%sstyles+xml"/>%s</Types>'
            % (ctype, ctype, "".join(
                '<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="%sworksheet+xml"/>' % (i + 1, ctype)
                for i in range(n)))),
        "_rels/.rels": head + (
            '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>' % (pkg, rel)),
        "xl/workbook.xml": head + (
            '<workbook xmlns="%s" xmlns:r="%s"><bookViews><workbookView activeTab="0"/></bookViews><sheets>%s</sheets>'
            '</workbook>' % (main, rel, "".join(
                '<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (_xml_text(s["name"]), i + 1, i + 1)
                for i, s in enumerate(sheets)))),
        "xl/_rels/workbook.xml.rels": head + (
            '<Relationships xmlns="%s">%s<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>'
            '</Relationships>' % (pkg, "".join(
                '<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, rel, i + 1)
                for i in range(n)), n + 1, rel)),
        "xl/styles.xml": _xlsx_styles_xml(),
    }
    for i, sheet in enumerate(sheets):
        files["xl/worksheets/sheet%d.xml" % (i + 1)] = _xlsx_sheet_xml(sheet)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in files.items():
            z.writestr(name, content.encode("utf-8"))
    os.replace(tmp, path)


# ----------------------------------------------------------------------------
# 視窗
# ----------------------------------------------------------------------------

# 匯出格式的說明：(名稱, 做什麼用, 內容, 能不能再匯入)
EXPORT_HELP = (
    ("Excel 報表 (.xlsx)", "印出來核對、給人看",
     "欄寬已調好、每片 wafer 一組深淺底色交錯、每組最後一行是各 Bin 顆數小計。\n"
     "有「明細」和「Bin 統計」兩個工作表。", "不能"),
    ("CSV 明細", "搬到別台電腦、合併記錄、備份、用 Excel 改完再讀回來",
     "每顆 die 一列：日期、Tool、Wafer ID、Run、Die、Bin。", "可以"),
    ("CSV Bin 統計表", "同上，想要每個 Bin 一列時用",
     "每個 Bin 一列：日期、Tool、Wafer ID、Run、Bin、數量、Die 編號清單。", "可以"),
    ("CSV Bin 數量表", "只要各 Bin 的顆數，貼到別的報告或表格",
     "每個 Bin 一列：日期、Tool、Wafer ID、Run、Bin、數量。沒有 die 編號。", "不能"),
)
EXPORT_HELP_NOTES = (
    "簡單記：要給人看、要列印，選 Excel；要給程式讀、要搬資料，選 CSV。",
    "匯出的都是目前篩選後畫面上顯示的資料；要匯出全部，請先按「清除篩選」。",
    "記錄本身會自動存在程式資料夾的 bin_records.json，平常不用為了存檔而匯出。",
    "CSV 沒有欄寬和底色，用 Excel 開會擠在一起是正常的；它是給「匯入 CSV」讀的。",
)


class HelpDialog(tk.Toplevel):
    """「匯出說明」視窗：一張對照表，外觀跟著主視窗。"""

    def __init__(self, app, wait=True):
        super().__init__(app)
        self.title("匯出說明")
        self.configure(bg=app.colors["bg"])
        self.transient(app)
        unit = app.bold_font.measure("中")  # 用字寬當單位，字體變大時表格跟著變寬

        frm = ttk.Frame(self, padding=16)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="匯出要選哪一種？", font=app.bold_font).grid(row=0, column=0, columnspan=4, sticky="w")

        widths = (11, 15, 26, 6)  # 各欄大約幾個中文字寬
        for col, text in enumerate(("格式", "什麼時候用", "內容", "能再匯入")):
            ttk.Label(frm, text=text, style="HelpHead.TLabel", anchor="w", padding=(8, 5)) \
                .grid(row=1, column=col, sticky="nsew", padx=(0, 1), pady=(10, 1))
        for r, cells in enumerate(EXPORT_HELP, start=2):
            for col, text in enumerate(cells):
                style = "HelpCellBold.TLabel" if col in (0, 3) else "HelpCell.TLabel"
                ttk.Label(frm, text=text, style=style, anchor="nw", justify="left", padding=(8, 6),
                          wraplength=unit * widths[col]) \
                    .grid(row=r, column=col, sticky="nsew", padx=(0, 1), pady=(0, 1))
        for col, w in enumerate(widths):
            frm.columnconfigure(col, minsize=unit * w + 16)

        notes = "\n".join("・" + n for n in EXPORT_HELP_NOTES)
        ttk.Label(frm, text=notes, justify="left", wraplength=unit * (sum(widths) + 4)) \
            .grid(row=len(EXPORT_HELP) + 2, column=0, columnspan=4, sticky="w", pady=(12, 0))
        ttk.Button(frm, text="關閉 (Esc)", command=self.destroy) \
            .grid(row=len(EXPORT_HELP) + 3, column=0, columnspan=4, sticky="e", pady=(12, 0))
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self.destroy())
        self.resizable(False, False)

        self.update_idletasks()
        x = app.winfo_rootx() + max(0, (app.winfo_width() - self.winfo_reqwidth()) // 2)
        y = app.winfo_rooty() + max(0, (app.winfo_height() - self.winfo_reqheight()) // 3)
        self.geometry("+%d+%d" % (max(0, x), max(0, y)))
        self.wait_visibility()
        app.apply_titlebar(self)
        self.focus_set()
        if wait:
            self.grab_set()
            self.wait_window()


class TextDialog(tk.Toplevel):
    """跟著主視窗外觀的輸入對話框（單行或多行）。結果放在 self.result，取消時是 None。"""

    def __init__(self, app, title, prompt, initial="", multiline=False):
        super().__init__(app)
        self.result = None
        self.multiline = multiline
        self.title(title)
        self.configure(bg=app.colors["bg"])
        self.transient(app)

        frm = ttk.Frame(self, padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(0, weight=1)
        ttk.Label(frm, text=prompt, justify="left").grid(row=0, column=0, sticky="w")
        if multiline:
            frm.rowconfigure(1, weight=1)
            self.text = tk.Text(frm, width=64, height=8, wrap="word", font="TkTextFont",
                                relief="solid", borderwidth=1, padx=6, pady=4, undo=True)
            app.style_text(self.text)
            self.text.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
            self.text.insert("1.0", initial)
            self.text.bind("<Control-Return>", lambda e: self._ok() or "break")
            focus = self.text
        else:
            self.var = tk.StringVar(value=initial)
            focus = ttk.Entry(frm, textvariable=self.var, width=32)
            focus.grid(row=1, column=0, sticky="ew", pady=(8, 0))
            focus.select_range(0, "end")
            focus.bind("<Return>", lambda e: self._ok())
        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="e", pady=(12, 0))
        ok_text = "確定 (Ctrl+Enter)" if multiline else "確定 (Enter)"
        ttk.Button(btns, text=ok_text, style="Add.TButton", command=self._ok).pack(side="left", padx=4)
        ttk.Button(btns, text="取消 (Esc)", command=self.destroy).pack(side="left")
        self.bind("<Escape>", lambda e: self.destroy())

        self.update_idletasks()  # 放在主視窗中間偏上
        x = app.winfo_rootx() + max(0, (app.winfo_width() - self.winfo_reqwidth()) // 2)
        y = app.winfo_rooty() + max(0, (app.winfo_height() - self.winfo_reqheight()) // 3)
        self.geometry("+%d+%d" % (x, y))
        self.wait_visibility()
        app.apply_titlebar(self)
        focus.focus_set()
        self.grab_set()
        self.wait_window()

    def _ok(self):
        self.result = self.text.get("1.0", "end").strip() if self.multiline else self.var.get().strip()
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.settings = load_settings()

        self.records = []
        self.sort_col = "date"
        self.sort_desc = False
        self.sum_runs = {}  # 統計表 iid -> (date, tool, wafer)
        self.sum_bins = {}  # 統計表 iid -> (bin, dies)
        self.rec_rows = {}  # 明細表 iid -> (date, tool, wafer, die)
        self.menus = []
        self._cfg_job = None
        self._fit_job = None
        self._poll_job = None

        # 螢幕 DPI 相對於 96 dpi 的倍率；高 DPI 螢幕上同樣的字需要更多像素
        self.dpi_k = max(0.5, self.winfo_fpixels("1i") / 96.0)

        self.base_font = self._clamp(self.settings.get("base_font", DEFAULT_BASE_FONT), 7, 24, DEFAULT_BASE_FONT)
        self.font_size = self.base_font
        self.var_autoscale = tk.BooleanVar(value=bool(self.settings.get("auto_scale", True)))
        theme = self.settings.get("theme", "auto")
        self.var_theme = tk.StringVar(value=theme if theme in ("auto", "light", "dark") else "auto")
        self.dark = False
        self.colors = THEMES["light"]

        self._restore_geometry()
        self._setup_style()
        self._build_ui()
        self._apply_theme(force=True)
        self._load()
        if self.records:  # 預設帶入上次用的 Tool
            self.var_tool.set(self.records[-1]["tool"])
        self._refresh()
        (self.ent_wafer if self.var_tool.get() else self.ent_tool).focus_set()

        self.bind("<Configure>", self._on_configure)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._cfg_job = self.after(50, self._after_resize)
        self._poll_job = self.after(2000, self._poll_theme)

    @staticmethod
    def _clamp(value, lo, hi, default):
        try:
            return max(lo, min(hi, int(value)))
        except (TypeError, ValueError):
            return default

    # ---- 視窗大小、位置 ------------------------------------------------------

    def _screen_bounds(self):
        """整個桌面（含多螢幕）的範圍：(x, y, w, h)。"""
        if sys.platform == "win32":
            try:
                import ctypes
                gm = ctypes.windll.user32.GetSystemMetrics
                w, h = gm(78), gm(79)
                if w > 0 and h > 0:
                    return gm(76), gm(77), w, h
            except Exception:
                pass
        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight()

    def _restore_geometry(self):
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(int(REF_W * self.dpi_k), int(sw * 0.92))
        h = min(int(REF_H * self.dpi_k), int(sh * 0.86))
        pos = ""
        m = re.fullmatch(r"(\d+)x(\d+)([+-]-?\d+)([+-]-?\d+)", str(self.settings.get("geometry", "")))
        if m:
            bx, by, bw, bh = self._screen_bounds()
            w = max(int(860 * self.dpi_k), min(int(m.group(1)), bw))
            h = max(int(480 * self.dpi_k), min(int(m.group(2)), bh))
            x, y = int(m.group(3).replace("+", "")), int(m.group(4).replace("+", ""))
            # 上次的位置如果已經不在畫面上（例如外接螢幕拔掉了），就交給系統決定位置
            if bx - w + 120 <= x <= bx + bw - 120 and by <= y <= by + bh - 80:
                pos = "+%d+%d" % (x, y)
        self.geometry("%dx%d%s" % (w, h, pos))
        self.minsize(int(860 * self.dpi_k), int(480 * self.dpi_k))
        self._normal_geom = self.geometry()
        if self.settings.get("maximized"):
            self.after(0, lambda: self._set_zoomed(True))

    def _is_zoomed(self):
        try:
            if self.state() == "zoomed":
                return True
            return bool(self.attributes("-zoomed"))
        except tk.TclError:
            return False

    def _set_zoomed(self, on):
        try:
            self.state("zoomed" if on else "normal")
        except tk.TclError:
            try:
                self.attributes("-zoomed", on)
            except tk.TclError:
                pass

    def _on_configure(self, event):
        if event.widget is not self:
            return
        if self._cfg_job:
            self.after_cancel(self._cfg_job)
        self._cfg_job = self.after(120, self._after_resize)  # 拖拉過程中不要每一格都重算

    def _after_resize(self):
        self._cfg_job = None
        if not self._is_zoomed() and self.state() == "normal":
            self._normal_geom = self.geometry()
        self._update_font_for_window()

    def _on_close(self):
        self.settings.update({
            "geometry": self._normal_geom,
            "maximized": self._is_zoomed(),
            "base_font": self.base_font,
            "auto_scale": bool(self.var_autoscale.get()),
            "theme": self.var_theme.get(),
            "cmp_partial": bool(self.var_c_partial.get()),
        })
        save_settings(self.settings)
        self.destroy()

    def destroy(self):
        for job in (self._cfg_job, self._fit_job, self._poll_job):  # 關閉前取消還在排隊的工作
            if job:
                try:
                    self.after_cancel(job)
                except tk.TclError:
                    pass
        self._cfg_job = self._fit_job = self._poll_job = None
        super().destroy()

    # ---- 字體 ---------------------------------------------------------------

    def _setup_style(self):
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")  # 這個佈景可以完整改顏色，深色模式才做得出來
        except tk.TclError:
            pass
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
        self.h1_font = self.bold_font.copy()   # 使用說明頁的大標題、小標題、段落間距
        self.h2_font = self.bold_font.copy()
        self.gap_font = tkfont.nametofont("TkDefaultFont").copy()
        self.option_add("*TCombobox*Listbox.font", "TkDefaultFont")
        self._apply_font_size()

    def _apply_font_size(self):
        for f in self.fonts:
            f.configure(size=self.font_size)
        self.bold_font.configure(size=self.font_size)
        self.h1_font.configure(size=self.font_size + 4)
        self.h2_font.configure(size=self.font_size + 1)
        self.gap_font.configure(size=max(3, self.font_size // 2))
        row_h = tkfont.nametofont("TkDefaultFont").metrics("linespace") + max(4, int(self.font_size * 0.8))
        self.style.configure("Treeview", rowheight=row_h)
        self.style.configure("Treeview.Heading", font=self.bold_font)
        self.style.configure("Add.TButton", font=self.bold_font)
        self._apply_column_widths()
        self._style_help_tags()

    def _apply_column_widths(self):
        """欄寬跟著字體大小算，字體變大時內容才不會被切掉。"""
        if not hasattr(self, "tree_cmp_die"):  # 畫面還沒建好
            return
        m = self.bold_font.measure
        pad = m("00")
        w_date = m("2026-12-10") + pad
        w_tool = m("TOOL-00") + pad
        w_wafer = m("WAFER-00") + pad
        w_small = m("Bin ▼") + pad
        self.tree_sum.column("#0", width=m("2026-12-10　TOOL-00　WAFER-00　Run 0") + pad * 2 + 20,
                             minwidth=100, stretch=False)
        self.tree_sum.column("count", width=m("數量") + pad * 2, minwidth=40, stretch=False)
        self.tree_sum.column("dies", width=m("0") * 40, minwidth=60, stretch=True)
        self._rec_need = w_date + w_tool + w_wafer + w_small * 3
        for col, width, stretch in (
            ("date", w_date, False), ("tool", w_tool, False), ("wafer", w_wafer, True),
            ("run", w_small, False), ("die", w_small, False), ("bin", w_small, False),
        ):
            self.tree_rec.column(col, width=width, minwidth=width if not stretch else 50, stretch=stretch)
        # 對比頁
        w_ab = m("之前 (A)") + pad * 2
        w_res = m("B 沒有記錄") + pad * 2
        self.tree_cmp_sum.column("change", width=m("Bin 88 → B 沒有記錄") + pad * 2, minwidth=80, stretch=False)
        self.tree_cmp_sum.column("count", width=m("數量") + pad * 2, minwidth=40, stretch=False)
        self.tree_cmp_sum.column("dies", width=m("0") * 40, minwidth=60, stretch=True)
        self._cmp_need = w_small + w_ab * 2 + w_res
        for col, width, stretch in (("die", w_small, False), ("a", w_ab, False), ("b", w_ab, False),
                                    ("result", w_res, True)):
            self.tree_cmp_die.column(col, width=width, minwidth=width if not stretch else 50, stretch=stretch)

    def _update_font_for_window(self):
        """字體 = 基準字體 x 視窗相對於基準大小的比例。"""
        scale = 1.0
        if self.var_autoscale.get():
            w, h = self.winfo_width(), self.winfo_height()
            if w > 1 and h > 1:
                scale = min(w / (REF_W * self.dpi_k), h / (REF_H * self.dpi_k))
        size = max(MIN_FONT, min(MAX_FONT, int(round(self.base_font * scale))))
        if size != self.font_size:
            self.font_size = size
            self._apply_font_size()
        if self._fit_job is None:
            self._fit_job = self.after_idle(self._fit_detail_pane)

    def _zoom(self, delta):
        self.base_font = max(7, min(24, self.base_font + delta))
        self._update_font_for_window()
        self.var_status.set("基準字體 %d（目前顯示 %d）" % (self.base_font, self.font_size))

    def _fit_detail_pane(self):
        """把分隔線移到右邊明細表剛好放得下所有欄位的位置。"""
        self._fit_job = None
        self.update_idletasks()
        total = self.paned.winfo_width()
        if total <= 1:
            total = self.paned_cmp.winfo_width()
            if total > 1:
                need = self._cmp_need + int(self.font_size * 5) + 24
                self.paned_cmp.sashpos(0, max(total - need, int(total * 0.42)))
            return
        need = self._rec_need + int(self.font_size * 5) + 24  # 欄位 + 捲軸 + 邊框
        self.paned.sashpos(0, max(total - need, int(total * 0.42)))
        total = self.paned_cmp.winfo_width()  # 對比頁同樣處理（沒顯示的時候寬度是 1，略過）
        if total > 1:
            need = self._cmp_need + int(self.font_size * 5) + 24
            self.paned_cmp.sashpos(0, max(total - need, int(total * 0.42)))

    # ---- 外觀（深色 / 淺色）--------------------------------------------------

    def _want_dark(self):
        mode = self.var_theme.get()
        return system_is_dark() if mode == "auto" else mode == "dark"

    def _poll_theme(self):
        """每隔幾秒看一次系統設定，電腦切換深淺色時程式跟著換。"""
        if self.var_theme.get() == "auto":
            self._apply_theme()
        self._poll_job = self.after(2000 if sys.platform == "win32" else 6000, self._poll_theme)

    def _apply_theme(self, force=False):
        dark = self._want_dark()
        if dark == self.dark and not force:
            return
        self.dark = dark
        c = self.colors = THEMES["dark" if dark else "light"]
        st = self.style

        st.configure(".", background=c["bg"], foreground=c["fg"], bordercolor=c["border"],
                     darkcolor=c["bg"], lightcolor=c["bg"], troughcolor=c["bg"],
                     fieldbackground=c["field"], insertcolor=c["fg"],
                     selectbackground=c["sel"], selectforeground=c["sel_fg"], focuscolor=c["sel"])
        st.map(".", foreground=[("disabled", c["muted"])])
        st.configure("TLabelframe", background=c["bg"], bordercolor=c["border"])
        st.configure("TLabelframe.Label", background=c["bg"], foreground=c["fg"])
        st.configure("Muted.TLabel", foreground=c["muted"])
        st.configure("Status.TLabel", background=c["status"], foreground=c["fg"])
        st.configure("HelpHead.TLabel", background=c["head"], foreground=c["fg"], font=self.bold_font)
        st.configure("HelpCell.TLabel", background=c["field"], foreground=c["fg"])
        st.configure("HelpCellBold.TLabel", background=c["field"], foreground=c["fg"], font=self.bold_font)
        for name in ("TButton", "TMenubutton"):
            st.configure(name, background=c["btn"], foreground=c["fg"], bordercolor=c["border"],
                         lightcolor=c["btn"], darkcolor=c["btn"], arrowcolor=c["fg"], padding=(8, 3))
            st.map(name,
                   background=[("pressed", c["btn_press"]), ("active", c["btn_hover"])],
                   lightcolor=[("pressed", c["btn_press"]), ("active", c["btn_hover"])],
                   darkcolor=[("pressed", c["btn_press"]), ("active", c["btn_hover"])])
        st.configure("TEntry", fieldbackground=c["field"], foreground=c["fg"], bordercolor=c["border"],
                     lightcolor=c["field"], darkcolor=c["field"], insertcolor=c["fg"])
        st.map("TEntry", bordercolor=[("focus", c["sel"])])
        st.configure("TCombobox", fieldbackground=c["field"], background=c["btn"], foreground=c["fg"],
                     arrowcolor=c["fg"], bordercolor=c["border"], lightcolor=c["field"], darkcolor=c["field"],
                     insertcolor=c["fg"])
        st.map("TCombobox",
               fieldbackground=[("readonly", c["field"])],
               foreground=[("readonly", c["fg"])],
               selectbackground=[("readonly", c["field"])],
               selectforeground=[("readonly", c["fg"])],
               background=[("active", c["btn_hover"])],
               bordercolor=[("focus", c["sel"])])
        st.configure("Treeview", background=c["field"], fieldbackground=c["field"], foreground=c["fg"],
                     bordercolor=c["border"], lightcolor=c["border"], darkcolor=c["border"])
        st.map("Treeview", background=[("selected", c["sel"])], foreground=[("selected", c["sel_fg"])])
        st.configure("Treeview.Heading", background=c["head"], foreground=c["fg"], bordercolor=c["border"],
                     lightcolor=c["head"], darkcolor=c["head"])
        st.map("Treeview.Heading", background=[("active", c["btn_hover"])])
        st.configure("TScrollbar", background=c["btn"], troughcolor=c["bg"], bordercolor=c["bg"],
                     arrowcolor=c["fg"], lightcolor=c["btn"], darkcolor=c["btn"])
        st.map("TScrollbar", background=[("disabled", c["bg"]), ("active", c["btn_hover"])],
               arrowcolor=[("disabled", c["border"])])
        st.configure("TPanedwindow", background=c["bg"])
        st.configure("TNotebook", background=c["bg"], bordercolor=c["border"], lightcolor=c["bg"],
                     darkcolor=c["bg"], tabmargins=(6, 4, 6, 0))
        st.configure("TNotebook.Tab", background=c["btn"], foreground=c["muted"], bordercolor=c["border"],
                     lightcolor=c["btn"], darkcolor=c["btn"], padding=(18, 5), font=self.bold_font)
        st.map("TNotebook.Tab",
               background=[("selected", c["bg"]), ("active", c["btn_hover"])],
               foreground=[("selected", c["fg"])],
               lightcolor=[("selected", c["bg"])], darkcolor=[("selected", c["bg"])])
        for name in ("TRadiobutton", "TCheckbutton"):
            st.configure(name, background=c["bg"], foreground=c["fg"], indicatorcolor=c["field"],
                         indicatorbackground=c["field"], indicatorforeground=c["sel_fg"],
                         upperbordercolor=c["border"], lowerbordercolor=c["border"])
            st.map(name, background=[("active", c["bg"])],
                   indicatorcolor=[("selected", c["sel"]), ("pressed", c["btn_press"])],
                   indicatorbackground=[("selected", c["sel"]), ("pressed", c["btn_press"])])
        st.configure("Sash", sashthickness=8)

        self.configure(bg=c["bg"])
        self.style_text(self.txt_dies)
        for menu in self.menus:
            menu.configure(bg=c["field"], fg=c["fg"], activebackground=c["sel"], activeforeground=c["sel_fg"],
                           selectcolor=c["fg"], disabledforeground=c["muted"], relief="flat", borderwidth=1)
        self.tree_sum.tag_configure("run", background=c["run"], font=self.bold_font)
        self.tree_sum.tag_configure("bin", background=c["field"])
        self.tree_rec.tag_configure("even", background=c["field"])
        self.tree_rec.tag_configure("odd", background=c["odd"])
        self.style_text(self.txt_cmp)
        self.style_text(self.txt_help)
        st.configure("Version.TLabel", foreground=c["accent"])
        self._style_help_tags()
        for tree in (self.tree_cmp_sum, self.tree_cmp_die):
            tree.tag_configure("same", background=c["field"])
            tree.tag_configure("changed", background=c["cmp_changed"], font=self.bold_font)
            tree.tag_configure("missing", background=c["cmp_missing"], font=self.bold_font)
            tree.tag_configure("skipped", background=c["cmp_skipped"], foreground=c["muted"])

        # 下拉選單的清單是另外一個小視窗，要個別改顏色
        for opt, key in (("background", "field"), ("foreground", "fg"),
                         ("selectBackground", "sel"), ("selectForeground", "sel_fg")):
            self.option_add("*TCombobox*Listbox." + opt, c[key])
        for cb in self.comboboxes:
            try:
                pop = self.tk.eval("ttk::combobox::PopdownWindow %s" % cb)
                self.tk.call(pop + ".f.l", "configure", "-background", c["field"], "-foreground", c["fg"],
                             "-selectbackground", c["sel"], "-selectforeground", c["sel_fg"])
            except tk.TclError:
                pass
        self.after(30, lambda: self.apply_titlebar(self))

    def style_text(self, widget):
        c = self.colors
        widget.configure(bg=c["field"], fg=c["fg"], insertbackground=c["fg"],
                         selectbackground=c["sel"], selectforeground=c["sel_fg"],
                         relief="flat", borderwidth=0, highlightthickness=1,
                         highlightbackground=c["border"], highlightcolor=c["sel"])

    def apply_titlebar(self, window):
        """Windows 10 / 11：把視窗標題列也換成深色或淺色。其他系統略過。"""
        if sys.platform != "win32":
            return
        try:
            import ctypes
            hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
            value = ctypes.c_int(1 if self.dark else 0)
            for attr in (20, 19):  # 20 是新版 Windows 的代號，19 是較舊的 Windows 10
                if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                        hwnd, attr, ctypes.byref(value), ctypes.sizeof(value)) == 0:
                    break
        except Exception:
            pass

    def _on_theme_menu(self):
        self._apply_theme()

    # ---- 版面 ---------------------------------------------------------------

    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)  # 分頁區跟著視窗縮放，最下面是狀態列

        self.nb = ttk.Notebook(self)
        self.nb.grid(row=0, column=0, sticky="nsew", padx=4, pady=(6, 0))
        page = self.page_rec = ttk.Frame(self.nb)
        self.nb.add(page, text="記錄")
        page.columnconfigure(0, weight=1)
        page.rowconfigure(2, weight=1)  # 中間的表格區跟著視窗縮放

        # 輸入列
        box = ttk.LabelFrame(page, text="新增記錄", padding=8)
        box.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        box.columnconfigure(10, weight=1)  # Die 輸入欄跟著視窗變寬

        self.var_date = tk.StringVar(value=date.today().isoformat())
        self.var_tool = tk.StringVar()
        self.var_wafer = tk.StringVar()
        self.var_run = tk.StringVar(value="1")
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

        ttk.Label(box, text="Run").grid(row=0, column=6, padx=(0, 4))
        self.ent_run = ttk.Entry(box, textvariable=self.var_run, width=4, justify="center")
        self.ent_run.grid(row=0, column=7, padx=(0, 12))

        ttk.Label(box, text="Bin").grid(row=0, column=8, padx=(0, 4))
        self.ent_bin = ttk.Entry(box, textvariable=self.var_bin, width=6)
        self.ent_bin.grid(row=0, column=9, sticky="w")

        ttk.Label(box, text="Die 編號").grid(row=1, column=0, sticky="w", padx=(0, 4), pady=(8, 0))
        self.ent_dies = ttk.Entry(box, textvariable=self.var_dies)
        self.ent_dies.grid(row=1, column=1, columnspan=10, sticky="ew", padx=(0, 8), pady=(8, 0))

        ttk.Button(box, text="新增 (Enter)", style="Add.TButton", command=self._add) \
            .grid(row=1, column=11, pady=(8, 0))

        ttk.Label(
            box, style="Muted.TLabel",
            text="Die 可一次輸入多顆：用逗號或空白分隔，連續編號可寫成 1-5。例如  3, 5, 7-9, 12"
                 "　｜　Run：第一次量測填 1，重測填 2、3...，之後可以在「對比」頁比較",
        ).grid(row=2, column=0, columnspan=12, sticky="w", pady=(6, 0))

        for w in (self.ent_date, self.ent_tool, self.ent_wafer, self.ent_run, self.ent_bin, self.ent_dies):
            w.bind("<Return>", lambda e: self._add())

        # 工具列：篩選 + 匯入匯出 + 設定
        bar = ttk.Frame(page, padding=(10, 2))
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
        self.comboboxes = [self.ent_tool, self.ent_wafer, self.cmb_f_date, self.cmb_f_tool, self.cmb_f_wafer]

        right = ttk.Frame(bar)
        right.grid(row=0, column=9, sticky="e")
        ttk.Button(right, text="匯入 CSV", command=self._import_csv).pack(side="left", padx=2)

        mb = ttk.Menubutton(right, text="匯出", width=5)
        menu = tk.Menu(mb, tearoff=False)
        # 依用途分兩區；灰色的那一行是說明，不能點
        menu.add_command(label="要印出來核對、給人看　→　用 Excel", state="disabled")
        menu.add_command(label="　　Excel 報表 (.xlsx)　欄寬調好、每片 wafer 底色分組、附各 Bin 小計",
                         command=self._export_xlsx)
        menu.add_separator()
        menu.add_command(label="要搬到別台電腦、備份、之後再匯入　→　用 CSV", state="disabled")
        menu.add_command(label="　　CSV 明細　每顆 die 一列（可以再匯入）", command=self._export_detail)
        menu.add_command(label="　　CSV Bin 統計表　每個 Bin 一列，附 Die 編號清單（可以再匯入）",
                         command=self._export_summary)
        menu.add_command(label="　　CSV Bin 數量表　只有各 Bin 顆數，沒有 die 編號（不能匯入）",
                         command=self._export_counts)
        menu.add_separator()
        menu.add_command(label="匯出說明：哪一種做什麼用...", command=self.show_export_help)
        mb["menu"] = menu
        mb.pack(side="left", padx=2)
        self.menus.append(menu)

        mb2 = ttk.Menubutton(right, text="設定", width=5)
        menu2 = tk.Menu(mb2, tearoff=False)
        menu2.add_radiobutton(label="外觀：跟隨電腦的深色 / 淺色設定", value="auto",
                              variable=self.var_theme, command=self._on_theme_menu)
        menu2.add_radiobutton(label="外觀：固定淺色", value="light",
                              variable=self.var_theme, command=self._on_theme_menu)
        menu2.add_radiobutton(label="外觀：固定深色", value="dark",
                              variable=self.var_theme, command=self._on_theme_menu)
        menu2.add_separator()
        menu2.add_checkbutton(label="字體跟著視窗大小縮放", variable=self.var_autoscale,
                              command=self._update_font_for_window)
        mb2["menu"] = menu2
        mb2.pack(side="left", padx=2)
        self.menus.append(menu2)

        ttk.Button(right, text="A-", width=3, command=lambda: self._zoom(-1)).pack(side="left", padx=(12, 2))
        ttk.Button(right, text="A+", width=3, command=lambda: self._zoom(1)).pack(side="left", padx=2)

        # 中間：左邊統計表、右邊明細表，中間的分隔線可以拖
        paned = self.paned = ttk.PanedWindow(page, orient="horizontal")
        paned.grid(row=2, column=0, sticky="nsew", padx=10, pady=4)

        left = ttk.LabelFrame(paned, text="Bin 統計（每次量測的每個 Bin 有哪些 Die）", padding=6)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=3)
        left.rowconfigure(2, weight=1)  # 列 0 統計表、列 1 標題、列 2 Die 清單、列 3 按鈕

        self.tree_sum = ttk.Treeview(left, columns=("count", "dies"), show="tree headings", selectmode="browse")
        self.tree_sum.heading("#0", text="日期　Tool　Wafer ID　Run  /  Bin", anchor="w")
        self.tree_sum.heading("count", text="數量", anchor="center")
        self.tree_sum.heading("dies", text="Die 編號", anchor="w")
        self.tree_sum.column("count", anchor="center")
        self.tree_sum.column("dies", anchor="w")
        self.tree_sum.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree_sum.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree_sum.configure(yscrollcommand=sb.set)
        self.tree_sum.bind("<<TreeviewSelect>>", lambda e: self._show_selected_summary())
        self.tree_sum.bind("<Double-1>", self._on_summary_double_click)

        self.lbl_sel = ttk.Label(left, font=self.bold_font)
        self.lbl_sel.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 2))

        self.txt_dies = tk.Text(left, height=4, wrap="word", state="disabled",
                                font="TkTextFont", relief="solid", borderwidth=1, padx=6, pady=4)
        self.txt_dies.grid(row=2, column=0, sticky="nsew")
        sb2 = ttk.Scrollbar(left, orient="vertical", command=self.txt_dies.yview)
        sb2.grid(row=2, column=1, sticky="ns")
        self.txt_dies.configure(yscrollcommand=sb2.set)

        btns = ttk.Frame(left)
        btns.grid(row=3, column=0, columnspan=2, sticky="e", pady=(6, 0))
        ttk.Button(btns, text="編輯 Die 清單", command=self._edit_bin_dies).pack(side="left", padx=2)
        ttk.Button(btns, text="複製 Die 清單", command=self._copy_dies).pack(side="left", padx=2)
        ttk.Button(btns, text="修改 Tool 編號", command=self._rename_tool).pack(side="left", padx=2)
        ttk.Button(btns, text="修改 Run", command=self._change_run).pack(side="left", padx=2)
        ttk.Button(btns, text="刪除這次量測", command=self._delete_run).pack(side="left", padx=2)

        rightf = ttk.LabelFrame(paned, text="明細（點欄位名稱排序，雙擊改 Bin）", padding=6)
        rightf.columnconfigure(0, weight=1)
        rightf.rowconfigure(0, weight=1)

        self.rec_names = {"date": "日期", "tool": "Tool", "wafer": "Wafer ID", "run": "Run", "die": "Die", "bin": "Bin"}
        self.tree_rec = ttk.Treeview(rightf, columns=tuple(self.rec_names), show="headings", selectmode="extended")
        for col, text in self.rec_names.items():
            anchor = "w" if col in ("tool", "wafer") else "center"
            self.tree_rec.heading(col, text=text, anchor=anchor, command=lambda c=col: self._sort_by(c))
            self.tree_rec.column(col, anchor=anchor)
        self.tree_rec.grid(row=0, column=0, sticky="nsew")
        sb3 = ttk.Scrollbar(rightf, orient="vertical", command=self.tree_rec.yview)
        sb3.grid(row=0, column=1, sticky="ns")
        self.tree_rec.configure(yscrollcommand=sb3.set)
        self.tree_rec.bind("<Delete>", lambda e: self._delete_selected())
        self.tree_rec.bind("<Double-1>", self._on_record_double_click)

        btns2 = ttk.Frame(rightf)
        btns2.grid(row=1, column=0, columnspan=2, sticky="e", pady=(6, 0))
        ttk.Button(btns2, text="改選取的 Bin", command=self._change_bin_selected).pack(side="left", padx=2)
        ttk.Button(btns2, text="刪除選取 (Delete)", command=self._delete_selected).pack(side="left", padx=2)

        # 視窗縮放時由左邊的統計表吸收寬度變化，右邊明細維持剛好放得下所有欄位
        paned.add(left, weight=1)
        paned.add(rightf, weight=0)

        # 狀態列
        self.var_status = tk.StringVar()
        ttk.Label(self, textvariable=self.var_status, style="Status.TLabel", anchor="w", padding=(8, 3)) \
            .grid(row=1, column=0, sticky="ew")

        self._build_compare_page()
        self._build_help_page()
        self.nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        self._apply_column_widths()

        self.bind("<Control-plus>", lambda e: self._zoom(1))
        self.bind("<Control-equal>", lambda e: self._zoom(1))
        self.bind("<Control-minus>", lambda e: self._zoom(-1))

    # ---- 對比頁 -------------------------------------------------------------

    def _build_compare_page(self):
        page = self.page_cmp = ttk.Frame(self.nb)
        self.nb.add(page, text="對比")
        page.columnconfigure(0, weight=1)
        page.rowconfigure(3, weight=1)

        self.cmp_a = None      # 目前選的 A、B 兩次量測（date, tool, wafer, run）
        self.cmp_b = None
        self.cmp_runs = {}     # 下拉選單的文字 -> 量測
        self.cmp_result = None
        self.cmp_groups = {}   # 變化統計 iid -> die 清單
        self.cmp_wafer_picked = False  # 使用者有沒有自己選過 Wafer；沒選過就自動挑最近有重測的那片

        box = ttk.LabelFrame(page, text="選擇要對比的兩次量測（同一片 wafer）", padding=8)
        box.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        self.var_c_wafer = tk.StringVar()
        self.var_c_a = tk.StringVar()
        self.var_c_b = tk.StringVar()
        ttk.Label(box, text="Wafer ID").grid(row=0, column=0, padx=(0, 4))
        self.cmb_c_wafer = ttk.Combobox(box, textvariable=self.var_c_wafer, state="readonly", width=16)
        self.cmb_c_wafer.grid(row=0, column=1, padx=(0, 14))
        ttk.Label(box, text="之前 (A)").grid(row=0, column=2, padx=(0, 4))
        self.cmb_c_a = ttk.Combobox(box, textvariable=self.var_c_a, state="readonly", width=34)
        self.cmb_c_a.grid(row=0, column=3, padx=(0, 14))
        ttk.Label(box, text="之後 (B)").grid(row=0, column=4, padx=(0, 4))
        self.cmb_c_b = ttk.Combobox(box, textvariable=self.var_c_b, state="readonly", width=34)
        self.cmb_c_b.grid(row=0, column=5, padx=(0, 10))
        ttk.Button(box, text="A、B 對調", command=self._cmp_swap).grid(row=0, column=6)
        self.cmb_c_wafer.bind("<<ComboboxSelected>>", lambda e: self._cmp_wafer_changed())
        self.cmb_c_a.bind("<<ComboboxSelected>>", lambda e: self._cmp_pick())
        self.cmb_c_b.bind("<<ComboboxSelected>>", lambda e: self._cmp_pick())
        self.comboboxes += [self.cmb_c_wafer, self.cmb_c_a, self.cmb_c_b]

        opt = ttk.Frame(page, padding=(10, 2))
        opt.grid(row=1, column=0, sticky="ew")
        opt.columnconfigure(4, weight=1)
        self.var_c_partial = tk.BooleanVar(value=bool(self.settings.get("cmp_partial", True)))
        self.var_c_diff = tk.BooleanVar(value=False)
        ttk.Label(opt, text="B 沒出現的 die：").grid(row=0, column=0)
        ttk.Radiobutton(opt, text="視為沒重測（B 只記重測的那幾顆）", value=True, variable=self.var_c_partial,
                        command=self._refresh_compare).grid(row=0, column=1, padx=(0, 10))
        ttk.Radiobutton(opt, text="視為 B 沒有記錄（兩次都整片記）", value=False, variable=self.var_c_partial,
                        command=self._refresh_compare).grid(row=0, column=2, padx=(0, 18))
        ttk.Checkbutton(opt, text="只看有差異的", variable=self.var_c_diff,
                        command=self._refresh_compare).grid(row=0, column=3)
        ttk.Button(opt, text="匯出對比 Excel", style="Add.TButton", command=self._export_compare) \
            .grid(row=0, column=5, sticky="e")

        self.lbl_cmp = ttk.Label(page, font=self.bold_font, padding=(12, 6), justify="left")
        self.lbl_cmp.grid(row=2, column=0, sticky="w")

        paned = self.paned_cmp = ttk.PanedWindow(page, orient="horizontal")
        paned.grid(row=3, column=0, sticky="nsew", padx=10, pady=4)

        left = ttk.LabelFrame(paned, text="Bin 變化統計（A 的 bin → B 的 bin）", padding=6)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=3)
        left.rowconfigure(2, weight=1)
        self.tree_cmp_sum = ttk.Treeview(left, columns=("change", "count", "dies"), show="headings",
                                         selectmode="browse")
        for col, text, anchor in (("change", "變化", "w"), ("count", "數量", "center"), ("dies", "Die 編號", "w")):
            self.tree_cmp_sum.heading(col, text=text, anchor=anchor)
            self.tree_cmp_sum.column(col, anchor=anchor)
        self.tree_cmp_sum.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree_cmp_sum.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree_cmp_sum.configure(yscrollcommand=sb.set)
        self.tree_cmp_sum.bind("<<TreeviewSelect>>", lambda e: self._cmp_show_selected())
        self.lbl_cmp_sel = ttk.Label(left, font=self.bold_font)
        self.lbl_cmp_sel.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 2))
        self.txt_cmp = tk.Text(left, height=4, wrap="word", state="disabled", font="TkTextFont", padx=6, pady=4)
        self.txt_cmp.grid(row=2, column=0, sticky="nsew")
        sb2 = ttk.Scrollbar(left, orient="vertical", command=self.txt_cmp.yview)
        sb2.grid(row=2, column=1, sticky="ns")
        self.txt_cmp.configure(yscrollcommand=sb2.set)
        ttk.Button(left, text="複製 Die 清單", command=self._cmp_copy) \
            .grid(row=3, column=0, columnspan=2, sticky="e", pady=(6, 0))

        right = ttk.LabelFrame(paned, text="每顆 Die 前後對照", padding=6)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.tree_cmp_die = ttk.Treeview(right, columns=("die", "a", "b", "result"), show="headings",
                                         selectmode="extended")
        for col, text, anchor in (("die", "Die", "center"), ("a", "之前 (A)", "center"), ("b", "之後 (B)", "center"),
                                  ("result", "結果", "w")):
            self.tree_cmp_die.heading(col, text=text, anchor=anchor)
            self.tree_cmp_die.column(col, anchor=anchor)
        self.tree_cmp_die.grid(row=0, column=0, sticky="nsew")
        sb3 = ttk.Scrollbar(right, orient="vertical", command=self.tree_cmp_die.yview)
        sb3.grid(row=0, column=1, sticky="ns")
        self.tree_cmp_die.configure(yscrollcommand=sb3.set)
        ttk.Label(right, style="Muted.TLabel", text="黃：bin 有變　橘：其中一次沒有記錄　灰：沒重測") \
            .grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

        paned.add(left, weight=1)
        paned.add(right, weight=0)

    def _on_tab_changed(self, event=None):
        if self.nb.index("current") == 1:
            self._refresh_compare()
        if self._fit_job is None:
            self._fit_job = self.after_idle(self._fit_detail_pane)

    def _cmp_runs_of(self, wafer):
        """某片 wafer 的所有量測，依日期、Tool、Run 排序，附顆數。"""
        counts = {}
        for r in self.records:
            if r["wafer"] == wafer:
                counts[run_key(r)] = counts.get(run_key(r), 0) + 1
        return [(run, counts[run]) for run in sorted(counts, key=run_sort_key)]

    def _cmp_default_wafer(self):
        """預設挑有兩次以上量測、而且最近有記錄的那片。"""
        best = ""
        for r in reversed(self.records):
            if len(self._cmp_runs_of(r["wafer"])) >= 2:
                return r["wafer"]
            best = best or r["wafer"]
        return best

    def _cmp_wafer_changed(self):
        self.cmp_wafer_picked = True
        self.cmp_a = self.cmp_b = None
        self._refresh_compare()

    def _cmp_pick(self):
        self.cmp_a = self.cmp_runs.get(self.var_c_a.get())
        self.cmp_b = self.cmp_runs.get(self.var_c_b.get())
        self._refresh_compare()

    def _cmp_swap(self):
        self.cmp_a, self.cmp_b = self.cmp_b, self.cmp_a
        self._refresh_compare()

    def _refresh_compare(self):
        """重新整理對比頁：下拉選單、變化統計、每顆 die 對照。"""
        wafers = self._wafers()
        self.cmb_c_wafer["values"] = wafers
        if self.var_c_wafer.get() not in wafers:
            self.cmp_wafer_picked = False
        if not self.cmp_wafer_picked:
            default = self._cmp_default_wafer()
            if default != self.var_c_wafer.get():
                self.var_c_wafer.set(default)
                self.cmp_a = self.cmp_b = None
        wafer = self.var_c_wafer.get()
        runs = self._cmp_runs_of(wafer) if wafer else []
        labels = {}
        for run, n in runs:
            labels[run] = "Run %d　%s　%s（%d 顆）" % (run[3], run[0], tool_text(run[1]), n)
        self.cmp_runs = {label: run for run, label in labels.items()}
        if self.cmp_a not in labels or self.cmp_b not in labels:  # 預設：最早的當 A，最晚的當 B
            self.cmp_a = runs[0][0] if runs else None
            self.cmp_b = runs[-1][0] if len(runs) >= 2 else None
        for cmb, var, run in ((self.cmb_c_a, self.var_c_a, self.cmp_a), (self.cmb_c_b, self.var_c_b, self.cmp_b)):
            cmb["values"] = list(self.cmp_runs)
            var.set(labels.get(run, ""))

        self.tree_cmp_sum.delete(*self.tree_cmp_sum.get_children())
        self.tree_cmp_die.delete(*self.tree_cmp_die.get_children())
        self.cmp_groups = {}
        self.cmp_result = None
        partial = bool(self.var_c_partial.get())
        if not self.records:
            headline = "還沒有任何記錄。請先到「記錄」頁新增。"
        elif len(runs) < 2:
            headline = ("Wafer %s 只有一次量測，沒有東西可以對比。\n"
                        "重測時在「記錄」頁把 Run 改成 2 再記一次，就能回來這裡對比。" % wafer)
        elif self.cmp_a == self.cmp_b:
            headline = "A 和 B 選了同一次量測，請選兩次不同的。"
        else:
            result = self.cmp_result = compare_runs(self.records, self.cmp_a, self.cmp_b, partial)
            headline = cmp_headline(result)
            for kind, ba, bb, dies in result["groups"]:
                iid = self.tree_cmp_sum.insert(
                    "", "end", tags=(cmp_style(kind, partial),),
                    values=(cmp_change_text(kind, ba, bb, partial), len(dies), ", ".join(map(str, dies))))
                self.cmp_groups[iid] = (cmp_change_text(kind, ba, bb, partial), dies)
            only_diff = bool(self.var_c_diff.get())
            for die, ba, bb, kind in result["rows"]:
                if only_diff and not cmp_is_difference(kind, partial):
                    continue
                text = cmp_result_text(kind, partial)
                if kind == CMP_CHANGED:
                    text = "有變　Bin %d → Bin %d" % (ba, bb)
                self.tree_cmp_die.insert(
                    "", "end", tags=(cmp_style(kind, partial),),
                    values=(die, "Bin %d" % ba if ba is not None else "沒有記錄",
                            "Bin %d" % bb if bb is not None else ("沒重測" if partial else "沒有記錄"), text))
        self.lbl_cmp.configure(text=headline)
        self._cmp_show_selected()

    def _cmp_show_selected(self):
        sel = self.tree_cmp_sum.selection()
        title, body = "點一下上面的列，這裡會列出完整的 Die 清單", ""
        if sel and sel[0] in self.cmp_groups:
            name, dies = self.cmp_groups[sel[0]]
            title = "%s　共 %d 顆" % (name, len(dies))
            body = ", ".join(map(str, dies))
        self.lbl_cmp_sel.configure(text=title)
        self.txt_cmp.configure(state="normal")
        self.txt_cmp.delete("1.0", "end")
        self.txt_cmp.insert("1.0", body)
        self.txt_cmp.configure(state="disabled")

    def _cmp_copy(self):
        sel = self.tree_cmp_sum.selection()
        if not sel or sel[0] not in self.cmp_groups:
            messagebox.showinfo(APP_TITLE, "請先在變化統計點選一列。")
            return
        name, dies = self.cmp_groups[sel[0]]
        self.clipboard_clear()
        self.clipboard_append(", ".join(map(str, dies)))
        self.var_status.set("已複製「%s」的 %d 顆 die 編號" % (name, len(dies)))

    def _export_compare(self):
        """把目前的對比匯出成 Excel：「對比摘要」和每顆 die 的對照表。"""
        if self.cmp_result is None:
            messagebox.showinfo(APP_TITLE, "目前沒有可以匯出的對比。請先選同一片 wafer 的兩次量測。")
            return
        only_diff = bool(self.var_c_diff.get())
        safe = re.sub(r"[^0-9A-Za-z_.-]+", "_", self.cmp_a[2]).strip("_") or "wafer"
        name = "bin_compare_%s_Run%d_vs_Run%d_%s.xlsx" % (
            safe, self.cmp_a[3], self.cmp_b[3], datetime.now().strftime("%Y%m%d_%H%M"))
        path = filedialog.asksaveasfilename(
            parent=self, title="匯出對比 Excel", initialdir=BASE_DIR, initialfile=name,
            defaultextension=".xlsx", filetypes=[("Excel 活頁簿", "*.xlsx")])
        if not path:
            return
        try:
            write_xlsx(path, build_compare_sheets(self.cmp_result, self.cmp_a, self.cmp_b, only_diff))
        except OSError as exc:
            messagebox.showerror(APP_TITLE, "匯出失敗：%s\n（檔案如果正在 Excel 開著，請先關掉）" % exc)
            return
        self.var_status.set("已匯出對比 Excel%s：%s" % ("（Die 對照只含有差異的）" if only_diff else "", path))

    # ---- 使用說明頁 ----------------------------------------------------------

    def _build_help_page(self):
        page = self.page_help = ttk.Frame(self.nb)
        self.nb.add(page, text="使用說明")
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        head = ttk.Frame(page, padding=(16, 12, 16, 8))
        head.grid(row=0, column=0, sticky="ew")
        head.columnconfigure(0, weight=1)
        ttk.Label(head, text="Wafer Bin 記錄工具", font=self.h1_font).grid(row=0, column=0, sticky="w")
        self.lbl_version = ttk.Label(head, text="版本 %s" % APP_VERSION, font=self.h1_font, style="Version.TLabel")
        self.lbl_version.grid(row=0, column=1, sticky="e")
        how = "打包好的執行檔 (.exe)" if FROZEN else "Python %s" % platform.python_version()
        self.lbl_about = ttk.Label(
            head, style="Muted.TLabel", justify="left",
            text="資料檔：%s\n執行方式：%s　｜　授權：MIT License" % (DATA_FILE, how))
        self.lbl_about.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

        body = ttk.Frame(page, padding=(10, 0, 10, 8))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        self.txt_help = tk.Text(body, wrap="word", state="disabled", font="TkTextFont", cursor="arrow",
                                padx=20, pady=12)
        self.txt_help.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(body, orient="vertical", command=self.txt_help.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.txt_help.configure(yscrollcommand=sb.set)

        self.txt_help.configure(state="normal")
        for kind, text in parse_help(HELP_TEXT):
            self.txt_help.insert("end", ("•  " + text if kind == "bullet" else text) + "\n", kind)
        self.txt_help.configure(state="disabled")

    def _style_help_tags(self):
        """使用說明的排版：標題大小、縮排、顏色都跟著字體和深淺色。"""
        if not hasattr(self, "txt_help"):
            return
        c = self.colors
        unit = tkfont.nametofont("TkTextFont").measure("中")
        t = self.txt_help
        t.tag_configure("h1", font=self.h1_font, foreground=c["accent"], spacing1=unit, spacing3=unit // 3)
        t.tag_configure("h2", font=self.h2_font, foreground=c["fg"], spacing1=unit // 2, spacing3=unit // 4)
        t.tag_configure("body", spacing1=2, spacing2=2, spacing3=2)
        t.tag_configure("step", lmargin1=unit // 2, lmargin2=int(unit * 1.9), spacing1=2, spacing2=2, spacing3=2)
        t.tag_configure("bullet", lmargin1=unit, lmargin2=int(unit * 2.3), spacing1=2, spacing2=2, spacing3=2)
        t.tag_configure("gap", font=self.gap_font)

    # ---- 對話框（測試時可以替換）----------------------------------------------

    def ask_text(self, title, prompt, initial="", multiline=False):
        return TextDialog(self, title, prompt, initial, multiline).result

    def show_export_help(self, wait=True):
        return HelpDialog(self, wait)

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

        run_no = parse_run(self.var_run.get())
        if run_no is None:
            messagebox.showwarning(APP_TITLE, "Run 請輸入 1、2、3 這種數字（第一次量測是 1，重測是 2）。")
            self.ent_run.focus_set()
            return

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

        run = (d, tool, wafer, run_no)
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
                "%s / Tool %s / Wafer %s / Run %d 這次量測裡，有 %d 顆 die 已經記錄成別的 bin：\n\n%s\n\n"
                "要把它們改成 Bin %d 嗎？\n"
                "（如果這是重測的結果，請按取消，把 Run 改成下一個編號再新增，兩次才能對比）\n\n"
                "是：改成 Bin %d\n否：這幾顆維持原樣，其他照常新增\n取消：全部都不要新增"
                % (d, tool, wafer, run_no, len(conflict), "\n".join(lines), bin_no, bin_no))
            if ans is None:
                return
            overwrite = ans

        for die in new:
            self.records.append({"date": d, "tool": tool, "wafer": wafer, "run": run_no, "die": die, "bin": bin_no})
        updated = 0
        if overwrite:
            for r in conflict:
                r["bin"] = bin_no
                updated += 1

        if not self._save():
            return

        parts = ["%s / Tool %s / Wafer %s / Run %d / Bin %d：新增 %d 顆" % (d, tool, wafer, run_no, bin_no, len(new))]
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
        self.var_run.set(str(run_no))
        self.var_dies.set("")
        self._refresh(select=(run, bin_no))
        self.var_status.set("，".join(parts))
        self.ent_dies.focus_set()

    # ---- 編輯 ---------------------------------------------------------------

    def _on_record_double_click(self, event):
        if self.tree_rec.identify_region(event.x, event.y) == "cell":
            self._change_bin_selected()

    def _on_summary_double_click(self, event):
        iid = self.tree_sum.identify_row(event.y)
        if iid in self.sum_bins:
            self.tree_sum.selection_set(iid)
            self._edit_bin_dies()
            return "break"
        return None

    def _change_bin_selected(self):
        """把明細表選取的那幾顆 die 改成另一個 bin。"""
        sel = self.tree_rec.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "請先在右邊的明細表選取要改的 die（可按住 Ctrl 或 Shift 多選）。")
            return
        keys = {self.rec_rows[iid] for iid in sel}
        targets = [r for r in self.records if rec_key(r) in keys]
        current = sorted({r["bin"] for r in targets})
        initial = str(current[0]) if len(current) == 1 else ""
        text = initial
        while True:
            text = self.ask_text(
                "改 Bin",
                "選取了 %d 顆 die，目前是 Bin %s。\n要改成 Bin 幾？" % (len(targets), "、".join(map(str, current))),
                text)
            if text is None:
                return
            new_bin = parse_bin(text)
            if new_bin is not None:
                break
            messagebox.showwarning(APP_TITLE, "Bin 請輸入數字，例如 2。")
        changed = 0
        for r in targets:
            if r["bin"] != new_bin:
                r["bin"] = new_bin
                changed += 1
        if not changed:
            self.var_status.set("選取的 die 本來就是 Bin %d，沒有變更" % new_bin)
            return
        if self._save():
            self._refresh()
            self._select_records(keys)
            self.var_status.set("已把 %d 顆 die 改成 Bin %d" % (changed, new_bin))

    def _select_records(self, keys):
        iids = [iid for iid, key in self.rec_rows.items() if key in keys]
        if iids:
            self.tree_rec.selection_set(iids)
            self.tree_rec.see(iids[0])

    def _edit_bin_dies(self):
        """直接編輯某次量測、某個 bin 底下有哪些 die。"""
        sel = self.tree_sum.selection()
        if not sel or sel[0] not in self.sum_bins:
            messagebox.showinfo(APP_TITLE, "請先在左邊的統計表點選一個 Bin 的列。")
            return
        run = self.sum_runs[sel[0]]
        b, old_dies = self.sum_bins[sel[0]]
        d, tool, wafer, run_no = run
        text = ", ".join(map(str, old_dies))
        while True:
            text = self.ask_text(
                "編輯 Die 清單",
                "%s　Bin %d\n\n"
                "直接增加或刪掉 die 編號，改完按確定。\n"
                "用逗號或空白分隔，連續編號可寫成 1-5。" % (run_text(run), b),
                text, multiline=True)
            if text is None:
                return
            dies, bad = parse_dies(text)
            if not bad:
                break
            messagebox.showwarning(APP_TITLE, "下面這些看不懂，請修正：\n\n" + "、".join(bad[:20]))

        old, new = set(old_dies), set(dies)
        removed, added = old - new, new - old
        if not removed and not added:
            self.var_status.set("Die 清單沒有變更")
            return
        in_run = {r["die"]: r for r in self.records if run_key(r) == run}
        moving = sorted((die for die in added if die in in_run), key=int)  # 這幾顆目前在別的 bin
        fresh = added - set(moving)

        move = False
        if moving:
            lines = ["Die %d：目前是 Bin %d" % (die, in_run[die]["bin"]) for die in moving[:15]]
            if len(moving) > 15:
                lines.append("...另外還有 %d 顆" % (len(moving) - 15))
            ans = messagebox.askyesnocancel(
                APP_TITLE,
                "你加進來的 die 裡，有 %d 顆在這次量測已經記錄成別的 bin：\n\n%s\n\n"
                "要把它們搬到 Bin %d 嗎？\n\n是：搬到 Bin %d\n否：這幾顆維持原樣\n取消：全部都不要改"
                % (len(moving), "\n".join(lines), b, b))
            if ans is None:
                return
            move = ans
        if removed:
            shown = ", ".join(map(str, sorted(removed)[:30])) + (" ..." if len(removed) > 30 else "")
            if not messagebox.askyesno(
                    APP_TITLE,
                    "會從 Bin %d 移除 %d 顆 die，這些 die 的記錄會被刪除：\n\n%s\n\n確定嗎？"
                    % (b, len(removed), shown)):
                return

        self.records = [r for r in self.records if not (run_key(r) == run and r["bin"] == b and r["die"] in removed)]
        for die in sorted(fresh):
            self.records.append({"date": d, "tool": tool, "wafer": wafer, "run": run_no, "die": die, "bin": b})
        moved = 0
        if move:
            for die in moving:
                in_run[die]["bin"] = b
                moved += 1
        if not (removed or fresh or moved):
            self.var_status.set("Die 清單沒有變更")
            return
        if self._save():
            self._refresh(select=(run, b))
            parts = []
            if fresh:
                parts.append("新增 %d 顆" % len(fresh))
            if moved:
                parts.append("從別的 bin 搬入 %d 顆" % moved)
            if removed:
                parts.append("移除 %d 顆" % len(removed))
            self.var_status.set("Bin %d：%s" % (b, "，".join(parts)))

    # ---- 刪除 / 修改 Tool ----------------------------------------------------

    def _delete_selected(self):
        sel = self.tree_rec.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "請先在右邊的明細表選取要刪除的列（可按住 Ctrl 或 Shift 多選）。")
            return
        keys = {self.rec_rows[iid] for iid in sel}
        if not messagebox.askyesno(APP_TITLE, "確定要刪除選取的 %d 筆記錄嗎？" % len(keys)):
            return
        self.records = [r for r in self.records if rec_key(r) not in keys]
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
                "確定要刪除這次量測的全部 %d 筆記錄嗎？\n\n日期 %s\nTool %s\nWafer %s\nRun %d\n\n這個動作無法復原。"
                % (n, run[0], tool_text(run[1]), run[2], run[3])):
            return
        self.records = [r for r in self.records if run_key(r) != run]
        if self._save():
            self._refresh()
            self.var_status.set("已刪除 %s（%d 筆）" % (run_text(run), n))

    def _rename_tool(self):
        run = self._selected_run()
        if run is None:
            messagebox.showinfo(APP_TITLE, "請先在左邊的統計表點選要修改的那次量測。")
            return
        new = self.ask_text(
            "修改 Tool 編號",
            "%s\n目前的 Tool 編號：%s\n\n請輸入新的 Tool 編號：" % (run_text(run), tool_text(run[1])),
            run[1])
        if new is None:
            return
        new = match_existing(new.strip(), self._tools())
        if not new:
            messagebox.showwarning(APP_TITLE, "Tool 編號不能是空白。")
            return
        if new == run[1]:
            return
        target = (run[0], new, run[2], run[3])
        if any(run_key(r) == target for r in self.records):
            messagebox.showwarning(
                APP_TITLE,
                "%s\n已經有另一次量測的記錄，無法合併。\n請先確認是不是同一次量測，或改用另一個 Run 編號。"
                % run_text(target))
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

    def _change_run(self):
        """把選取的那次量測改成另一個 Run 編號（例如把記在 Run 1 的重測資料改成 Run 2）。"""
        run = self._selected_run()
        if run is None:
            messagebox.showinfo(APP_TITLE, "請先在左邊的統計表點選要修改的那次量測。")
            return
        text = str(run[3])
        while True:
            text = self.ask_text("修改 Run 編號", "%s\n\n請輸入新的 Run 編號（1、2、3...）：" % run_text(run), text)
            if text is None:
                return
            new = parse_run(text) if text.strip() else None
            if new is not None:
                break
            messagebox.showwarning(APP_TITLE, "Run 請輸入 1、2、3 這種數字。")
        if new == run[3]:
            return
        target = run[:3] + (new,)
        if any(run_key(r) == target for r in self.records):
            messagebox.showwarning(
                APP_TITLE, "%s\n已經有記錄了，無法合併。請改用另一個 Run 編號。" % run_text(target))
            return
        n = 0
        for r in self.records:
            if run_key(r) == run:
                r["run"] = new
                n += 1
        if self._save():
            self._refresh(select=(target, None))
            self.var_status.set("已把 %d 筆記錄改成 Run %d" % (n, new))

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
        self._refresh_compare()

    def _refresh_summary(self, shown, select=None):
        if select is None:  # 重新整理後盡量維持原本選取的那一列
            cur = self.tree_sum.selection()
            if cur and cur[0] in self.sum_runs:
                select = (self.sum_runs[cur[0]], self.sum_bins.get(cur[0], (None,))[0])
        self.tree_sum.delete(*self.tree_sum.get_children())
        self.sum_runs, self.sum_bins = {}, {}
        target = None
        parent, cur_run, total = None, None, 0
        for d, tool, wafer, run_no, b, dies in build_summary(shown) + [(None,) * 6]:
            run = (d, tool, wafer, run_no)
            if run != cur_run:
                if parent is not None:  # 上一組結束，補上合計
                    self.tree_sum.set(parent, "count", total)
                if d is None:
                    break
                parent = self.tree_sum.insert(
                    "", "end", open=True, tags=("run",),
                    text=run_text(run))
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
        self.rec_rows = {}
        rows = sorted(shown, key=lambda r: run_sort_key(run_key(r)) + (r["die"],))
        keyfn = {
            "date": lambda r: r["date"],
            "tool": lambda r: natural_key(r["tool"]),
            "wafer": lambda r: natural_key(r["wafer"]),
            "run": lambda r: r["run"],
            "die": lambda r: r["die"],
            "bin": lambda r: r["bin"],
        }[self.sort_col]
        rows.sort(key=keyfn, reverse=self.sort_desc)  # 穩定排序：同值時維持日期、Tool、Wafer、Die 順序
        for n, r in enumerate(rows):
            iid = self.tree_rec.insert(
                "", "end", tags=("odd" if n % 2 else "even",),
                values=(r["date"], tool_text(r["tool"]), r["wafer"], r["run"], r["die"], r["bin"]))
            self.rec_rows[iid] = rec_key(r)
        for col, text in self.rec_names.items():
            mark = (" ▼" if self.sort_desc else " ▲") if col == self.sort_col else ""
            self.tree_rec.heading(col, text=text + mark)

    def _show_selected_summary(self):
        sel = self.tree_sum.selection()
        iid = sel[0] if sel else None
        body = ""
        if iid in self.sum_bins:
            b, dies = self.sum_bins[iid]
            title = "%s　Bin %d　共 %d 顆" % (run_text(self.sum_runs[iid]), b, len(dies))
            body = ", ".join(map(str, dies))
        elif iid in self.sum_runs:
            title = "%s（點底下的 Bin 看 Die 清單）" % run_text(self.sum_runs[iid])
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

    def _write_csv(self, path, header, rows, note=""):
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:  # utf-8-sig 讓 Excel 直接開不會亂碼
                w = csv.writer(f)
                w.writerow(header)
                w.writerows(rows)
        except OSError as exc:
            messagebox.showerror(APP_TITLE, "匯出失敗：%s\n（檔案如果正在 Excel 開著，請先關掉）" % exc)
            return
        self.var_status.set("已匯出 CSV%s：%d 列，檔案 %s" % (note, len(rows), path))

    def _export(self, kind, header, rows):
        if not rows:
            messagebox.showinfo(APP_TITLE, "目前沒有資料可以匯出。")
            return
        path = self._ask_csv_path(kind)
        if path:
            note = "（只有顆數，不能再匯入）" if kind == "count" else "（可以用「匯入 CSV」讀回來）"
            self._write_csv(path, header, rows, note)

    def _export_counts(self):
        """Bin 數量表：每次量測的每個 bin 一列。匯出的是目前篩選後顯示的資料。"""
        self._export("count", ("日期", "Tool", "Wafer ID", "Run", "Bin", "數量"),
                     [(d, tool_text(t), w, run, b, len(dies))
                      for d, t, w, run, b, dies in build_summary(self._shown())])

    def _export_summary(self):
        self._export("summary", ("日期", "Tool", "Wafer ID", "Run", "Bin", "數量", "Die 編號"),
                     [(d, tool_text(t), w, run, b, len(dies), ", ".join(map(str, dies)))
                      for d, t, w, run, b, dies in build_summary(self._shown())])

    def _export_detail(self):
        recs = sorted(self._shown(), key=lambda r: run_sort_key(run_key(r)) + (r["die"],))
        self._export("detail", ("日期", "Tool", "Wafer ID", "Run", "Die", "Bin"),
                     [(r["date"], tool_text(r["tool"]), r["wafer"], r["run"], r["die"], r["bin"]) for r in recs])

    def _export_xlsx(self):
        """Excel 報表：打開就是排好的，不用自己拉欄寬。匯出的是目前篩選後顯示的資料。"""
        shown = self._shown()
        if not shown:
            messagebox.showinfo(APP_TITLE, "目前沒有資料可以匯出。")
            return
        name = "bin_report_%s.xlsx" % datetime.now().strftime("%Y%m%d_%H%M")
        path = filedialog.asksaveasfilename(
            parent=self, title="匯出 Excel 報表", initialdir=BASE_DIR, initialfile=name,
            defaultextension=".xlsx", filetypes=[("Excel 活頁簿", "*.xlsx")])
        if not path:
            return
        try:
            write_xlsx(path, build_report_sheets(shown))
        except OSError as exc:
            messagebox.showerror(APP_TITLE, "匯出失敗：%s\n（檔案如果正在 Excel 開著，請先關掉）" % exc)
            return
        runs = {run_key(r) for r in shown}
        self.var_status.set("已匯出 Excel 報表（給人看、列印用）：%d 次量測、%d 顆 die，檔案 %s"
                            % (len(runs), len(shown), path))

    # ---- 匯入 ---------------------------------------------------------------

    def _import_csv(self):
        path = filedialog.askopenfilename(
            parent=self, title="匯入 CSV（本程式匯出的「明細」或「Bin 統計表」）", initialdir=BASE_DIR,
            filetypes=[("CSV 檔", "*.csv"), ("所有檔案", "*.*")])
        if not path:
            return
        name = os.path.basename(path)
        try:
            incoming, errors, notes = parse_import_rows(read_csv_rows(path))
        except (OSError, ValueError, csv.Error) as exc:
            messagebox.showerror(APP_TITLE, "讀不了這個檔案：\n%s\n\n%s" % (name, exc))
            return
        if errors:
            more = "\n...另外還有 %d 個問題" % (len(errors) - 12) if len(errors) > 12 else ""
            messagebox.showwarning(
                APP_TITLE,
                "%s 有問題，沒有任何資料被匯入：\n\n%s%s" % (name, "\n".join(errors[:12]), more))
            return

        # Tool、Wafer 的大小寫沿用現有記錄的寫法；檔案裡彼此不同寫法的也統一成第一次出現的
        tools, wafers = self._tools(), self._wafers()
        for r in incoming:
            r["tool"] = match_existing(r["tool"], tools) if r["tool"] else ""
            r["wafer"] = match_existing(r["wafer"], wafers)
            if r["tool"] and r["tool"] not in tools:
                tools.append(r["tool"])
            if r["wafer"] not in wafers:
                wafers.append(r["wafer"])

        index = {rec_key(r): r for r in self.records}
        new, same, conflict = [], 0, []
        for r in incoming:
            cur = index.get(rec_key(r))
            if cur is None:
                new.append(r)
            elif cur["bin"] == r["bin"]:
                same += 1
            else:
                conflict.append((cur, r))

        runs = {run_key(r) for r in incoming}
        summary = ("檔案：%s\n共 %d 顆 die、%d 次量測\n\n"
                   "　新的記錄：%d 顆\n　已經有而且 bin 相同：%d 顆\n　已經有但 bin 不同：%d 顆"
                   % (name, len(incoming), len(runs), len(new), same, len(conflict)))
        if notes:
            summary += "\n\n注意：" + "\n".join(notes)

        overwrite = False
        if conflict:
            lines = ["%s / %s / %s / Run %d / Die %d：現有 Bin %d，檔案 Bin %d"
                     % (c["date"], tool_text(c["tool"]), c["wafer"], c["run"], c["die"], c["bin"], r["bin"])
                     for c, r in conflict[:10]]
            if len(conflict) > 10:
                lines.append("...另外還有 %d 顆" % (len(conflict) - 10))
            ans = messagebox.askyesnocancel(
                APP_TITLE,
                "%s\n\nbin 不同的有：\n%s\n\n"
                "是：用檔案裡的 bin 覆蓋現有記錄\n否：保留現有記錄，只加入新的\n取消：不匯入"
                % (summary, "\n".join(lines)))
            if ans is None:
                return
            overwrite = ans
        elif not new:
            messagebox.showinfo(APP_TITLE, summary + "\n\n檔案裡的資料都已經有了，不需要匯入。")
            return
        elif not messagebox.askokcancel(APP_TITLE, summary + "\n\n要匯入嗎？"):
            return
        if not new and not (overwrite and conflict):
            self.var_status.set("沒有匯入任何資料")
            return

        backup = ""
        if os.path.exists(DATA_FILE):  # 匯入前自動留一份備份，萬一匯錯可以拿回來
            backup = os.path.join(BASE_DIR, "bin_records.before_import_%s.json"
                                  % datetime.now().strftime("%Y%m%d_%H%M%S"))
            try:
                shutil.copy2(DATA_FILE, backup)
            except OSError:
                backup = ""

        self.records.extend(new)
        updated = 0
        if overwrite:
            for cur, r in conflict:
                cur["bin"] = r["bin"]
                updated += 1
        if not self._save():
            return
        for v in (self.var_f_date, self.var_f_tool, self.var_f_wafer):
            v.set(ALL)
        self._refresh()
        msg = "匯入完成：新增 %d 顆" % len(new)
        if updated:
            msg += "，覆蓋 bin %d 顆" % updated
        elif conflict:
            msg += "，保留現有 %d 顆" % len(conflict)
        if backup:
            msg += "。匯入前的備份：%s" % os.path.basename(backup)
        self.var_status.set(msg)


def main():
    if "--version" in sys.argv[1:]:  # 給打包腳本和除錯用：印出版本和資料夾就結束，不開視窗
        print(APP_VERSION)
        print(BASE_DIR)
        return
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
