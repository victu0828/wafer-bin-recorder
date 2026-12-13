#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
發布新版本：改版本號、寫更新記錄、commit、打 tag。

用法（在 repo 資料夾裡執行）：
    python release.py v5.1 "修正匯入 CSV 時的錯誤" "對比頁加上排序"
    python release.py v5.1 "修正匯入 CSV 時的錯誤" --dry-run     只顯示會做什麼

做完之後再推上去：
    git push origin main --tags
"""

import os
import re
import subprocess
import sys
import tempfile
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
PROGRAM = os.path.join(HERE, "bin_recorder.py")
README = os.path.join(HERE, "README.txt")
LAUNCHER = os.path.join(HERE, "run_bin_recorder.bat")
CHANGELOG = os.path.join(HERE, "CHANGELOG.md")
CHANGELOG_HEADER = "# 更新記錄\n\n每個版本對應一個同名的 git tag。最新的版本在最上面。\n"


def git(*args, check=True):
    """執行 git，回傳 (結束代碼, 輸出文字)。"""
    p = subprocess.run(["git"] + list(args), cwd=HERE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    out = p.stdout.decode("utf-8", errors="replace").strip()
    if check and p.returncode != 0:
        sys.exit("git %s 失敗：\n%s" % (" ".join(args), out))
    return p.returncode, out


def git_with_message(args, message):
    """commit 和 tag 的中文訊息先寫成 UTF-8 檔案再交給 git，避免 Windows 終端機編碼問題。"""
    fd, path = tempfile.mkstemp(suffix=".txt")
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(message + "\n")
        return git(*(args + ["-F", path]))
    finally:
        os.remove(path)


def read(path):
    with open(path, "r", encoding="utf-8", newline="") as f:  # newline="" 才不會動到原本的換行
        return f.read()


def write(path, text):
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(text)


def replace_once(path, pattern, repl, what, required=False):
    """在檔案裡把第一個符合 pattern 的地方換掉。回傳說明文字，沒有變更時回傳 None。"""
    if not os.path.exists(path):
        if required:
            sys.exit("找不到 %s" % os.path.basename(path))
        return None
    text = read(path)
    new, n = re.subn(pattern, repl, text, count=1, flags=re.M)
    if n == 0:
        if required:
            sys.exit("%s 裡找不到%s，沒有辦法改版本號。" % (os.path.basename(path), what))
        return "%s：找不到%s，略過" % (os.path.basename(path), what)
    if new == text:
        return None
    if not DRY_RUN:
        write(path, new)
    return "%s：%s 改成 %s" % (os.path.basename(path), what, VERSION)


def update_changelog(notes):
    entry = "## %s（%s）\n\n%s\n" % (VERSION, date.today().isoformat(), "\n".join("- " + n for n in notes))
    text = read(CHANGELOG).replace("\r\n", "\n") if os.path.exists(CHANGELOG) else CHANGELOG_HEADER
    if re.search(r"^## %s（" % re.escape(VERSION), text, flags=re.M):
        sys.exit("CHANGELOG.md 裡已經有 %s 這一段了。" % VERSION)
    m = re.search(r"^## ", text, flags=re.M)  # 插在第一個版本段落前面
    text = (text[:m.start()] + entry + "\n" + text[m.start():]) if m else (text.rstrip("\n") + "\n\n" + entry)
    if not DRY_RUN:
        write(CHANGELOG, text)
    return "CHANGELOG.md：加上 %s 的更新記錄（%d 條）" % (VERSION, len(notes))


def main():
    global VERSION, DRY_RUN
    args = [a for a in sys.argv[1:] if a != "--dry-run"]
    DRY_RUN = "--dry-run" in sys.argv[1:]
    if len(args) < 2:
        sys.exit(__doc__.strip())
    VERSION, notes = args[0], [a.strip() for a in args[1:] if a.strip()]
    if not re.fullmatch(r"v\d+(\.\d+){0,2}", VERSION):
        sys.exit("版本號要寫成 v5、v5.1 這種格式，你給的是：%s" % VERSION)
    if not notes:
        sys.exit("請至少給一條更新說明。")

    if git("rev-parse", "--is-inside-work-tree", check=False)[0] != 0:
        sys.exit("這個資料夾不是 git repo。")
    if git("rev-parse", "-q", "--verify", "refs/tags/" + VERSION, check=False)[0] == 0:
        sys.exit("tag %s 已經存在。請換一個版本號，或用 git tag 看目前有哪些版本。" % VERSION)
    for key in ("user.name", "user.email"):
        if not git("config", key, check=False)[1]:
            sys.exit('還沒設定 git 的 %s。請先執行：git config --global %s "你的資料"' % (key, key))

    done = [
        replace_once(PROGRAM, r'^APP_VERSION = "[^"]*"', 'APP_VERSION = "%s"' % VERSION, "APP_VERSION", required=True),
        replace_once(PROGRAM, r"^(Wafer Bin 記錄工具) v[\d.]+[ \t]*$", r"\1 %s" % VERSION, "檔頭的版本號"),
        replace_once(README, r"^(﻿?Wafer Bin 記錄工具) v[\d.]+(　使用說明)", r"\1 %s\2" % VERSION, "標題的版本號"),
        replace_once(LAUNCHER, r"^(rem  Wafer Bin Recorder) v[\d.]+( - launcher)", r"\1 %s\2" % VERSION, "註解的版本號"),
        update_changelog(notes),
    ]
    print(("【試跑，不會真的變更】\n" if DRY_RUN else "") + "\n".join("  " + d for d in done if d))

    message = "%s：%s" % (VERSION, notes[0]) + ("\n\n" + "\n".join("- " + n for n in notes) if len(notes) > 1 else "")
    if DRY_RUN:
        print("\n會建立的 commit 訊息：\n" + message + "\n\n會建立的 tag：" + VERSION)
        print("\n目前還沒 commit 的檔案：\n" + (git("status", "--short")[1] or "  （沒有）"))
        return

    git("add", "-A")
    git_with_message(["commit", "-q"], message)
    git_with_message(["tag", "-a", VERSION], message)
    print("\n已建立 commit 和 tag %s：" % VERSION)
    print(git("log", "-1", "--stat", "--format=  %h %s")[1])
    print("\n最後一步，推到遠端：\n  git push origin main --tags")


if __name__ == "__main__":
    main()
