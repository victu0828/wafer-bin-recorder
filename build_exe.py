#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把 Wafer Bin 記錄工具打包成單一執行檔（Windows 上是 .exe），打包後不需要安裝 Python 就能執行。

用法：
    雙擊 build_exe.bat（它會找到 Python 再執行這個檔案），或
    python build_exe.py            會先問要不要安裝 PyInstaller（如果還沒裝）
    python build_exe.py --yes      不詢問，需要時直接安裝 PyInstaller
    python build_exe.py --keep-build   保留打包過程的暫存資料夾（除錯用）

結果在 dist 資料夾：WaferBinRecorder-<版本號>.exe
把這個 .exe 複製到任何一台 Windows 電腦就能執行；
記錄資料 bin_records.json 和設定檔會存在 .exe 所在的資料夾。
"""

import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PROGRAM = os.path.join(HERE, "bin_recorder.py")
DIST = os.path.join(HERE, "dist")
BUILD = os.path.join(HERE, "build")
APP_NAME = "WaferBinRecorder"


def stop(message):
    print("\n[停止] " + message)
    sys.exit(1)


def app_version():
    """從 bin_recorder.py 讀版本號，執行檔的檔名會帶上它。"""
    try:
        with open(PROGRAM, "r", encoding="utf-8") as f:
            m = re.search(r'^APP_VERSION = "([^"]+)"', f.read(), flags=re.M)
    except OSError:
        stop("找不到 bin_recorder.py。build_exe.py 要和 bin_recorder.py 放在同一個資料夾。")
    if not m:
        stop("bin_recorder.py 裡找不到 APP_VERSION。")
    return m.group(1)


def has_module(name):
    return subprocess.run([sys.executable, "-c", "import " + name],
                          stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode == 0


def ensure_pyinstaller(assume_yes):
    if has_module("PyInstaller"):
        return
    print("這台電腦的 Python 還沒有安裝 PyInstaller（打包工具）。")
    print("安裝指令：%s -m pip install pyinstaller（需要網路）" % sys.executable)
    if not assume_yes:
        try:
            answer = input("要現在安裝嗎？[Y/n] ").strip().lower()
        except EOFError:
            answer = "n"
        if answer not in ("", "y", "yes"):
            stop("沒有安裝 PyInstaller，無法打包。")
    result = subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"])
    if result.returncode != 0 or not has_module("PyInstaller"):
        stop("PyInstaller 安裝失敗。常見原因是這台電腦不能上網，或 Python 沒有 pip。\n"
             "可以改在能上網的電腦上打包，再把 dist 裡的 .exe 複製過來。")


def main():
    args = sys.argv[1:]
    assume_yes = "--yes" in args
    keep_build = "--keep-build" in args

    version = app_version()
    name = "%s-%s" % (APP_NAME, version)
    exe = os.path.join(DIST, name + (".exe" if sys.platform == "win32" else ""))
    print("Wafer Bin 記錄工具 %s：打包成單一執行檔" % version)
    print("使用的 Python：%s（%s）\n" % (sys.executable, sys.version.split()[0]))

    if not has_module("tkinter"):
        stop("這個 Python 沒有 tkinter，打包出來的程式會開不起來。\n"
             "請用完整安裝的 Python（python.org 的安裝程式或 WinPython），不要用 embeddable zip。")
    ensure_pyinstaller(assume_yes)

    if os.path.exists(exe):
        try:
            os.remove(exe)
        except OSError:
            stop("刪不掉舊的 %s。請先把正在執行的程式關掉再打包。" % os.path.basename(exe))

    command = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile",            # 全部包成一個檔案
        "--windowed",           # 執行時不要跳出黑色視窗
        "--name", name,
        "--distpath", DIST, "--workpath", BUILD, "--specpath", BUILD,
        PROGRAM,
    ]
    print("開始打包，通常要一兩分鐘...\n")
    result = subprocess.run(command, cwd=HERE)
    if result.returncode != 0 or not os.path.isfile(exe):
        stop("打包失敗，請看上面的訊息。暫存資料夾 build 有留著，方便找原因。")
    if not keep_build:
        shutil.rmtree(BUILD, ignore_errors=True)

    size_mb = os.path.getsize(exe) / (1024.0 * 1024.0)
    print("\n打包完成：\n    %s（%.1f MB）\n" % (exe, size_mb))
    print("使用方式：")
    print("  * 把這個檔案複製到要用的電腦，放進一個專用的資料夾，雙擊就能執行，不需要安裝 Python。")
    print("  * 記錄資料 bin_records.json 和設定檔會存在執行檔所在的資料夾，")
    print("    所以不要直接放在桌面或隨身碟根目錄；換新版時把新的執行檔放進同一個資料夾即可。")
    print("  * 第一次啟動會比較慢（幾秒），因為要先解開內容。")
    print("  * 有些防毒軟體會對剛打包、沒有簽章的執行檔跳警告，這是這類打包方式常見的情況。")
    print("  * 執行檔只能在和打包電腦相同類型的系統上執行（64 位元 Windows 打包的給 64 位元 Windows 用）。")


if __name__ == "__main__":
    main()
