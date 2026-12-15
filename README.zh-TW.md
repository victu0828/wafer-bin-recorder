# Wafer Bin 記錄工具

[English](README.md) | **繁體中文**

手動記錄每片 wafer 各顆 die 的 bin 等級，整理成「每個 bin 有哪些 die」的統計表，
並可對比同一片 wafer 兩次量測（例如重測前後）的 bin 變化。

- 只需要 Python 3.7 以上和內建的 tkinter，不用安裝任何套件
- 目前版本和每一版改了什麼：見 [CHANGELOG.md](CHANGELOG.md)
- 完整使用說明：見 [README.txt](README.txt)；程式裡也有「使用說明」分頁，會顯示版本號
- 可以打包成不需要 Python 的單一 `.exe`：見[打包成 .exe](#打包成-exe)

## 執行

Windows 上雙擊 `run_bin_recorder.bat`，它會自動找可以用的 Python
（先找程式資料夾裡的免安裝 Python，再找電腦上安裝的）。
也可以直接執行：

```
python bin_recorder.py
```

## 檔案

| 檔案 | 用途 |
| --- | --- |
| `bin_recorder.py` | 程式本體 |
| `run_bin_recorder.bat` | Windows 啟動檔 |
| `build_exe.bat` | 把程式打包成單一 `.exe`（雙擊執行） |
| `build_exe.py` | 打包的實際步驟，由 `build_exe.bat` 呼叫 |
| `README.txt` | 使用說明（中文） |
| `CHANGELOG.md` | 每一版的更新記錄 |
| `release.py` | 發布新版本用的小工具（改版本號、寫更新記錄、commit、打 tag） |
| `LICENSE` | 授權條款（MIT） |

記錄資料 `bin_records.json`、個人設定、匯出的 CSV / Excel、免安裝 Python 資料夾、
打包產生的 `build/` 和 `dist/` 都列在 `.gitignore` 裡，不會進版本控制。

## 打包成 .exe

在一台有完整 Python（含 tkinter 和 pip）的 Windows 電腦上雙擊 `build_exe.bat`，或執行：

```
python build_exe.py
```

第一次執行會問要不要安裝 [PyInstaller](https://pyinstaller.org/)，這一步需要網路。
完成後會產生 `dist\WaferBinRecorder-版本號.exe`，這個檔案在沒有 Python 的電腦上也能直接執行。

- `.exe` 會把 `bin_records.json` 和設定檔存在它所在的資料夾，所以請放在專用的資料夾裡。
- 每次出新版本都要重新打包，`.exe` 不會自己更新。
- 有些防毒軟體會對剛打包、沒有簽章的執行檔跳出警告。

## 版本號

版本號寫成 `v主版.次版`，例如 `v5`、`v5.1`、`v6`：

- 修正問題或小調整：次版加一（`v5` → `v5.1` → `v5.2`）
- 新增功能或資料格式有變：主版加一（`v5.x` → `v6`）

每個版本在 git 裡有一個同名的 tag，程式視窗標題也會顯示同一個版本號
（`bin_recorder.py` 裡的 `APP_VERSION`）。

## 發布新版本

改好程式並測試過之後，在這個資料夾執行：

```
python release.py v5.1 "修正匯入 CSV 時的錯誤" "對比頁加上排序"
git push origin main --tags
```

`release.py` 會做這些事：

1. 把 `bin_recorder.py`、`README.txt`、`run_bin_recorder.bat` 裡的版本號改成新的
2. 在 `CHANGELOG.md` 最上面加一段新版本的更新記錄（後面每一段引號文字是一條）
3. 把所有變更 commit，commit 訊息是「版本號：第一條說明」
4. 建立同名的 tag

想先看它會做什麼、不要真的動手，加上 `--dry-run`。

## 回頭看舊版本

```
git tag                      列出所有版本
git checkout v4.1            切到 v4.1 的檔案
git checkout main            回到最新版
git diff v4.1 v5 --stat      看兩版之間改了哪些檔案
```

## 授權

本專案採用 [MIT License](LICENSE)。

---

本工具在 AI 輔助下開發。
