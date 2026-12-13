# 更新記錄

每個版本對應一個同名的 git tag。最新的版本在最上面。

## v4（2026-12-11）

匯出 Excel 報表

- 匯出 .xlsx 報表：欄寬調好、每次量測一組深淺底色交錯、每組最後一行是各 Bin 顆數小計
- 報表有「明細」和「Bin 統計」兩個工作表
- 只用 Python 內建功能寫 .xlsx，不需要安裝套件

## v3（2026-12-11）

匯入 CSV、編輯 Bin、字體縮放、深色模式

- 匯入 CSV：讀回本程式匯出的「明細」或「Bin 統計表」，bin 不同時會先問，匯入前自動備份
- 編輯：改選取 die 的 bin；直接編輯某個 bin 的 die 清單
- 字體跟著視窗大小縮放，記住視窗大小、位置和字體
- 外觀自動跟隨電腦的深色 / 淺色模式，也可以固定

## v2（2026-12-11）

加入 Tool 編號、Bin 數量表、.bat 啟動

- 每筆記錄多一個 Tool 編號；日期 + Tool + Wafer 算一次獨立的量測
- CSV 多一種「Bin 數量表」（日期、Tool、Wafer ID、Bin、數量）
- 新增 run_bin_recorder.bat：自動找資料夾裡的免安裝 Python 或電腦上安裝的 Python
- 可修改某次量測的 Tool 編號、刪除整次量測；可依日期、Tool、Wafer 篩選
- 新增 README.txt 使用說明

## v1（2026-12-10）

第一版：手動記錄 Wafer ID、Die、Bin

- 記錄日期、Wafer ID、Die 編號、Bin
- Die 可以批次輸入，例如 3, 5, 7-9, 12
- Bin 統計表：每個 Bin 有幾顆、是哪幾號 Die，可複製清單
- 明細表可排序、刪除；統計表和明細可匯出 CSV
- 視窗可縮放，資料自動存成 bin_records.json
