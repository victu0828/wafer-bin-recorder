# 更新記錄

每個版本對應一個同名的 git tag。最新的版本在最上面。

## v6（2026-12-15）

- 新增「使用說明」分頁：顯示版本號、資料檔位置和操作說明
- 新增 build_exe.bat：用 PyInstaller 打包成不需要安裝 Python 的單一 .exe
- 打包成 .exe 後，記錄資料和設定存在 .exe 所在的資料夾
- bin_recorder.py --version 可以印出版本號和資料夾

## v5（2026-12-11）

Run 編號和「對比」分頁

- 新增 Run 編號：日期 + Tool + Wafer + Run 算一次量測，重測用 Run 2、Run 3 區分
- 新增「對比」分頁：選同一片 wafer 的兩次量測，看 Bin 變化統計和每顆 die 前後對照
- 可匯出對比 Excel（對比摘要、每顆 Die 對照）
- CSV 和 Excel 報表多了 Run 欄；舊資料和舊 CSV 自動當成 Run 1
- 資料檔格式改版：v5 存過的 bin_records.json 不要再用 v4 以前的版本開

## v4.1（2026-12-11）

匯出選單加上用途說明

- 「匯出」選單依用途分成 Excel 和 CSV 兩區，每一項標明能不能再匯入
- 新增「匯出說明」視窗（對照表）
- 匯出完成後狀態列會提醒檔案的用途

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
