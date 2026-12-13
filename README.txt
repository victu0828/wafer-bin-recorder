Wafer Bin 記錄工具 v2　使用說明
========================================

一、資料夾裡有什麼
------------------
  run_bin_recorder.bat   雙擊這個檔案啟動程式
  bin_recorder.py        程式本體
  README.txt             本說明
  bin_records.json       記錄資料（第一次新增記錄後自動產生）

  整個資料夾可以直接複製到機台電腦或隨身碟，三個檔案要放在一起。


二、啟動方式
------------
  雙擊 run_bin_recorder.bat。

  .bat 會自動找可以用的 Python，順序是：
    1. 這個資料夾裡面的免安裝 Python（見第三節）
    2. 電腦上已經安裝的 Python（py 啟動器、PATH、常見安裝路徑）
  找到之後直接開啟程式視窗，黑色視窗會自動關閉。
  找不到時，黑色視窗會留著顯示原因，並打開這份說明。


三、機台電腦沒有安裝 Python 時：把 Python 跟程式放在一起
--------------------------------------------------------
  做法是把一份「免安裝、含 tkinter」的 Python 放進這個資料夾，
  之後不管資料夾搬到哪一台，雙擊 .bat 都會用這一份，不需要在機台上安裝任何東西。

  做法 A：WinPython 免安裝版
    1. 在可以上網的電腦到 https://winpython.github.io/ 下載 64 位元版本
       （檔名有 dot 的精簡版就夠用）。
    2. 解壓縮（下載到的如果是 .exe，它是自解壓縮檔，執行後選一個位置解開即可），
       會得到一個 WPy64-xxxxx 資料夾。
    3. 把整個 WPy64-xxxxx 資料夾放進本程式的資料夾。
    4. 雙擊 run_bin_recorder.bat。

  做法 B：從已經安裝好 Python 的電腦複製一份
    1. 在自己的電腦用 https://www.python.org/downloads/windows/ 的安裝程式
       安裝 Python（預設選項就包含 tcl/tk，不要取消）。
    2. 找到安裝資料夾，例如
       C:\Users\你的帳號\AppData\Local\Programs\Python\Python313
    3. 把整個資料夾複製到本程式的資料夾，並改名為 python。
       完成後應該有  python\python.exe  和  python\pythonw.exe。
    4. 雙擊 run_bin_recorder.bat。

  放好之後的資料夾會長這樣（擇一）：
    bin_recorder_v2\
      run_bin_recorder.bat
      bin_recorder.py
      python\python.exe            <- 做法 B
      WPy64-xxxxx\...\python.exe   <- 做法 A

  注意事項：
    * python.org 的「Windows embeddable package」(embed zip) 不含 tkinter，
      這個程式無法用它執行，請不要用那一包。
    * Python 的位元數要配合機台電腦的 Windows（64 位元 Windows 用 64 位元 Python）。
    * 新版 Python 不支援 Windows 7。機台電腦如果是 Windows 7，請用 Python 3.8。
      本程式需要 Python 3.7 以上。


四、記錄方式
------------
  1. 填日期（預設今天）、Tool 編號、Wafer ID、Bin。
  2. 在「Die 編號」一次輸入多顆，例如  3, 5, 7-9, 12  ，按 Enter 新增。
  3. 「日期 + Tool + Wafer」算一次獨立的量測。
     同一片 wafer 換一台 Tool 或換一天再跑，會分開記錄，不會互相覆蓋。
     同一次量測裡，同一顆 die 只會有一個 bin；重複輸入不同 bin 時程式會先問。
  4. 左邊的「Bin 統計」依每次量測列出各 Bin 的數量和 Die 編號，
     點某個 Bin 可以在下方看到完整清單並複製。


五、匯出 CSV
------------
  按右上角「匯出 CSV」，有三種：
    * Bin 數量表：日期、Tool、Wafer ID、Bin、數量
    * Bin 統計表：同上，再多一欄 Die 編號清單
    * 明細：每顆 die 一列（日期、Tool、Wafer ID、Die、Bin）
  匯出的是目前篩選條件下顯示的資料；要匯出全部請先按「清除篩選」。
  CSV 可以直接用 Excel 開啟。


六、沿用 v1 的資料
------------------
  把 v1 資料夾裡的 bin_records.json 複製到這個資料夾即可。
  v1 的記錄沒有 Tool 編號，會顯示成「(未填)」；
  在統計表點選那次量測，按「修改 Tool 編號」就能補上。


七、出問題時
------------
  * 雙擊 .bat 後什麼都沒出現：看資料夾裡有沒有 bin_recorder_error.log，
    裡面會有錯誤訊息。
  * 資料檔 bin_records.json 建議定期備份（直接複製一份即可）。
