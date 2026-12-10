# Housing Report Preparation（Form 3 Routine Completion Report 自動準備工具）

配合 [`intranet-portal`](https://github.com/sphotdog211-del/intranet-portal) 運行的內網網頁工具（預設監聽 `127.0.0.1:8768`），自動把 **TSC Form 03 Blank Template** 轉換為 **Routine Completion Report** 半成品（不含照片、病徵與工項文字）：

- **自動讀取內網最新 Excel（唯讀複製、不鎖檔）**：
  - 每日工作表（`ALL attendance GA.xlsx`）：按選定日期讀取當日屋邨與樹號，自動只篩選純 `修` 項目（排除 `斬`、`噴藥`、`扶樹`、`修+噴藥` 等）。
  - `Referral SummaryTable_*.xlsx`：自動抓取最新日期版本，比對 Referral 樹號並顯示 `Case No.` 與 `Date of Referral`，同時讀取 `Actual Completion Date` / `Submitted Completion Report Form 03`。
  - **Referral Word `After` 相片二次驗證 ＋ 已完工忽略名單**：可設定多組 `#Referral List` 根目錄（如新舊合約兩個路徑），依 `Item No.` 定位個案 Word，僅讀取 `word/document.xml` 檢查 `After` 欄是否已有完工相片；已完工項目自動記進 `completed_referrals.json` 並按完工日期防重覆出報，普通員工可唯讀檢視名單，管理員可刪除、建立伺服器備份快照、下載 JSON 備份與還原。
  - `TRAM/<前綴>/export_report_*.xlsx`：自動帶入 `Tree Species`（斜體）、`Aggregated DBH (mm)`、`Height (m)`、`Crown Spread (m)`。
- **相片資料夾交叉核對**：
  - 支援 `\\diskstation\Photo\Tree Maintenance\GA\<YYYY-MM月>\<YYYYMMDD>\<中文邨名[ 同事簡寫]>\<TreeID 修[ KSxxxx]>`。
  - 自動識別屋邨資料夾尾端的同事完成簡寫（如 `油塘邨 R` → 提示「相片資料夾已標記完成（R）」），以及子資料夾 `KSxxxx`（Referral 編號）與缺漏樹號。
- **AutoCAD PDF 位置圖截圖 ＋ 可手動微調 Word 紅箭頭**：
  - 三層自動辨識：優先讀取 AutoCAD SHX 註解與 PDF 原生文字，缺少文字時自動隔離 CAD 樹號圖層（OCG，如 `AIR-TUC-TREE NUMBER` / `Tree Text`）並以離線深度學習 **RapidOCR (PP-OCRv4 ONNX)** 高解析度切塊識別（免裝 `tesseract.exe`，Tesseract 保留為備援），支援 `CO-T0006`、`T0061` 省略前綴、`HAHQ-T014` 補零、`H/PMG` 斜線差異與自動濾除縮圖 Key Plan 重複標籤。
  - 依樹號字高自動計算直徑上限分群（避免超大型屋邨連鎖串併成看不清的大總圖），以 `2200px` 高解析度裁切並貼入 `Location Plan:` 表格，於目標樹位插入 **Word 原生可拖曳紅色箭頭**。
- **單一資料夾防覆蓋保護**：
  - 輸出前自動檢測目標 `.docx` 與 Word 鎖定檔（`~$...docx`）。
  - 只要檔案內已貼入照片或已填寫病徵／工項，即強制保護不可覆蓋；並記錄最後生成同事與時間，避免多人重複操作或覆蓋成品。

## 安裝與接入 `intranet-portal`

1. 放進 `C:\IntranetHub\housing-report-preparation\`。
2. 雙擊 `啟動內網網頁.bat`（自動建立 `.venv`、安裝套件並啟動於 `127.0.0.1:8768`）。
3. 在 `intranet-portal`「後台管理 → 工具模組管理」登記（或更新 `apps.json`）：
   - `id`: `housing-report-preparation`
   - `name`: `Form 3 Routine Report`
   - `port`: `8768`
   - `path`: `/`
4. 登入後由管理員在頁面右上角「內網路徑設定」填入公司內網 Server 路徑即可開始使用。
