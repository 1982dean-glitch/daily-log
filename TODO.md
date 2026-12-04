# 施工日誌速記 PWA 待辦優化紀錄點

日後開新對話或回到此專案時，直接說 **「依照 TODO.md 執行第 X 項」** 即可無縫接軌。

## 已完成項目
- [x] 資料夾整理：進行中／總表／範本移至 `施工日誌/`，結案移至 `施工日誌/已完工/`，並更新 `.gitignore` 排除 `*.gsheet` 與 `已完工/`
- [x] 主頁「📂 案件檔案總覽」彈窗與 Google 雲端直連（GAS `doGet?action=listFiles`）
- [x] **#1** 寫入前顯示「當日雲端已有紀錄」（GAS `doGet?action=getDayLog` + 寫入/清空即時更新）
- [x] **#2** 啟動與同步時自動以雲端進行中案場更新主頁下拉選單（保留自訂語音關鍵字）
- [x] **#3** 補上 PWA `<link rel="manifest">` 與預設 GAS 網址
- [x] **全案場總表自動同步**：新增「空調」獨立欄、依工種表頭名稱對齊各分案、Dashboard 狀態標示、`syncMasterSummary()` 排程函式與 PWA「立即同步總表」按鈕

---

## 待執行項目（4、5、6）

### #4 前端「➕ 一鍵開新案」與「📦 一鍵完工歸檔」
- **開新案 (`action: "createSite"`)**：
  - 前端輸入案名（選填開工日與語音關鍵字）。
  - GAS 複製 `日誌-範本`（ID: `1TXXltNAvh6aKjvFi8opKfa0sDkFb6niDp4R3g9sIe70`）至 `施工日誌/` 資料夾並命名為 `日誌-<案名>`。
  - 若確認 `施工日誌-全案場總表`（ID: `1mSAW5G6e6JfQcpQgi76GROMITxg6A6Ztqv-pLznO79s`）使用 `IMPORTRANGE` 串接各分頁，可一併複製 `標準範本` 分頁至 `起始`～`結束` 之間並填入公式。
  - 前端自動將新案加入速記下拉選單並切換為目前案場。
- **完工歸檔 (`action: "archiveSite"`)**：
  - 在「案件檔案總覽」的進行中卡片新增「📦 移至已完工」按鈕（附二次確認）。
  - GAS 將該試算表從 `施工日誌/` 搬移至 `施工日誌/已完工/`。
  - 前端自動同步並將該案場從主頁速記下拉選單移除。
- **前置注意**：需將 `gas-backend/appsscript.json` 的 `drive.readonly` 改為 `https://www.googleapis.com/auth/drive`，部署後需至 Apps Script 編輯器執行一次重新授權。

### #5 加上簡易存取金鑰（API Token）
- **目的**：GAS Web App 設為 `ANYONE_ANONYMOUS`，避免網址外流時被陌生人讀取檔案清單或寫入紀錄。
- **作法**：
  - 在 GAS `PropertiesService.getScriptProperties()` 設定一組 `API_TOKEN`（不寫死在公開 GitHub 程式碼中）。
  - `doGet` 與 `doPost` 驗證傳入的 `token` 參數，不符時拒絕存取。
  - 前端「設定」區新增「存取密鑰」輸入欄（存於手機 `localStorage`，僅第一次需輸入）。

### #6 Git 專案目錄與 Google 雲端硬碟分離（長期穩定度）
- **背景**：目前 Git 專案位於 Google Drive 同步磁碟 `G:\我的雲端硬碟\work\施工日誌\`，與 `.gsheet` 檔案共用資料夾。
- **作法**（當日後覺得 git 變慢或發生檔案鎖定時再執行）：
  - 將程式碼 clone 至本機磁碟（如 `C:\dev\daily-log`），並在該目錄維護前端與 `gas-backend/`。
  - 保留 `G:\我的雲端硬碟\work\施工日誌\` 純放試算表與 `已完工/` 資料夾。
