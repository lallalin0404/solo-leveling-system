# 獨自升級 - 個人升級系統

一款基於 Google Apps Script + Google Sheets 打造的個人遊戲化成長系統。
透過完成日常任務累積經驗值，解鎖等級、轉生，並可用點數兌換自訂獎勵。

## 功能特色

- **等級系統**：E → D → C → B → A → S 六個等級，隨經驗值自動升級
- **轉生機制**：累積滿 10,000 分後自動轉生，重新挑戰更高輪次
- **任務執行**：依分類選擇任務，完成後即時獲得點數
- **獎勵兌換**：用累積的點數兌換自訂獎勵
- **即時同步**：所有數據存於 Google Sheets，跨裝置即時同步

## 技術架構

| 層級 | 技術 |
|------|------|
| 前端 | HTML + Tailwind CSS + Font Awesome |
| 後端 | Google Apps Script |
| 資料庫 | Google Sheets |
| 部署 | Google Apps Script Web App |

## Google Sheets 結構

系統需要一份 Google Sheets，包含以下工作表：

| 工作表名稱 | 欄位說明 |
|------------|----------|
| `Config` | A: 累積總分, B: 可用餘額, C: 當前等級, D: 轉生次數 (資料從第 2 列開始) |
| `Rules` | A: 任務名稱, B: 分類, C: 得分 |
| `Rewards` | A: 獎勵名稱, B: 兌換所需點數, C: 已兌換次數 |
| `Activities` | A: 日期, B: 活動名稱, C: 來源, D: 得分 |

## 等級門檻（每輪）

| 等級 | 所需累積分數 |
|------|-------------|
| E | 0 |
| D | 1,000 |
| C | 3,000 |
| B | 5,000 |
| A | 8,000 |
| S (轉生) | 10,000 |

## 部署步驟

1. **建立 Google Sheets**
   - 新建一份 Google Sheets
   - 建立上述四個工作表（Config、Rules、Rewards、Activities）
   - 在 Config 的 A1:D1 填入標題列，A2:D2 填入初始值（0, 0, E, 0）

2. **建立 Google Apps Script 專案**
   - 前往 [script.google.com](https://script.google.com) 建立新專案
   - 將 `Code.gs` 的內容貼入程式碼編輯器
   - 將 `SPREADSHEET_ID` 替換為你的 Google Sheets ID
   - 新增一個 HTML 檔案命名為 `Index`，貼入 `index.html` 的內容

3. **部署為網頁應用程式**
   - 點選「部署」→「新增部署作業」
   - 類型選擇「網頁應用程式」
   - 執行身份：自己
   - 存取權限：依需求設定
   - 點選「部署」取得網址

4. **設定觸發條件（選配）**
   - 在 Apps Script 中設定 `onEdit` 觸發器，讓手動編輯試算表時也能自動重算分數

## 檔案說明

| 檔案 | 說明 |
|------|------|
| `Code example.gs` | Apps Script 後端程式碼範本（需填入自己的 Spreadsheet ID） |
| `index.html` | 前端介面 |
| `Code.gs` | 含實際 ID 的程式碼（已加入 .gitignore，不會上傳） |

## 使用方式

部署完成後，透過產生的網頁應用程式網址即可在手機或電腦上使用：

1. 點選「執行任務」選擇分類與任務
2. 完成任務後點擊按鈕獲得點數
3. 累積點數後可至「獎勵兌換」區兌換獎勵
4. 頂部面板即時顯示當前等級、餘額與進度

## 授權條款

此為個人學習專案，僅供參考使用。
