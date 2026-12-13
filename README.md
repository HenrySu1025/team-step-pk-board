# 團隊步數紀錄與 PK 看板系統 (Team Step PK Board)

基於 **Google Apps Script (GAS)**、**Vue 3** 與 **Tailwind CSS** 建置的團隊每日步數追蹤與 PK 競賽看板系統，使用 **Google Sheets** 作為資料庫、**Google Drive** 作為打卡截圖儲存空間。

## 主要功能 (V3.3)

- **跨活動共享每日步數打卡**：同一帳號每天只需打卡一次，步數自動同步套用至所有已參加且日期涵蓋該天的活動；支援手機端自動壓縮佐證截圖並上傳至 Google Drive。
- **手機版 PK 戰況卡片流與完整指標**：
  - 手機版呈現前三名金／銀／銅獎牌戰況卡片，即時顯示累積步數、今日步數、**活動日均步數**、**達標天數 / 進行天數**與**名次差距**。
  - 桌面版提供寬鬆明細表與達標狀態篩選（全部／今日已達標／今日未達標）。
- **彈性活動建立與隱私控制**：
  - 使用者可自行發起 **個人挑戰** 或 **團隊分組 PK**，並區分 **公開（自由加入）** 與 **私人（由建立者／管理員加入名單）**。
  - 一般成員發起之活動需經管理員審批啟用；活動建立者與管理員可隨時編輯活動名稱、每日達標門檻、活動備註與參與名單。
- **帳號與密碼安全機制**：
  - 採用非 Email 格式帳號登入（支援輸入舊 Email `@` 前綴登入），密碼以 SHA-256 單向雜湊儲存。
  - 提供使用者自行修改個人資料（暱稱、部門、預設目標）與密碼，並支援管理員後台帳號權限管理與臨時密碼重置。
- **首次未讀改版通知**：每次版本升級後，於使用者首次登入時自動彈出更新摘要，確認後記錄已讀版本。

## 專案檔案結構

- `Code.gs`：Google Apps Script 後端 API 與 Google Sheets / Drive 資料存取邏輯
- `Index.html`：Vue 3 + Tailwind CSS 響應式單頁前端介面
- `README.md`：專案說明與部署指南

## Google Sheets 資料庫結構

系統會自動檢查並建立以下 4 個工作表：

1. **Users**：`Account_ID`, `Password_Hash`, `User_Name`, `Department`, `Daily_Goal`, `Role`, `Status`, `Created_At`, `Last_Read_Version`
2. **Events**：`Event_ID`, `Event_Name`, `Event_Type`, `Teams_List`, `Start_Date`, `End_Date`, `Target_Steps`, `Status`, `Created_At`, `Visibility`, `Creator_ID`, `Event_Note`
3. **Event_Members**：`Event_ID`, `Account_ID`, `Team_Name`, `Joined_At`
4. **Step_Logs**：`Log_ID`, `Event_ID`, `Timestamp`, `Account_ID`, `User_Name`, `Record_Date`, `Steps`, `Image_URL`, `Note`

## 部署方式

1. 開啟 [Google Apps Script](https://script.google.com/) 建立新專案，或開啟現有專案。
2. 將 `Code.gs` 與 `Index.html` 內容分別貼入對應檔案並儲存。
3. 確認 `Code.gs` 上方的 `SPREADSHEET_ID` 與 `DRIVE_FOLDER_ID` 為您的 Google Sheets 與 Drive 資料夾 ID。
4. 點擊右上角 **「部署」>「新增部署作業」**（或 **「管理部署作業」> 選擇「新版本」**），類型選擇 **網頁應用程式** 即可發佈使用。
