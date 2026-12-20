# 🌱 綠色採購回報管理系統

使用 Google Apps Script、Google Sheets、Google Drive 與 LINE LIFF 建置的內部綠色採購回報系統。

**目前版本：第一版（基礎功能版）**

## 一、系統功能

### 同仁端
- 使用 LINE 登入。
- 依 LINE User ID 白名單控管使用權限。
- 填寫綠色採購回報。
- 填寫簡易需求。
- 上傳 PDF、JPG、PNG 附件。
- 查詢自己的歷史回報。
- 修改自己填寫的資料。

### 管理端
- 管理人員獨立登入。
- 使用管理員 PIN 進行登入驗證。
- 查看所有採購及需求回報。
- 搜尋及篩選案件。
- 更新案件處理狀態。
- 更新採購會計認定。
- 查看附件。
- 管理端透過指定的後端函式執行管理操作。

### 通知
- 新回報寄送 Email 通知管理人員。

## 二、專案檔案

```text
green-purchase-liff/
├── Code.gs
├── Index.html
├── Admin.html
├── Styles.html
├── appsscript.json
├── README.md
└── .gitignore
```

## 三、使用技術

| 技術 | 用途 |
|---|---|
| GitHub | 程式碼版本管理 |
| Google Apps Script | 系統後端及網頁服務 |
| Google Sheets | 回報資料庫 |
| Google Drive | 附件儲存 |
| LINE LIFF | LINE 登入及使用介面 |

## 四、開始安裝

### 步驟 1：建立 GitHub 專案

1. 登入 GitHub。
2. 建立新的 Repository。
3. Repository 名稱建議：`green-purchase-liff`。
4. 建議設定為 Private。
5. 將本專案檔案逐一上傳。

注意：GitHub 目前只負責保存程式碼，不會自動同步到 Google Apps Script。第一版需要手動複製程式碼。

### 步驟 2：建立 Google Apps Script

1. 開啟 https://script.google.com/
2. 建立新專案。
3. 專案名稱設定為「綠色採購回報管理系統」。
4. 將 GitHub 的程式碼複製到 Apps Script。

請依照以下方式建立檔案：

| GitHub 檔案 | Apps Script 檔案名稱 |
|---|---|
| Code.gs | Code.gs |
| Index.html | Index |
| Admin.html | Admin |
| Styles.html | Styles |
| appsscript.json | 專案資訊清單 |

注意：Apps Script 新增 HTML 檔案時，名稱輸入 `Index`、`Admin`、`Styles`，不要輸入 `.html`。

`appsscript.json` 需要在 Apps Script 專案設定中啟用「在編輯器中顯示 appsscript.json 資訊清單檔案」，再將內容貼入。

### 步驟 3：設定 Script Properties

在 Apps Script 左側選單：

「專案設定」→「指令碼屬性」→「新增指令碼屬性」

新增以下設定：

| 屬性名稱 | 說明 |
|---|---|
| LINE_CHANNEL_ID | LINE Login Channel ID，不是 LIFF ID |
| ALLOWED_LINE_USER_IDS | 允許使用的 LINE User ID，以逗號分隔 |
| ADMIN_PIN | 管理後台登入密碼 |
| ADMIN_EMAILS | 管理人員 Email，以逗號分隔 |

例如：

```text
LINE_CHANNEL_ID = 1234567890
ALLOWED_LINE_USER_IDS = Uxxxxxxxx,Uyyyyyyyy
ADMIN_PIN = 請設定高強度密碼
ADMIN_EMAILS = admin@example.com,manager@example.com
```

請勿將上述機密放進 GitHub。

### 步驟 4：初始化資料庫

1. 回到 Apps Script 編輯器。
2. 選擇函式 `setupSystem`。
3. 點選「執行」。
4. 依照畫面授權 Google Sheets、Google Drive 等權限。

系統會自動建立：
- Google Sheets 回報資料庫。
- Google Drive 附件資料夾。
- 必要的工作表及欄位。
- 儲存資料庫與附件資料夾 ID 的 Script Properties。

請勿任意刪除自動建立的資料庫或附件資料夾。

### 步驟 5：設定 LINE Developers

1. 開啟 https://developers.line.biz/
2. 選擇你的 LINE Login Channel。
3. 確認 LIFF App 已建立。
4. LIFF ID 使用：

```text
2012692981-cl2gbDBB
```

5. LIFF Endpoint URL 設定為稍後部署取得的 Apps Script Web App URL。
6. LIFF Scopes 至少勾選：
   - `openid`
   - `profile`

注意：LINE Login Channel ID 與 LIFF ID 是不同的設定值。

### 步驟 6：部署 Apps Script

1. 點選 Apps Script 右上角「部署」。
2. 選擇「新增部署作業」。
3. 類型選擇「網頁應用程式」。
4. 執行身分選擇「我」。
5. 存取權限依組織政策設定。
6. 點選部署。
7. 複製 Web App URL。

網址通常類似：

```text
https://script.google.com/macros/s/部署識別碼/exec
```

將這個網址貼到 LINE Developers 的 LIFF Endpoint URL。

### 步驟 7：使用系統

同仁端：

```text
https://你的AppsScript網址/exec
```

管理端：

```text
https://你的AppsScript網址/exec?page=admin
```

## 五、重要安全提醒

本專案目前提供的是第一版基礎架構，正式使用前必須完成安全檢查。

1. 不要將 Google Sheets 或 Drive 設定為公開存取。
2. 員工 LINE User ID 必須加入白名單。
3. 管理員登入目前採 PIN 驗證，尚未具備完整的登入限速及企業帳號驗證機制。
4. 管理端應由後端驗證管理員登入狀態，不可只依賴前端畫面隱藏或顯示。
5. 管理端後端函式應限制可呼叫的功能，避免任意呼叫伺服器函式。
6. 正式環境建議使用 Google Workspace 帳號或群組限制管理後台存取。
7. 不要將 Script Properties、LINE 機密或管理員密碼提交到 GitHub。
8. 附件應限制檔案格式、大小及存取權限。
9. 附件連結應確認為安全的 HTTPS 網址。
10. 正式部署前請使用測試帳號及測試資料驗證權限。

**注意：目前版本不建議直接用於存放高度敏感的正式採購資料，應先完成管理員驗證、存取控制及附件安全強化。**

## 六、後續可擴充功能

- GitHub Actions / clasp 自動部署。
- Google Workspace 管理員驗證。
- 管理員操作紀錄。
- Excel 匯出。
- 月報及年度統計。
- 綠色採購達成率儀表板。
- 附件檔案格式驗證。
- 管理員登入錯誤次數限制及暫時鎖定。
- 管理端操作權限分級。
