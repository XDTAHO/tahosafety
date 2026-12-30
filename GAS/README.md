# GAS/：主試算表的 Apps Script 程式

程式在這個 repo 維護，主試算表用 `RepoSync.gs` 把 `main` 的版本帶進去。方向只有 GitHub → Apps Script。

| 檔案 | 用途 |
|---|---|
| `SETUP.gs` | 工作表名稱、初始設定（建立工作表與觸發條件） |
| `SITES.gs` | 讀取與檢查「廠區設定」 |
| `SYNC.gs` | 檢查與發佈題目；匯入回覆 |
| `REPLIES.gs` | 分流到各廠檔案；清理往年的回覆紀錄 |
| `I18N.gs` | 補上翻譯 |
| `tools.gs` | 選單、系統狀態 |
| `MAIN.gs` | 用服務帳號呼叫 Firestore |
| `RepoSync.gs` | 從 GitHub 更新程式 |
| `sync-manifest.json` | 版本與檔案對照表；**每次修改 GAS 程式都要換 `version` 和 `notes`** |

## 選單「🚀 訪客系統管理」

| 選單 | 做什麼 |
|---|---|
| 1. 更新翻譯 | 補上還沒翻譯的文字，不會覆蓋題目已有的翻譯 |
| 2. 檢查並發佈到線上表單 | 檢查題目、翻譯和廠區，按「是」才發佈，並把各廠連結寫回「廠區設定」 |
| 3. 立即匯入回覆 | 匯入「回覆紀錄」並分流到各廠檔案。每天早上 5～6 點也會自動執行 |
| 系統狀態 | 線上狀態、還沒發佈的修改、待匯入與還沒分流的筆數、每日匯入是否正常 |
| 建立各廠資料夾 | 先建立資料夾，方便設定分享 |
| 開放／關閉表單 | 全部廠一起開放或關閉；只停一廠請改「廠區設定」再發佈 |
| 系統管理 → 初始設定 | 建立缺少的工作表和觸發條件，可以重複執行 |
| 系統管理 → 清理往年的回覆紀錄 | 只清理主試算表。逐筆確認各廠檔案裡有，才會刪除；當年度不能清理 |
| 系統管理 → 檢查並更新程式／退回上一版程式 | 更新前自動備份。更新後要重新整理試算表 |

## 新增一個廠

1. 「廠區設定」新增一列：代碼（1～10 個英文字母或數字）、廠名、勾選「是否開放」。
2. 執行選單 2 發佈，D 欄會出現這一廠的連結。
3. 執行「建立各廠資料夾」，把 E 欄的資料夾分享給該廠看紀錄的人，權限選「檢視者」。

代碼開始使用後不能改，因為連結、QR code 和檔案都靠它辨識。廠名可以改，之後建立的檔案會用新名稱。

## 回覆檔案

```text
危害告知回復資料/              ← 分享給總處，可以看全部廠
└─ 新店廠XD/                  ← 分享給新店廠
    ├─ 新店廠XDSafty回覆_2026
    └─ 新店廠XDSafty回覆_2027
```

- 年度依**送出時間（台灣時間）**判斷，每年第一筆回覆進來時自動建立新檔。新檔會沿用資料夾的分享對象。
- 辨識檔案靠「回覆檔案」工作表的檔案 ID，以及建立時寫在雲端硬碟檔案屬性的廠區代碼與年度，所以檔案可以改名、搬移。
- 各廠檔案的欄位靠標題儲存格的**註解**辨識。標題文字可以改，註解不能刪。
- 新增題目時，各廠檔案會自動多一欄，插在「紀錄編號」前面。
- 檔案被丟到垃圾桶時，程式會停下來提醒，不會自動重建，因為往年的回覆可能只存在那個檔案。
- 要重新分流某一筆：清空「回覆紀錄」那一列的「已分流年度」，再執行選單 3。

## 工作表注意事項

- **設定**：只有 `FORM_TITLE`、`FORM_SUBTITLE`、`SUCCESS_MSG`、`IS_ACTIVE` 會公開。
- **題目及選項**：類型是 `text`、`email`、`date`、`radio`、`checkbox`；最多 35 題。`createdAt`、`site`、`lang`、`form_version`、`time`、`id` 是系統使用的，不能當欄位 ID。
- **回覆紀錄**：前 5 欄位置固定，其他欄位標題結尾的「(欄位 ID)」要保留。
- **廠區設定、回覆檔案、發佈紀錄**：不要改工作表名稱。

## 第一次設定

請全程使用同一個 Google 帳號。

1. 複製單廠版的試算表並改名。**完成第 6 步以前，不要在副本執行任何選單。**
   打開副本的 Apps Script「專案設定」，確認「指令碼屬性」是空的；如果有內容，先全部刪除。左側「觸發條件」也應該是空的。
2. 副本 →「擴充功能」→「Apps Script」→ 打開 `RepoSync`，全部刪除，貼上這個 repo 的 `GAS/RepoSync.gs` → 儲存。
3. 「專案設定」→ 勾選「在編輯器中顯示『appsscript.json』」→ 回編輯器打開 `appsscript.json`，把 `oauthScopes` 換成：

   ```json
   "oauthScopes": [
     "https://www.googleapis.com/auth/spreadsheets",
     "https://www.googleapis.com/auth/script.external_request",
     "https://www.googleapis.com/auth/script.projects",
     "https://www.googleapis.com/auth/script.scriptapp",
     "https://www.googleapis.com/auth/drive.file"
   ]
   ```

   `script.scriptapp` 用來建立觸發條件；`drive.file` 只能存取程式自己建立的檔案，看不到雲端硬碟的其他檔案。
4. 「專案設定」→「Google Cloud Platform (GCP) 專案」→「變更專案」，貼上多廠版 Firebase 專案的專案編號。這個 GCP 專案要先啟用 **Apps Script API** 和 **Google Drive API**，並完成 OAuth 同意畫面（外部、發布為「實際運作中」）。

   開始使用後不要再換 GCP 專案或 Google 帳號：`drive.file` 只認得同一個專案建立的檔案，換了就找不到原本的回覆檔案。
5. 編輯器選 `checkRepoUpdate` → 執行並授權 → 再執行 `applyRepoUpdate`，左側應出現 `SITES`、`REPLIES`。
6. **確認第 5 步完成後**，才在「專案設定」→「指令碼屬性」加入金鑰。順序不能相反：副本裡的舊程式有了金鑰，會把單廠版線上的回覆搬走。

   | 屬性 | 內容 |
   |---|---|
   | `CF_API_KEY` | 和 Cloudflare `tahosafety` 的 `CF_API_KEY` 相同，不是單廠版的 |
   | `FIREBASE_SERVICE_ACCOUNT` | 多廠版 Firebase 專案的服務帳號 JSON，和 Cloudflare `tahosafety` 的相同，不是單廠版的 |
7. 重新整理試算表 → 選單「⚙️ 系統管理 → 初始設定」→ 填「廠區設定」→ 選單 1 → 選單 2 →「建立各廠資料夾」。

## 常見問題

- **「還沒有啟用 Google Drive API」**：到 Apps Script 連結的 Google Cloud 專案啟用後，等幾分鐘再試。
- **「缺少雲端硬碟權限」**：確認第 3 步的 `oauthScopes`，再執行任一選單重新授權。
- **「備份沒有成功」**：Apps Script 每個專案最多 200 個版本，到「專案記錄」刪除舊版本。
- **貼執行記錄給別人看**：指令碼屬性的值請勿截圖外傳。
