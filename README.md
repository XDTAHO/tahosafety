# 風險危害告知系統（多廠版）

訪客與員工用手機填寫的風險危害告知表單。各廠共用題目，每廠有自己的連結：`https://tahosafety.pages.dev/?site=廠區代碼`，例如 `?site=XD`。首頁（沒有 `?site=`）是入口，列出開放填寫的廠區，按鈕會依廠數自動排版。

由單廠穩定版 V1.0（[XDTAHO/Tahoxdsafty](https://github.com/XDTAHO/Tahoxdsafty)）延伸。兩版的網站、題目、金鑰、試算表和 Firebase 專案都分開，互不影響。

| 位置 | 內容 |
|---|---|
| `index.html` | 首頁入口；表單網頁依網址的 `site` 顯示廠名，把回覆送到 `/api/submit` |
| `tailwind.css` | 網頁樣式，由 `index.html` 產生，請勿手動修改 |
| `ui-text.json` | 按鈕與提示訊息的翻譯；中文要和 `index.html` 裡 `t('…')` 的文字完全相同 |
| `functions/api/form.js` | 提供首頁的廠區清單、題目與該廠廠名，接收試算表發佈的內容。換網址時要同時改 `PRODUCTION_HOST`、`functions/api/qr.js` 和 `GAS/SYNC.gs` 的 `SITE_URL` |
| `functions/api/submit.js` | 檢查回覆（廠區、機器人驗證、題目、選項、長度），通過後寫入 Firestore |
| `functions/api/qr.js` | 產生各廠表單連結的 QR code：`/api/qr?site=XD` |
| `lib/qrcode.js` | QR code 編碼，[qrcode-generator](https://github.com/kazuhikoarase/qrcode-generator) 1.4.4（MIT 授權） |
| `templates/` | 各廠海報（`poster.pptx`）和使用說明（`site-guide.docx`）的範本，由試算表程式讀取並填入 `{{廠名}}` 等內容 |
| `GAS/` | 主試算表的 Apps Script 程式，說明見 [GAS/README.md](GAS/README.md) |

資料流向：

- **題目與廠區**：主試算表 → `/api/form`（Cloudflare KV）→ 表單網頁
- **回覆**：表單網頁 → `/api/submit` → Firestore `submissions_multi` → 主試算表「回覆紀錄」→ 各廠回覆檔案

## Cloudflare 設定

Pages → `tahosafety` → 設定（Production）。修改後要重新部署才會生效。

| 名稱 | 類型 | 內容 |
|---|---|---|
| `KV_BINDING` | KV 繫結 | 存放目前線上的題目與廠區；要用新的命名空間，不可以和單廠版共用 |
| `CF_API_KEY` | Secret | 試算表發佈用的金鑰，不要和單廠版相同 |
| `FIREBASE_SERVICE_ACCOUNT` | Secret | 多廠版自己的 Firebase 專案的服務帳號 JSON。要和主試算表的指令碼屬性相同；換專案時兩邊一起換，不用改程式 |
| `TURNSTILE_SITE_KEY` | Text | Turnstile 網站金鑰 |
| `TURNSTILE_SECRET_KEY` | Secret | Turnstile 密鑰 |

## 修改網頁樣式

改了 `index.html` 的 class 之後，要重新產生 `tailwind.css`：

```sh
printf '@tailwind base;\n@tailwind components;\n@tailwind utilities;\n' > in.css
npx tailwindcss@3.4.17 -i in.css -o tailwind.css --content ./index.html --minify
rm in.css
```

## 部署

`main` 更新後 Cloudflare Pages 會自動部署網站；`GAS/` 的修改要另外在主試算表選單「⚙️ 系統管理 → 檢查並更新程式」套用。

## 修改海報

用 PowerPoint 或 python-pptx 修改 `templates/poster.pptx`：保留 `{{廠名}}`、`{{英文廠名}}`、`{{表單連結}}`、`{{語言}}` 四個文字框；廠名和英文廠名的字級要維持 44.01、18.01（程式靠這兩個值自動縮放）；QR code 必須是 `ppt/media/image1.png`。改完把 `GAS/DOCS.gs` 的 `POSTER_VERSION` 換一個值，各廠海報會在下次發佈時重做。

這個 repo 是公開的，請勿放入任何金鑰、密碼或回覆資料。
