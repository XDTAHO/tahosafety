# M06 給小G：首頁入口、刪除勾選的廠

Repo：`XDTAHO/tahosafety`（公開，`main` 合併後 Cloudflare Pages 會自動部署，表單已上線）
基準：`main` @ `7b54335717e4bdf220bde02fb89ee1d149810870`（之後只多了 `claude/M06-*` 暫用檔）

## 目標

程式已由 Claude 寫好並測試。請用 `claude/` 的 10 個暫用檔取代對應檔案、清掉暫用檔，開 Draft PR。

## 規則

1. 只做這裡列出的事。發現其他問題寫在回報的「建議」，不要順手改。
2. 不得改寫、重新輸入、格式化或「修正」檔案內容。請用 `git mv -f` 或 `cp` 搬檔案，或用 Git Data API 直接引用下表的 blob SHA；不要把內容讀出來再重新產生。
3. 不直接 commit 到 `main`，不合併 PR。
4. 實際狀態和這份指令不符（SHA 不同、檔案不存在）時，停下來回報，不要自行取捨。
5. 不要動單廠版 repo `XDTAHO/Tahoxdsafty`，不要送測試資料到正式網站，不要執行 Apps Script。
6. 不要在 PR、commit 或回報裡寫出任何密鑰或密碼。
7. 沒有實際執行的檢查寫「未執行」，不要寫成通過。

## T1 確認檔案

從最新的 `main` 確認來源與目的地目前的 blob SHA 都相符（`git hash-object <檔案>` 或 `git rev-parse main:<檔案>`）：

| 來源（main） | 來源 blob SHA | 目的地 | 目的地目前的 blob SHA |
|---|---|---|---|
| `claude/M06-form.js` | `31733c2b62bb3f4fd1e569884fc4a447a3fc316e` | `functions/api/form.js` | `8af7136446ea9ce5cef70c37c865e8713ad679a4` |
| `claude/M06-index.html` | `7298c95061115732966715954075d217e2ec15a1` | `index.html` | `a23aeca2c2974027c8a2a64e6b2c2369471469c3` |
| `claude/M06-REPLIES.gs` | `9deeefdf050e281b04e4afab41daff996f073f87` | `GAS/REPLIES.gs` | `dbe07aa25b9c8f979346c4ef509662a605483ae5` |
| `claude/M06-SETUP.gs` | `6b5d86483986edbff9c8c4df954ddd404f0f0269` | `GAS/SETUP.gs` | `b9f5358d4f132a42d9891aae655a6a727019327a` |
| `claude/M06-SITES.gs` | `f0e56d1b86e8d51b56814d96e7a6b26ab127cc1e` | `GAS/SITES.gs` | `59222a3fc758e05c758c12754d864148ef4e4950` |
| `claude/M06-SYNC.gs` | `b900a1b8d16c0355dde5ebddddf0519e377135dd` | `GAS/SYNC.gs` | `cc2e3318939bd472ff31af7b9809ca702eeebc41` |
| `claude/M06-sync-manifest.json` | `534331e215c00299f80f0b9480793462c057b680` | `GAS/sync-manifest.json` | `81d812b07db11987faf1508ecb375bc7cd54b02e` |
| `claude/M06-tools.gs` | `866c1d4977e08fb79193bb2952e267525cbe749e` | `GAS/tools.gs` | `ebf7c791fe5aec6d147e2b0d08b9e58ca5b8fef7` |
| `claude/M06-GAS-README.md` | `c84c098ab9212b13bcc8a01a14b7a89b2e7e18d9` | `GAS/README.md` | `b6eccdec014109a88f230cc5796708092d2e1b06` |
| `claude/M06-README.md` | `e37917c9662f3114746ed83c33ab39887f3ccccc` | `README.md` | `e16eeb2029cf5f21fb17863b283fdbe408419acd` |

全部都是 LF 換行、UTF-8，請勿轉換。

## T2 建立分支

從最新的 `main` 建立 `feature/m06-portal-delete-site`。

## T3 Commit 1：網站（兩個檔案必須在同一個 commit）

更新 `functions/api/form.js`、`index.html`。
commit 訊息：`網站：首頁改為廠區入口（M06）`

## T4 Commit 2：Apps Script（6 個檔案必須在同一個 commit）

更新 `GAS/REPLIES.gs`、`GAS/SETUP.gs`、`GAS/SITES.gs`、`GAS/SYNC.gs`、`GAS/sync-manifest.json`、`GAS/tools.gs`。
commit 訊息：`Apps Script：刪除勾選的廠（M06）`

## T5 Commit 3：說明文件

更新 `GAS/README.md`、`README.md`。
commit 訊息：`文件：首頁入口與刪除廠區說明（M06）`

## T6 Commit 4：清理暫用檔

刪除 `claude/` 裡所有 `M06-` 開頭的檔案（含本指令）。
commit 訊息：`交接暫存：清理 claude/（M06）`

## T7 檢查

- 10 個目的地檔案的 blob SHA 與上表的來源相同。
- 和 `main` 相比：只修改 10 個檔案、刪除 `claude/M06-*`，沒有其他變動。
- `tailwind.css`、`functions/api/submit.js`、`functions/api/qr.js`、`templates/`、`GAS/RepoSync.gs`、`GAS/DOCS.gs`、`GAS/I18N.gs`、`GAS/MAIN.gs` 沒有變動。

## T8 開 Draft PR

- base `main`，head `feature/m06-portal-delete-site`
- 標題：`M06：首頁入口、刪除勾選的廠`
- 內容：列出修改的檔案，並註明「合併後：主試算表選單『系統管理 → 檢查並更新程式』更新到 M06，再重新整理試算表」。

## 回報（PR 留言，並在對話貼一份給專案擁有者轉給 Claude）

```text
回報：M06
PR：<連結>
分支／最新 commit：feature/m06-portal-delete-site @ <SHA>
任務：T1～T8 各自完成／未完成與原因
變更檔案：<清單>
SHA 驗證：<全部相符／不符的檔案>
待確認問題：<無，或逐條列出>
建議：<無，或逐條列出>
```
