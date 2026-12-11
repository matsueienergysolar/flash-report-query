# 模組閃測快速查詢：Wix 嵌入版（每小時自動更新）

## 架構

```
Google Drive（FLASH_REPORT 資料夾）
        │  每小時自動抓取（GitHub Actions）
        ▼
GitHub Pages：https://你的帳號.github.io/flash-report-query/   ← 查詢網頁本體
        │  iframe 嵌入
        ▼
你的 Wix 網站頁面
```

- 不需要自己的伺服器或電腦開機，全部在 GitHub 上免費執行。
- Wix CMS 的集合上限（Business 方案 2 萬筆）裝不下 21.8 萬片模組，所以網頁放在 GitHub Pages，再嵌進 Wix。

> ⚠️ **資料會公開**：GitHub Pages 的網址任何人都能開。Wix 頁面就算設成會員限定，知道 GitHub 網址的人仍然能直接查詢。資料如果不能公開，請不要用這個方案。

```
flash-report-query/
├─ web/                     ← 查詢網頁（含 2026-12-11 的資料）
│   ├─ index.html
│   └─ data/                ← 查詢資料，更新程式自動產生
├─ updater/
│   ├─ update.py            ← 從 Drive 抓報告、解析、產生資料
│   ├─ config.json          ← 資料夾 ID 等設定（不含密碼）
│   └─ requirements.txt
└─ .github/workflows/update.yml   ← 每小時自動執行的排程
```

---

## 步驟一：建立 GitHub 專案（約 5 分鐘）

1. 到 <https://github.com> 註冊或登入。
2. 右上角「+」→「New repository」，名稱填 `flash-report-query`，選 **Public**，按「Create repository」。
   （免費帳號要用 GitHub Pages，專案必須是 Public。）
3. 在新專案頁面點「uploading an existing file」，把解壓縮後 `flash-report-query` 資料夾**裡面的所有內容**拖進去（包含 `.github` 資料夾），按「Commit changes」。
   - Windows 預設會隱藏 `.github` 這種點開頭的資料夾：檔案總管 →「檢視」→ 勾選「隱藏的項目」。
   - 如果網頁上傳漏掉 `.github`，可以在專案裡「Add file → Create new file」，檔名打 `.github/workflows/update.yml`，再把檔案內容貼上。

## 步驟二：開啟 GitHub Pages

專案頁面 →「Settings」→ 左側「Pages」→「Build and deployment」的 Source 選 **GitHub Actions**。

## 步驟三：讓 GitHub 能讀 Google Drive（約 10 分鐘）

1. 到 <https://console.cloud.google.com/> 建立一個專案（名稱隨意）。
2. 「API 和服務」→「程式庫」→ 搜尋 **Google Drive API** → 啟用。
3. 「API 和服務」→「憑證」→「建立憑證」→「服務帳戶」→ 取個名稱 → 完成。
4. 點進這個服務帳戶 →「金鑰」→「新增金鑰」→「JSON」，下載金鑰檔。
5. 用記事本打開金鑰檔：
   - 複製 `client_email` 的值（像 `xxx@xxx.iam.gserviceaccount.com`）。
   - 到 Google Drive，在 FLASH_REPORT 那個**最上層資料夾**按「共用」，把這個 email 加成**檢視者**。子資料夾會自動一起共用。
6. 回到 GitHub 專案 →「Settings」→「Secrets and variables」→「Actions」→「New repository secret」：
   - Name：`GDRIVE_SA_KEY`
   - Secret：把金鑰檔的**全部內容**貼上
   - 按「Add secret」

> 金鑰只存在 GitHub 的加密 Secret 裡，不會出現在網頁或專案檔案中。**不要**把金鑰檔上傳到專案。

## 步驟四：第一次執行

專案 →「Actions」→ 左側「更新 FLASH_REPORT 查詢資料」→「Run workflow」。

約 2～3 分鐘後出現綠色勾勾就完成了。點進去，`deploy` 那一格會顯示網址，例如：

```
https://你的帳號.github.io/flash-report-query/
```

先在瀏覽器打開確認能查詢。之後**每小時會自動更新一次**，網頁上方會顯示「資料更新於 …」。

---

## 步驟五：嵌入 Wix

1. 打開 Wix 編輯器，進入要放查詢功能的頁面。
2. 左側「新增元素」→「嵌入程式碼」→ 選 **「嵌入網站」**（Embed a site）。
3. 點「輸入網址」，貼上 `https://你的帳號.github.io/flash-report-query/`，按「套用」。
4. 把元件拉寬到整個頁面寬度，高度建議 **1200 像素以上**（查詢結果表格才看得完整）。
5. 發布網站。

**手機版**：Wix 的手機版需要另外調整元件大小。到手機版編輯器把元件寬度拉滿、高度設 1000 以上。

**也可以不嵌入**：在 Wix 選單加一個連結，直接開新分頁到 GitHub 網址，畫面最大、操作最順。

---

## 運作方式

- 每小時自動掃描 Drive 資料夾（含所有子資料夾），抓檔名含 `FLASH_REPORT` 的 `.xlsx`、`.xls` 與 Google 試算表。
- 只下載新增或有修改的檔案，Drive 上刪除的報告也會從查詢資料移除。
- 某個檔案下載或解析失敗時會略過並記錄在 Actions 執行紀錄，不會中斷更新。
- 更新失敗（例如金鑰失效）時不會覆蓋網頁，會保留上一次成功的資料，GitHub 也會寄 email 通知你。

## 常見問題

- **Actions 出現「尚未設定 GDRIVE_SA_KEY」**：步驟三第 6 點的 Secret 名稱要完全一樣。
- **Actions 出現 403 / 404**：服務帳號還沒加入資料夾共用，或 `updater/config.json` 的 `folder_id` 錯了。
- **網頁顯示「找不到 data/…」**：第一次執行還沒完成，或 Pages 的 Source 沒有設成 GitHub Actions。
- **想改更新頻率**：編輯 `.github/workflows/update.yml` 的 `cron`。`"7 * * * *"` 是每小時，`"7 */6 * * *"` 是每 6 小時。GitHub 的排程時間有時會延遲幾分鐘到十幾分鐘，屬正常現象。
- **自動更新停了**：公開專案連續 60 天沒有任何異動時，GitHub 會暫停排程。到「Actions」頁面按「Enable workflow」就能恢復。
- **嵌入後按「複製結果」沒反應**：有些瀏覽器不允許嵌入的網頁寫入剪貼簿，網頁會改跳出一個已經全選好的文字框，按 Ctrl+C 複製即可。
