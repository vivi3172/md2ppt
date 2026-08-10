# MD2PPT

把 **Markdown（＋圖片）** 套用 `.pptx` 範本樣式，在**瀏覽器內**直接產生 PowerPoint 簡報。
內容與樣式分離、零安裝、**檔案不會上傳到任何伺服器**（全部在你的瀏覽器完成）。

## ✨ 特色

- **零安裝**：開啟網頁就能用。
- **不上傳**：內容與範本都留在你的瀏覽器，隱私安全。
- **不用學語法**：一般合法的 Markdown 就能產出合理簡報（`#` 封面、`##` 章節、`###` 內容標題、`![](img)` 一圖一頁、`-`/表格→重點…）。
- **兩種範本模式（自動判斷）**
  - **原型克隆**：範本含標記 → 直接克隆範本的實際投影片，**背景 / 裝飾 / 母片 / 佈景 100% 沿用**。
  - **主題版面**：一般 `.pptx` → 抽出配色 / 字型 / 尺寸，套用內建版面重繪。
- **範本標記精靈**：把你自己的 `.pptx` 點一點設定成「原型」，之後做簡報都能 100% 套用它（`web/make.html`）。

## 🚀 線上使用

部署到 GitHub Pages 後：`https://<user>.github.io/md2ppt/`

## 🖥 本機使用

因為用到 ES modules 與 fetch，需要透過 HTTP 開啟（不能直接雙擊 `file://`）：

```bash
python -m http.server 8000
```

瀏覽器開 `http://localhost:8000/web/` → 首頁選「做簡報」或「設定我的範本」。

## 📦 部署 GitHub Pages

Repo 已就緒：`web/` 自給自足（`web/vendor/` 內含 pptxgenjs＋jszip，無 CDN）、根目錄 `index.html` 會自動導向 `web/`、已含 `.nojekyll`。

1. Push 到 GitHub。
2. Settings → Pages → Deploy from branch → `main` /（root）。
3. 開 `https://<user>.github.io/md2ppt/`。

## 🧩 結構

| 路徑 | 說明 |
| --- | --- |
| `web/` | 純前端網頁 App（`index.html` 首頁、`app.js`、`make.html`/`make.js` 標記精靈、`lib/` 引擎、`vendor/` 函式庫、`templates/Default.pptx` 內建中性範本） |
| `src/` | 同構引擎：`parseMd`（Markdown→模型）、`theme`（抽色）、`render`（主題版面）、`fromTemplate`（原型克隆）、`makeProto`（範本標記） |
| `tools/` | `cli.mjs`（Node 產生器，開發用）、`make_default.mjs`（產生內建中性範本） |

> 更新 `src/*.mjs` 後，需同步複製到 `web/lib/*.js`（同內容、副檔名改 `.js`）。

## 🛠 開發（選用）

CLI 需要 Node 相依套件：

```bash
npm install
node tools/cli.mjs <內容資料夾> <範本.pptx> <輸出.pptx>
```

## 授權

本專案採用 [MIT License](LICENSE)，歡迎自由使用、修改與散布。
