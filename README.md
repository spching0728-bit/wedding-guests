# 婚禮賓客登記 APP · Jiajun & Peiching

手機用的賓客登記頁面，資料寫進 Google 試算表「婚禮賓客名單（Jiajun & Peiching）」。

- 前端：GitHub Pages（`index.html`、`config.js`、圖示與 `manifest.webmanifest`，可「加入主畫面」當 APP 用）
- 後台：Google Apps Script（`apps-script/Code.gs`），部署成網頁應用程式，負責讀寫試算表
- 名單與統計都在試算表裡；這個 repo 不含任何賓客資料

## 設定

1. 開啟試算表 →「擴充功能」→「Apps Script」，貼上 `apps-script/Code.gs`，把 `PIN` 改成自己的密碼。
2. 「部署」→「新增部署作業」→ 網頁應用程式；執行身分「我」，存取權「所有人」。
3. 把得到的 `https://script.google.com/macros/s/…/exec` 網址填進 `config.js`。
4. Settings → Pages → 從 `main` 分支根目錄發佈。
