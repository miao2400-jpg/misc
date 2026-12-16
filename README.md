# 打卡小幫手

手機打卡、請假／加班／差旅申請的小工具，網頁在 `daka/`。

- `daka/index.html`：網頁本體（不含任何個人資料，設定用設定碼另外貼上）
- `daka/sync/Code.gs`：跨裝置同步與忘記打卡提醒用的 Google Apps Script 範本
- `tests/`：自動測試，全部用假資料（`node tests/gas-check.test.js`；`node tests/app.test.js` 需要 playwright）
