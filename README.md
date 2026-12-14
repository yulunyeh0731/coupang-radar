# 酷澎撿便宜雷達

每天早上自動掃描酷澎台灣（唯讀、不登入、不購買），記錄價格歷史，找出值得撿的福利品、降價與歷史低價。

- `index.html`：手機版儀表板（GitHub Pages）
- `coupang-radar.user.js`：Tampermonkey 掃描腳本，會從這裡自動更新
- `gas/`：Google Apps Script 後端（存價格歷史、判斷好康）

設定（關鍵字、追蹤清單、通知門檻）在 Google 試算表的「關鍵字」「追蹤清單」「規則」分頁調整，不用改程式。
SECRET 只存在各電腦的 Tampermonkey 裡，不在這個 repo。
