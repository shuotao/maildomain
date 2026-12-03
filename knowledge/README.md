# knowledge\（本機知識庫，內容不進版控）

這個資料夾由每日郵件盤點流程累積，**內容是你的內部資料，已被 `.gitignore` 排除**。這裡只說明結構。

| 檔案 | 內容 |
|---|---|
| `daily\<date>.json` | 每封 To-me（及標記「請細讀」）信件的註記：`type`、`systems`、`summary`、`action`、`priority`、`highlights`、`topic`；key 為 `mail\<date>\msgs\` 的檔名 |
| `threads.json` | 依主題彙整：`understanding`（目前理解）、`events`（事件與日期）、`follow`（待追蹤）、`match`（自動關聯規則）、`asof` |
| `status.json` | 待處理項目狀態：`s`（`done` 完成／`skip` 他人負責）、`t`（時間）、註記「封存（日期）：理由」。有證據才封存 |
| `status-log.md` | 每輪匯入與封存的紀錄 |
| `orgs.json` | 組織／單位歸屬（業主／顧問／廠商／內部）；不確定的標 `confirmed: false` |
| `todo-next.md` | 下次盤點要先查證的待辦短清單，每輪重寫 |

編碼：`*.json` 為 UTF-8 with BOM，Python 讀寫用 `encoding="utf-8-sig"`。

初始化：執行 `tools\Init-Knowledge.ps1`，會建立空骨架（`threads.json` 含 `asof`／`topics`／`glossary`，`status.json` 含 `items`，`orgs.json` 含 `units`／`domains`）；已存在的檔案不會覆寫。
