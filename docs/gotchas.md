# 技術規範與已知坑（Gotchas）

> 寫或改 `tools\` 腳本、處理 Outlook COM、編碼、PDF 前讀這份。

- **UTF-8 with BOM 規則（防止 Edge 亂碼與 PS 5.1 編碼錯誤）**：
  - 所有 PowerShell 5.1 腳本（`tools\*.ps1`）**必須存為 UTF-8 with BOM**。
  - 所有 `mail\<date>\msgs\*.md` **必須存為 UTF-8 with BOM**（報告頁點擊標題會在 Edge 直接開 `.md`，無 BOM 會被誤判為 Big5 變成亂碼；任何修改 `.md` 的工具皆須保留 BOM）。
  - `knowledge\*.json` 含 BOM，Python 讀寫一律使用 `encoding="utf-8-sig"`。
- **Python 標準輸出編碼**：`python -I` 會忽略 `PYTHONIOENCODING`，Python 腳本內必須加上 `sys.stdout.reconfigure(encoding="utf-8")`。
- **Outlook EntryID 搬移失效**：使用者會將信搬進子資料夾（如 `Inbox\00專案A`），搬移後 `EntryID` 失效導致 `GetItemFromID` 失敗。開信、轉寄與增量匯出皆須以 **Message-ID**（`PR_INTERNET_MESSAGE_ID`）備援並遞迴資料夾搜尋。
- **Outlook Restrict 日界與時分漂移**：本機 Outlook DASL `Restrict` 對時分與日界不可靠，查詢時必須將範圍前後各放寬一天，再於迴圈內以 `ReceivedTime` 精確過濾。
- **PDF 轉換一律用 MarkItDown**：禁止使用 Word COM 開啟 PDF（曾導致卡死）。
- **PowerShell 函式命名**：避免與內建別名衝突（如 `md`、`h`），一律使用 `Verb-Noun` 命名。
- **人名比對防誤中**：使用 regex 搜尋人名時注意子字串誤中（例如 `Ann` 會誤中 `Joanne`），優先比對 SMTP 或加上詞邊界。
- **閱讀頁匯出按鈕與關閉分頁**：匯出按鈕不跳權限詢問（資料夾權限為 `granted` 才寫入 `status-export\`，否則立刻下載至「下載」；`Shift+點擊` 重選資料夾；8 秒看門狗逾時改下載）。若需自動關閉舊報告分頁，僅對標題為「`<日期> 收件`」的 Edge 分頁送出 `Ctrl+W`。
- **禁止卡住與逾時規則**：不得執行會互動式阻塞或無限掛起的指令（如 Word COM 轉 PDF、無逾時保護的外部工具）；Outlook COM 查詢應透過快取（如 `Get-RecipientSmtp` 的 `$script:smtpCache`）與合理範圍篩選，避免執行逾時或卡死。
