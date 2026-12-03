# 每日郵件盤點流程（MAIL CHECK）

> 使用者問「昨天發生甚麼樣的信件」或執行每日 MAIL CHECK 時讀這份。路徑皆相對於工作區根目錄（`tools\*.ps1` 以自身位置推算根目錄，不寫死路徑）。

適用情境：使用者詢問「昨天發生甚麼樣的信件」或執行每日 MAIL CHECK。
執行環境：於工作區根目錄使用 Windows PowerShell 5.1（`powershell.exe -ExecutionPolicy Bypass -File ...`）。

### 日期與週一規則
- 找出最新的 `reports\<date>.html`，從**隔天**一路匯出至**昨天**（絕不跳過週末或休假日），每天各跑一次匯出。
- **週一規則**：一次匯出上週五、六、日三天（每天各跑一次 `Export-OutlookMail.ps1 -Start <date>`），三天的 To-me 信皆須註記，最後只產出一份 `reports\<週日>.html`（`Build-DailyReport.ps1 -Date <週日> -Since <週五>`），整合於同一頁。若上週五已有報告，則從報告隔天開始。

### 標準 8 步驟

1. **讀取既有待辦與回饋紀錄**
   - 先讀 `knowledge\todo-next.md` 與 `knowledge\status-log.md` 最新段落，掌握前次未結與待查證事項。

2. **匯入閱讀頁狀態**
   - 執行 `tools\Import-Status.ps1`（自動抓取 `status-export\` 或「下載」資料夾中最新的 `mail-status_*.json`，合併至 `knowledge\status.json` 並附加紀錄至 `knowledge\status-log.md`）。
   - **備援讀取（若無匯出檔或按鈕異常）**：直接從 Edge **Profile 7** localStorage（key `_file://<NUL><SOH>mailstate`）擷取：
     1. 複製 `Local Storage\leveldb` 至暫存目錄。
     2. 執行 `python -I tools\read_edge_state.py <copy> <out.json>`；同時檢查 `.ldb`（`python -I tools\read_edge_ldb.py <copy>\<newest>.ldb <out.json>`），取 `seq` 較大者。
     3. 執行 `tools\Import-Status.ps1 -Path <out.json>`。
   - 將使用者的狀態變更、文字選取註記（`hl/<id>`，標籤含 `重要`／`疑問`／`待確認`／`更正`）併入 `threads.json`（事件加註日期與前綴「（你的回饋）」）及對應 `daily\*.json`；標籤為 `更正` 時直接修正原註記錯誤。

3. **匯出 Outlook 收件匣郵件**
   - 執行 `tools\Export-OutlookMail.ps1 -Start <date>`（僅匯出收件匣＋子資料夾的收到信件，略過會議邀請；DASL 範圍前後各放寬一天並以 `ReceivedTime` 精確過濾，且同時比對 `entry_id` 與 `message_id` 避免搬移後重複匯出）。

4. **專案與群組貼標**
   - 執行 `tools\Tag-Projects.ps1`（依 `tools\projects.json` 規則貼標：Project A / PRJB / PRJC / PRJD、`_系統通知`、`_行政人資`）。

5. **建置輕量化 Context 與 Outlook 審計快照**
   - 執行 `tools\Build-MailContext.ps1 -Date <date> -IncludeOutlookAudit`。
   - 自動產出輕量化 `mail\<date>\context.json`、`mail\<date>\context.md` 與 `audit-snapshot.json`：
     - 去除冗長引用串與簽名檔
     - 自動註記 postmaster / 104 / 系統通知等樣板信
     - 匯出**寄件備份、刪除的郵件、行事曆**審計快照
     - 自動檢查 PRJA 重要信件未包含 Delegate 的清單
     - 壓縮活躍 threads 與 TODO 上下文

6. **AI 輕量化盤點與註記（Context-First 原則）**
   - **AI 只讀輕量化 `context.md`／`context.json` 與 `audit-snapshot.json` 進行盤點與註記**，大幅節省 token 與系統資源。
   - **何時才讀原始 `mail\<date>\msgs\*.md`**：僅在遇到複雜爭議需細讀全文，或使用者標記「請細讀」的信件時，才開啟原始 `.md`。
   - **分層原則**：優先註記第一層 **To-me** 信件；第二層 **CC-me** 僅列表並透過 `threads.json` 的 `match` 自動關聯，除非使用者要求或標記「請細讀」才細讀註記。
   - **查證原則**：逐項核對 `todo-next.md` 與待辦「做完沒」前，**必須對照寄件備份、刪除的郵件與行事曆**。使用者常刪掉已讀回覆或直接回信；且使用者把信標為「完成」不代表事情真的做完（例如已標完成但尚未排面試或未寄連結），務必以寄件備份與行事曆為準。

7. **更新知識庫 (`knowledge\`)**
   - `knowledge\daily\<date>.json`：寫入每封 To-me（及「請細讀」）信件的 `type`、`systems`、`summary`、`action`、`priority`、`highlights`、`topic`（key 為 `msgs` 檔名）。
   - `knowledge\threads.json`：更新相關主題的 `understanding`、`events`、`follow` 並推進 `asof`。
   - `knowledge\status.json`（**有證據才封存**）：已完成或已由他人負責的待處理項目與主題待追蹤，寫入 `s="done"`（完成）或 `s="skip"`（他人負責）、`t` 設為現在時間、註記「封存（日期）：理由」。**必須具備信件／寄件備份／行事曆證據**；證據不足者一律保留不封存。
   - `knowledge\status-log.md`：記錄本輪封存項目與回饋整合。
   - `knowledge\orgs.json`：更新組織／單位歸屬（業主／顧問／廠商／內部）；不確定的猜測標記 `confirmed: false` 並請使用者確認。
   - `knowledge\todo-next.md`：依期限、招募、PRJA、PRJC、課程、PRJB 等分組重寫新版待辦短清單，並更新檔頭日期。

8. **產出本機 HTML 報告**
   - 執行 `tools\Build-DailyReport.ps1 -Date <date>`（自動 `-Since` 接續前一份報告隔天；週一指定 `-Date <週日> -Since <週五>`）。
   - 使用者只開啟最新報告頁，所有「前幾天未結」、主題待追蹤與舊 CC「請細讀」項目皆須滾動帶入最新頁；必要時同步重建先前日期以確保跨日連結正確。
   - 每封信附「開原信」連結（`maillink:` 協定，由 `tools\Register-MailLink.ps1` 註冊於 HKCU）。

---

## 專項：PRJA 重要信轉寄 Delegate 確認機制
- **收件人**：Delegate（協作同仁姓名，`delegate@example.com`）。
- **篩選條件**：PRJA 專案＋重要事項（建築底圖更新、ACC 上傳、有期限的系統要求），且 Delegate 不在收件／副本中。
- **逐封比對**：不可只比對主旨（同串後續更新版主旨相同），須逐封確認該封信本身含 Delegate，或該封之後已有轉寄給 Delegate 的同主旨信／同串含 Delegate 才算已涵蓋。
- **先確認再寄送**：一律先列出清單請使用者確認後，再透過 Outlook COM `Forward()` 轉寄，正文前加註「Delegate，轉給你掌握…・一句重點…（署名）」。大附件（約 24MB）寄出後會暫停於寄件匣，須待寄件匣清空並至寄件備份確認附件完整，完成後於 `threads.json` 記錄事件。
