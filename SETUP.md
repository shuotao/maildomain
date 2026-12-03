# 安裝與設定

工具不寫死路徑：`tools\*.ps1` 以自身位置推算工作區根目錄，資料夾放哪裡都能跑。

## 需求
- Windows、Outlook 桌面版（已登入信箱）、Windows PowerShell 5.1、Microsoft Edge
- Python 3（只有讀取 Edge 閱讀狀態的備援腳本需要）
- 一個能讀寫本機檔案並執行指令的 AI 代理（例如 Claude Code）

## 步驟
1. 取得本 repo，放到任意資料夾。
2. 複製 `tools\projects.example.json` 為 `tools\projects.json`，改成你的專案名稱與關鍵字（這個檔不進版控）。
3. 開啟 `tools\Export-OutlookMail.ps1` 與 `tools\Tag-Projects.ps1`，把 `$InternalDomainPattern` 改成你公司信箱網域的關鍵字（用來區分內部與外部寄件者）。
4. 執行一次 `tools\Init-Knowledge.ps1` 建立空的知識庫骨架（結構說明見 `knowledge\README.md`）。
5. 執行一次 `tools\Register-MailLink.ps1`，註冊報告頁「開原信」連結（寫入目前使用者的登錄檔）。
6. 編輯 `CLAUDE.md`，填入你的身分、專案、語言。
7. `docs\mail-check.md` 步驟 2 的 Edge 設定檔編號（Profile N）改成你電腦的編號（在 `edge://version` 查）。
8. 若會把修改推回 repo：照 README「資料與隱私」安裝安全閘門（`safety_gate.py init`、`install-hook`）。
9. 對 AI 代理說「昨天有哪些信」，並指定第一次的起始日期。

## 需要依個人情況調整的地方
- `docs\mail-check.md` 的「專項：重要信轉寄確認機制」與 `tools\Build-MailContext.ps1` 中對應的檢查，是「某專案的重要信要確認協作同仁有收到」的範例；請改成你的專案名稱與同仁信箱，或整段移除。
- 報告頁文字與分類（系統通知、行政人資等）可在 `tools\projects.json` 的 `groups` 調整。
