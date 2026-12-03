# maildomain

把每天的 Outlook 信件整理成可追蹤的知識：匯出 → 依專案貼標 → 產生給 AI 讀的輕量摘要 → AI 註記與更新知識庫 → 產出本機報告頁。目的是讓「昨天有哪些信、哪些要我處理、哪些事還沒結」有一個每天滾動更新的答案，並逐步累積成專業與專案知識。

**這個 repo 只有方法與工具，不含任何郵件或知識庫內容。** 你的資料留在本機，`.gitignore` 已排除（見下）。

## 流程
1. 讀前次待辦（`knowledge\todo-next.md`）
2. 匯入報告頁的閱讀狀態（`tools\Import-Status.ps1`）
3. 匯出收件匣郵件為 Markdown（`tools\Export-OutlookMail.ps1`）
4. 依專案與群組貼標（`tools\Tag-Projects.ps1`）
5. 建立輕量摘要與寄件備份／刪除郵件／行事曆快照（`tools\Build-MailContext.ps1`）
6. AI 只讀輕量摘要做盤點與註記
7. 更新知識庫（`knowledge\`）
8. 產出本機 HTML 報告（`tools\Build-DailyReport.ps1`）

完整說明見 [`docs/mail-check.md`](docs/mail-check.md)；踩過的坑見 [`docs/gotchas.md`](docs/gotchas.md)；安裝見 [`SETUP.md`](SETUP.md)。

## 內容
| 路徑 | 說明 |
|---|---|
| `CLAUDE.md` | 給 AI 代理的指南範本 |
| `docs\` | 每日盤點流程、技術注意事項 |
| `tools\` | PowerShell 5.1 與 Python 腳本（須存為 UTF-8 with BOM） |
| `tools\safety_gate.py` | 提交／推送前的去敏安全閘門 |
| `knowledge\README.md` | 知識庫結構說明 |

## 資料與隱私
- 郵件（`mail\`）、報告（`reports\`）、知識庫內容（`knowledge\*`）、閱讀狀態、個人化設定（`tools\projects.json`）都不進版控。
- 文件與腳本中的專案、公司、人名皆為代稱（Project A、ORG、Delegate 等），使用前換成你自己的。
- **安全閘門**：`tools\safety_gate.py` 會在提交與推送前檢查機敏內容（禁止的檔案類型、信箱、本機路徑、你的私有詞庫、金鑰），並可依代稱對照表產生去識別化副本。clone 之後先做一次：
  ```
  python -m pip install --user detect-secrets
  python tools/safety_gate.py init          # 建立私有詞庫 safety-terms.local.txt，填入公司、專案、人名等
  python tools/safety_gate.py install-hook  # 之後每次 commit／push 自動檢查
  ```
  金鑰偵測使用開源的 [detect-secrets](https://github.com/Yelp/detect-secrets)（Apache-2.0）。私有詞庫與代稱對照表（`*.local.*`）不進版控。閘門是輔助，不能取代提交前自己看一眼。

## 授權
見 [LICENSE](LICENSE)。
