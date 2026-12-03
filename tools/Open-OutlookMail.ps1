<#
.SYNOPSIS
  依 EntryID 在 Outlook 開啟原信（.md frontmatter 的 entry_id）。
  閱讀頁的「開原信」連結（maillink:<EntryID>）也是呼叫這支，見 Register-MailLink.ps1。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Open-OutlookMail.ps1 -EntryId 00000000...
#>
param(
    [string]$EntryId,
    [string]$Url
)

if ($Url) { $EntryId = ($Url -replace '^maillink:/*', '').TrimEnd('/') }
# 只接受十六進位，避免連結被拿來夾帶其他參數
if ($EntryId -notmatch '^[0-9A-Fa-f]{20,512}$') { throw "EntryID 格式不對：$EntryId" }

$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
$item = $null
try { $item = $ns.GetItemFromID($EntryId) } catch { }

# 信被搬到其他資料夾後 EntryID 會變：改用匯出 .md 的 received + message_id 到所有資料夾找
if (-not $item) {
    $mailRoot = Join-Path (Split-Path $PSScriptRoot -Parent) 'mail'
    $md = Get-ChildItem $mailRoot -Recurse -Filter *.md | Where-Object { $_.Directory.Name -eq 'msgs' } |
        Select-String -SimpleMatch "entry_id: $EntryId" -List | Select-Object -First 1
    if (-not $md) { throw "找不到原信（EntryID 已失效，匯出檔也沒有這筆）" }
    $head = Get-Content $md.Path -Encoding UTF8 -TotalCount 20
    $recv = [datetime](($head | Where-Object { $_ -like 'received:*' }) -replace '^received:\s*', '')
    $msgId = (($head | Where-Object { $_ -like 'message_id:*' }) -replace '^message_id:\s*', '').Trim('"')
    $PR_INTERNET_MESSAGE_ID = 'http://schemas.microsoft.com/mapi/proptag/0x1035001F'
    # Restrict 的時:分不可靠、日界還有時區偏移：前後各放寬一天，再比 Message-ID
    $filter = "[ReceivedTime] >= '{0:MM/dd/yyyy}' AND [ReceivedTime] < '{1:MM/dd/yyyy}'" -f $recv.Date.AddDays(-1), $recv.Date.AddDays(2)
    function Find-ByMessageId($folder) {
        try {
            foreach ($m in $folder.Items.Restrict($filter)) {
                try { if ($m.PropertyAccessor.GetProperty($PR_INTERNET_MESSAGE_ID) -eq $msgId) { return $m } } catch { }
            }
        } catch { }
        foreach ($sub in $folder.Folders) { $hit = Find-ByMessageId $sub; if ($hit) { return $hit } }
    }
    $item = Find-ByMessageId $ns.GetDefaultFolder(6).Parent
    if (-not $item) { throw "找不到原信：$msgId" }
}
$item.Display()
try { $item.GetInspector().Activate() } catch { }
