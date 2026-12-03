<#
.SYNOPSIS
  匯出 Outlook 收件匣（含子資料夾）指定日期範圍的收到信件為 Markdown。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Export-OutlookMail.ps1 -Start 2026-10-28 -End 2026-10-29
  -End 為不含當天的結束日（預設 Start + 1 天）。-Force 會覆寫已匯出的檔案。
#>
param(
    [Parameter(Mandatory = $true)][datetime]$Start,
    [datetime]$End,
    [string]$OutRoot,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
if (-not $OutRoot) { $OutRoot = Join-Path (Split-Path $PSScriptRoot -Parent) 'mail' }
if (-not $End) { $End = $Start.Date.AddDays(1) }

# MAPI 屬性
$PR_SMTP_ADDRESS        = 'http://schemas.microsoft.com/mapi/proptag/0x39FE001F'
$PR_SENDER_SMTP_ADDRESS = 'http://schemas.microsoft.com/mapi/proptag/0x5D01001F'
$PR_ATTACH_CONTENT_ID   = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$PR_ATTACHMENT_HIDDEN   = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'
$PR_INTERNET_MESSAGE_ID = 'http://schemas.microsoft.com/mapi/proptag/0x1035001F'

$Utf8NoBom  = New-Object System.Text.UTF8Encoding($false)
$Utf8Bom    = New-Object System.Text.UTF8Encoding($true)
$InternalDomainPattern = 'example'   # 改成你公司的信箱網域關鍵字   # 網域含此字串視為內部

# ---------- 輸出資料夾 ----------
$label = if ($End -eq $Start.Date.AddDays(1)) { $Start.ToString('yyyy-MM-dd') } else { '{0:yyyy-MM-dd}_{1:yyyy-MM-dd}' -f $Start, $End.AddDays(-1) }
$OutDir  = Join-Path $OutRoot $label
$MsgDir  = Join-Path $OutDir 'msgs'
$ErrLog  = Join-Path $OutDir '_errors.log'
New-Item -ItemType Directory -Force -Path $MsgDir | Out-Null
if (Test-Path $ErrLog) { Remove-Item $ErrLog }

function Write-Err([string]$msg) {
    [IO.File]::AppendAllText($ErrLog, ("[{0:HH:mm:ss}] {1}`n" -f (Get-Date), $msg), $Utf8NoBom)
    Write-Warning $msg
}

# ---------- 小工具 ----------
function Get-Prop($obj, [string]$tag) {
    try { return $obj.PropertyAccessor.GetProperty($tag) } catch { return $null }
}

function Q([string]$s) {
    # YAML 雙引號字串
    if ($null -eq $s) { $s = '' }
    '"' + ($s -replace '\\', '\\' -replace '"', '\"' -replace "`r?`n", ' ') + '"'
}

function QList($arr) {
    if (-not $arr -or @($arr).Count -eq 0) { return '[]' }
    '[' + ((@($arr) | ForEach-Object { Q $_ }) -join ', ') + ']'
}

function Safe-Name([string]$s, [int]$max) {
    if (-not $s) { $s = 'no-subject' }
    $s = $s -replace '[\\/:*?"<>|\r\n\t#%&{}\[\]]', ' ' -replace '\s+', '-' -replace '-+', '-'
    $s = $s.Trim('-', '.', ' ')
    if ($s.Length -gt $max) { $s = $s.Substring(0, $max).TrimEnd('-', '.') }
    if (-not $s) { $s = 'x' }
    $s
}

function Esc-Md([string]$s) {
    # 表格/行內用：避免破壞 markdown 表格
    if ($null -eq $s) { return '' }
    ($s -replace '\|', '\|' -replace "`r?`n", ' ')
}

function Format-Person($name, $smtp) {
    if ($smtp -and $name -and ($name -ne $smtp)) { return "$name <$smtp>" }
    if ($smtp) { return $smtp }
    return $name
}

function Is-External($smtp) {
    return ($smtp -and $smtp -match '@' -and $smtp -notmatch $InternalDomainPattern)
}

function Get-SenderSmtp($mail) {
    try {
        if ($mail.SenderEmailType -eq 'EX') {
            $smtp = Get-Prop $mail $PR_SENDER_SMTP_ADDRESS
            if ($smtp) { return $smtp }
            $u = $mail.Sender.GetExchangeUser()
            if ($u) { return $u.PrimarySmtpAddress }
            return $null
        }
        return $mail.SenderEmailAddress
    } catch { return $mail.SenderEmailAddress }
}

$script:smtpCache = @{}

function Get-RecipientSmtp($r) {
    $addrKey = $null
    try { $addrKey = $r.Address } catch {}
    if ($addrKey -and $script:smtpCache.ContainsKey($addrKey)) {
        return $script:smtpCache[$addrKey]
    }
    $smtp = Get-Prop $r $PR_SMTP_ADDRESS
    if (-not $smtp) {
        try {
            $u = $r.AddressEntry.GetExchangeUser()
            if ($u) { $smtp = $u.PrimarySmtpAddress }
        } catch {}
    }
    if (-not $smtp -and $addrKey -and $addrKey -match '@') { $smtp = $addrKey }
    if ($addrKey) { $script:smtpCache[$addrKey] = $smtp }
    return $smtp
}

# ---------- 連線 Outlook ----------
$ol    = New-Object -ComObject Outlook.Application
$ns    = $ol.GetNamespace('MAPI')
$inbox = $ns.GetDefaultFolder(6)
$me    = $ns.CurrentUser.AddressEntry.GetExchangeUser()
$mySmtp = if ($me) { $me.PrimarySmtpAddress } else { '' }
$inboxPath = $inbox.FolderPath

function Get-AllFolders($f) {
    $f
    foreach ($sub in $f.Folders) { Get-AllFolders $sub }
}

# DASL 日期範圍：因本機 Outlook Restrict 有時區與時分漂移，前後各放寬一天，再於迴圈內以 ReceivedTime 精確過濾
$fmt = 'yyyy-MM-dd HH:mm'
$filterStart = $Start.Date.AddDays(-1)
$filterEnd   = $End.Date.AddDays(1)
$filter = '@SQL="urn:schemas:httpmail:datereceived" >= ''{0}'' AND "urn:schemas:httpmail:datereceived" < ''{1}''' -f `
    $filterStart.ToString($fmt), $filterEnd.ToString($fmt)

# 既有匯出：entry_id 與 message_id -> 檔名（增量；信件搬移後 EntryID 會變，以 Message-ID 備援避免重複匯出）
$existingByEntryId = @{}
$existingByMsgId   = @{}
$usedNames         = @{}
Get-ChildItem $MsgDir -Filter *.md -ErrorAction SilentlyContinue | ForEach-Object {
    $fname = $_.Name
    $usedNames[$fname.ToLower()] = $true
    $eLine = Select-String -Path $_.FullName -Pattern '^entry_id:\s*(\S+)' -List
    if ($eLine) { $existingByEntryId[$eLine.Matches[0].Groups[1].Value] = $fname }
    $mLine = Select-String -Path $_.FullName -Pattern '^message_id:\s*"?([^"\r\n]+)"?' -List
    if ($mLine) {
        $mid = $mLine.Matches[0].Groups[1].Value.Trim()
        if ($mid) { $existingByMsgId[$mid] = $fname }
    }
}

$records     = New-Object System.Collections.Generic.List[object]
$skipped     = New-Object System.Collections.Generic.List[object]
$folderStats = [ordered]@{}
$written = 0; $kept = 0

foreach ($folder in (Get-AllFolders $inbox)) {
    $rel = $folder.FolderPath.Substring($inboxPath.Length).TrimStart('\')
    $rel = if ($rel) { 'Inbox/' + ($rel -replace '\\', '/') } else { 'Inbox' }
    $folderStats[$rel] = 0
    if ($folder.DefaultItemType -ne 0) { continue }   # 非郵件資料夾

    try {
        $items = $folder.Items.Restrict($filter)
    } catch {
        Write-Err "Restrict 失敗於 $rel：$($_.Exception.Message)"
        continue
    }

    foreach ($item in $items) {
        try {
            if ($item.Class -ne 43) {
                $skipped.Add([pscustomobject]@{
                    Folder = $rel; Class = $item.Class; MessageClass = $item.MessageClass
                    Subject = $item.Subject
                })
                continue
            }
            $m = $item
            $recv = [datetime]$m.ReceivedTime
            if ($recv -lt $Start -or $recv -ge $End) { continue }
            $folderStats[$rel]++

            # 寄件者
            $fromName = $m.SenderName
            $fromSmtp = Get-SenderSmtp $m

            # 收件人
            $to = @(); $cc = @(); $people = @()
            foreach ($r in $m.Recipients) {
                $smtp = Get-RecipientSmtp $r
                $p = [pscustomobject]@{ Name = $r.Name; Smtp = $smtp; Role = '' }
                switch ($r.Type) {
                    1 { $p.Role = 'to'; $to += $p }
                    2 { $p.Role = 'cc'; $cc += $p }
                    default { $p.Role = 'bcc' }
                }
                $people += $p
            }

            # 附件
            $html = ''
            try { if ($m.BodyFormat -eq 2) { $html = $m.HTMLBody } } catch {}
            $atts = @(); $inline = @()
            foreach ($a in $m.Attachments) {
                $cid    = Get-Prop $a $PR_ATTACH_CONTENT_ID
                $hidden = Get-Prop $a $PR_ATTACHMENT_HIDDEN
                $isInline = ($hidden -eq $true) -or ($cid -and $html -and $html.Contains("cid:$cid"))
                $name = $a.FileName
                if (-not $name) { $name = $a.DisplayName }
                $info = [pscustomobject]@{
                    Name = $name; Size = $a.Size
                    Embedded = ($a.Type -eq 5)
                }
                if ($isInline) { $inline += $info } else { $atts += $info }
            }

            # 標籤
            $tags = @()
            if ($atts.Count -gt 0) { $tags += 'has-attachment' }
            if ((Is-External $fromSmtp) -or ($people | Where-Object { Is-External $_.Smtp })) { $tags += 'external' }
            if ($fromSmtp -and $mySmtp -and $fromSmtp -ieq $mySmtp) { $tags += 'from-me' }
            if ($mySmtp -and ($to | Where-Object { $_.Smtp -ieq $mySmtp })) { $tags += 'to-me' }
            elseif ($mySmtp -and ($cc | Where-Object { $_.Smtp -ieq $mySmtp })) { $tags += 'cc-me' }
            if ($m.Importance -eq 2) { $tags += 'high-importance' }
            if ($m.FlagStatus -eq 2) { $tags += 'flagged' }
            if ($m.UnRead) { $tags += 'unread' }

            $categories = @()
            if ($m.Categories) { $categories = @($m.Categories -split '\s*[,;]\s*' | Where-Object { $_ }) }

            $importance = switch ($m.Importance) { 0 { 'low' } 2 { 'high' } default { 'normal' } }
            $msgId = Get-Prop $m $PR_INTERNET_MESSAGE_ID
            $entryId = $m.EntryID
            $sent = try { [datetime]$m.SentOn } catch { $null }

            # 檔名（entry_id 或 message_id 任一命中即視為已存在；若為搬移後重匯則更新回原檔名）
            $moved = $false
            if ($entryId -and $existingByEntryId.ContainsKey($entryId)) {
                $fileName = $existingByEntryId[$entryId]
            } elseif ($msgId -and $existingByMsgId.ContainsKey($msgId)) {
                $fileName = $existingByMsgId[$msgId]
                $moved = $true
            } else {
                $who = ($fromName -split '/')[0]
                $base = '{0:yyyy-MM-dd_HHmm}_{1}_{2}' -f $recv, (Safe-Name $who 30), (Safe-Name $m.Subject 70)
                $fileName = "$base.md"; $n = 2
                while ($usedNames.ContainsKey($fileName.ToLower())) { $fileName = "${base}_$n.md"; $n++ }
                $usedNames[$fileName.ToLower()] = $true
            }

            $rec = [pscustomobject]@{
                Received = $recv; Sent = $sent
                FromName = $fromName; FromSmtp = $fromSmtp
                To = $to; Cc = $cc
                Subject = $m.Subject; Thread = $m.ConversationTopic
                Folder = $rel; Categories = $categories; Importance = $importance
                Attachments = $atts; Inline = $inline; Tags = $tags
                EntryId = $entryId; MessageId = $msgId; File = $fileName
            }
            $records.Add($rec)

            $path = Join-Path $MsgDir $fileName
            if ((Test-Path $path) -and -not $Force -and -not $moved) { $kept++; continue }

            # ---------- 單封 .md ----------
            $sb = New-Object System.Text.StringBuilder
            $toStr = @($to | ForEach-Object { Format-Person $_.Name $_.Smtp })
            $ccStr = @($cc | ForEach-Object { Format-Person $_.Name $_.Smtp })
            [void]$sb.AppendLine('---')
            [void]$sb.AppendLine("received: $($recv.ToString('yyyy-MM-dd HH:mm:ss'))")
            [void]$sb.AppendLine("sent: $(if ($sent) { $sent.ToString('yyyy-MM-dd HH:mm:ss') })")
            [void]$sb.AppendLine("from: $(Q (Format-Person $fromName $fromSmtp))")
            [void]$sb.AppendLine("to: $(QList $toStr)")
            [void]$sb.AppendLine("cc: $(QList $ccStr)")
            [void]$sb.AppendLine("subject: $(Q $m.Subject)")
            [void]$sb.AppendLine("thread: $(Q $m.ConversationTopic)")
            [void]$sb.AppendLine("folder: $(Q $rel)")
            [void]$sb.AppendLine("categories: $(QList $categories)")
            [void]$sb.AppendLine("importance: $importance")
            [void]$sb.AppendLine("attachments: $(QList @($atts | ForEach-Object { $_.Name }))")
            [void]$sb.AppendLine("tags: [$($tags -join ', ')]")
            [void]$sb.AppendLine("entry_id: $entryId")
            [void]$sb.AppendLine("message_id: $(Q $msgId)")
            [void]$sb.AppendLine('---')
            [void]$sb.AppendLine()
            [void]$sb.AppendLine("# $(Esc-Md $m.Subject)")
            [void]$sb.AppendLine()
            [void]$sb.AppendLine("- **寄件者**：$(Esc-Md (Format-Person $fromName $fromSmtp))")
            [void]$sb.AppendLine("- **收到時間**：$($recv.ToString('yyyy-MM-dd HH:mm'))（寄出 $(if ($sent) { $sent.ToString('yyyy-MM-dd HH:mm') })）")
            [void]$sb.AppendLine("- **收件者**（$($to.Count)）：$(Esc-Md ($toStr -join '; '))")
            [void]$sb.AppendLine("- **副本**（$($cc.Count)）：$(Esc-Md ($ccStr -join '; '))")
            [void]$sb.AppendLine("- **資料夾**：$rel")
            if ($tags.Count) {
                $tagStr = ($tags | ForEach-Object { '`#' + $_ + '`' }) -join ' '
                [void]$sb.AppendLine("- **標籤**：$tagStr")
            }
            if ($categories.Count) { [void]$sb.AppendLine("- **類別**：$($categories -join ', ')") }
            [void]$sb.AppendLine()
            [void]$sb.AppendLine('## 附件')
            [void]$sb.AppendLine()
            if ($atts.Count -eq 0) { [void]$sb.AppendLine('（無）') }
            foreach ($a in $atts) {
                $kb = [math]::Ceiling($a.Size / 1024)
                $mark = if ($a.Embedded) { ' [信件附件]' } else { '' }
                [void]$sb.AppendLine("- 📎 ``$($a.Name)`` ($kb KB)$mark")
            }
            if ($inline.Count) { [void]$sb.AppendLine("- （另有 $($inline.Count) 個內嵌圖片，如簽名檔，未列出）") }
            [void]$sb.AppendLine()
            [void]$sb.AppendLine('## 正文')
            [void]$sb.AppendLine()
            $body = ($m.Body -replace "`r`n", "`n" -replace "`r", "`n").TrimEnd()
            [void]$sb.AppendLine('````text')
            [void]$sb.AppendLine($body)
            [void]$sb.AppendLine('````')
            [void]$sb.AppendLine()
            [void]$sb.AppendLine('## 回查原信')
            [void]$sb.AppendLine()
            [void]$sb.AppendLine('```powershell')
            [void]$sb.AppendLine("powershell -ExecutionPolicy Bypass -File tools\Open-OutlookMail.ps1 -EntryId $entryId")
            [void]$sb.AppendLine('```')
            if ($msgId) { [void]$sb.AppendLine(); [void]$sb.AppendLine("Message-ID：``$msgId``") }

            [IO.File]::WriteAllText($path, $sb.ToString(), $Utf8Bom)
            $written++
        } catch {
            $subj = try { $item.Subject } catch { '?' }
            Write-Err "處理失敗 [$rel] $subj：$($_.Exception.Message)"
        }
    }
}

$records = @($records | Sort-Object Received)

# ---------- INDEX.md ----------
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 收件索引 $label")
[void]$sb.AppendLine()
[void]$sb.AppendLine("- 範圍：收到時間 $($Start.ToString('yyyy-MM-dd HH:mm')) ～ $($End.ToString('yyyy-MM-dd HH:mm'))（不含），收件匣＋子資料夾")
[void]$sb.AppendLine("- 郵件數：$($records.Count)　｜　略過非郵件項目：$($skipped.Count)　｜　有附件：$(@($records | Where-Object { $_.Attachments.Count }).Count)")
[void]$sb.AppendLine("- 匯出時間：$((Get-Date).ToString('yyyy-MM-dd HH:mm'))　｜　另見 [PEOPLE.md](PEOPLE.md)、[THREADS.md](THREADS.md)、[index.csv](index.csv)")
[void]$sb.AppendLine()
[void]$sb.AppendLine('| # | 收到 | 寄件者 | 主旨 | 📎 | 標籤 | 資料夾 |')
[void]$sb.AppendLine('|---|---|---|---|---|---|---|')
$i = 0
foreach ($r in $records) {
    $i++
    $att = if ($r.Attachments.Count) { $r.Attachments.Count } else { '' }
    $link = "[$(Esc-Md $r.Subject)](msgs/$([uri]::EscapeDataString($r.File)))"
    [void]$sb.AppendLine("| $i | $($r.Received.ToString('HH:mm')) | $(Esc-Md $r.FromName) | $link | $att | $($r.Tags -join ' ') | $($r.Folder) |")
}
[void]$sb.AppendLine()
[void]$sb.AppendLine('## 各資料夾筆數')
[void]$sb.AppendLine()
foreach ($k in $folderStats.Keys) { if ($folderStats[$k]) { [void]$sb.AppendLine("- $k：$($folderStats[$k])") } }
if ($skipped.Count) {
    [void]$sb.AppendLine()
    [void]$sb.AppendLine('## 略過的非郵件項目（會議邀請、回條等）')
    [void]$sb.AppendLine()
    foreach ($s in $skipped) { [void]$sb.AppendLine("- [$($s.MessageClass)] $(Esc-Md $s.Subject)（$($s.Folder)）") }
}
[IO.File]::WriteAllText((Join-Path $OutDir 'INDEX.md'), $sb.ToString(), $Utf8NoBom)

# ---------- PEOPLE.md ----------
$ppl = @{}
function Add-Person($name, $smtp, $role, $rec) {
    $key = if ($smtp) { $smtp.ToLower() } else { $name }
    if (-not $key) { return }
    if (-not $ppl.ContainsKey($key)) {
        $ppl[$key] = [pscustomobject]@{ Name = $name; Smtp = $smtp; From = 0; To = 0; Cc = 0; Mails = New-Object System.Collections.Generic.List[object] }
    }
    $p = $ppl[$key]
    switch ($role) { 'from' { $p.From++ } 'to' { $p.To++ } 'cc' { $p.Cc++ } }
    if ($role -eq 'from') { $p.Mails.Add($rec) }
}
foreach ($r in $records) {
    Add-Person $r.FromName $r.FromSmtp 'from' $r
    foreach ($p in $r.To) { Add-Person $p.Name $p.Smtp 'to' $r }
    foreach ($p in $r.Cc) { Add-Person $p.Name $p.Smtp 'cc' $r }
}
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 人員索引 $label")
[void]$sb.AppendLine()
[void]$sb.AppendLine('依寄件數、出現次數排序。寄件者下方列出其寄出的信。')
[void]$sb.AppendLine()
[void]$sb.AppendLine('| 人員 | Email | 寄件 | 收件者 | 副本 | 外部 |')
[void]$sb.AppendLine('|---|---|---|---|---|---|')
$sorted = $ppl.Values | Sort-Object @{ e = { $_.From }; Descending = $true }, @{ e = { $_.To + $_.Cc }; Descending = $true }
foreach ($p in $sorted) {
    $ext = if (Is-External $p.Smtp) { '✓' } else { '' }
    [void]$sb.AppendLine("| $(Esc-Md $p.Name) | $($p.Smtp) | $($p.From) | $($p.To) | $($p.Cc) | $ext |")
}
[void]$sb.AppendLine()
[void]$sb.AppendLine('## 寄件者 → 信件')
foreach ($p in ($sorted | Where-Object { $_.From -gt 0 })) {
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("### $(Esc-Md $p.Name)")
    foreach ($r in ($p.Mails | Sort-Object Received)) {
        [void]$sb.AppendLine("- $($r.Received.ToString('HH:mm')) [$(Esc-Md $r.Subject)](msgs/$([uri]::EscapeDataString($r.File)))")
    }
}
[IO.File]::WriteAllText((Join-Path $OutDir 'PEOPLE.md'), $sb.ToString(), $Utf8NoBom)

# ---------- THREADS.md ----------
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 討論串 $label")
[void]$sb.AppendLine()
$groups = $records | Group-Object Thread | Sort-Object Count -Descending
[void]$sb.AppendLine("共 $(@($groups).Count) 串。")
foreach ($g in $groups) {
    $senders = ($g.Group | ForEach-Object { ($_.FromName -split '/')[0] } | Select-Object -Unique) -join '、'
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("## $(Esc-Md $g.Name)（$($g.Count)）")
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("參與寄件：$senders")
    [void]$sb.AppendLine()
    foreach ($r in ($g.Group | Sort-Object Received)) {
        $att = if ($r.Attachments.Count) { ' 📎' } else { '' }
        [void]$sb.AppendLine("- $($r.Received.ToString('HH:mm')) $(Esc-Md $r.FromName) — [$(Esc-Md $r.Subject)](msgs/$([uri]::EscapeDataString($r.File)))$att")
    }
}
[IO.File]::WriteAllText((Join-Path $OutDir 'THREADS.md'), $sb.ToString(), $Utf8NoBom)

# ---------- index.csv（含 BOM，Excel 可直接開） ----------
$rows = foreach ($r in $records) {
    [pscustomobject]@{
        received    = $r.Received.ToString('yyyy-MM-dd HH:mm:ss')
        sent        = if ($r.Sent) { $r.Sent.ToString('yyyy-MM-dd HH:mm:ss') } else { '' }
        from_name   = $r.FromName
        from_smtp   = $r.FromSmtp
        to          = (@($r.To | ForEach-Object { Format-Person $_.Name $_.Smtp }) -join '; ')
        cc          = (@($r.Cc | ForEach-Object { Format-Person $_.Name $_.Smtp }) -join '; ')
        subject     = $r.Subject
        thread      = $r.Thread
        folder      = $r.Folder
        attachments = (@($r.Attachments | ForEach-Object { $_.Name }) -join '; ')
        tags        = ($r.Tags -join ' ')
        categories  = ($r.Categories -join '; ')
        file        = "msgs/$($r.File)"
        entry_id    = $r.EntryId
        message_id  = $r.MessageId
    }
}
$csv = if ($rows) { ($rows | ConvertTo-Csv -NoTypeInformation) -join "`r`n" } else { '' }
[IO.File]::WriteAllText((Join-Path $OutDir 'index.csv'), $csv, $Utf8Bom)

# ---------- 統計 ----------
Write-Host ''
Write-Host "輸出：$OutDir"
Write-Host "郵件 $($records.Count) 封（新寫入 $written，已存在保留 $kept），略過非郵件 $($skipped.Count) 筆"
foreach ($k in $folderStats.Keys) { if ($folderStats[$k]) { Write-Host ("  {0}: {1}" -f $k, $folderStats[$k]) } }
if (Test-Path $ErrLog) { Write-Host "有錯誤，見 $ErrLog" -ForegroundColor Yellow }
