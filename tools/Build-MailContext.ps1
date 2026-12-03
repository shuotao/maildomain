<#
.SYNOPSIS
  將匯出的 Outlook 信件轉為輕量化 Context（context.json、context.md、daily-auto-stub.json）
  與單次 Outlook 審計快照（audit-snapshot.json：寄件備份、刪除的郵件、行事曆），
  讓 AI 盤點時不必逐封讀取龐大原信與 160KB+ 狀態檔，大幅節省資源並避免漏查。
.EXAMPLE
  powershell.exe -ExecutionPolicy Bypass -File tools\Build-MailContext.ps1 -Date 2026-11-30 -IncludeOutlookAudit
#>
param(
    [datetime]$Date = (Get-Date).Date.AddDays(-1),
    [datetime]$Since,
    [switch]$IncludeOutlookAudit,
    [int]$AuditDaysBack = 2,
    [int]$CalendarDaysAhead = 14,
    [int]$ToMeBodyMaxChars = 700,
    [int]$CcMeBodyMaxChars = 180
)

$ErrorActionPreference = 'Stop'
$root      = Split-Path $PSScriptRoot -Parent
$day       = $Date.ToString('yyyy-MM-dd')
$outDir    = Join-Path $root "mail\$day"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$Utf8Bom   = New-Object System.Text.UTF8Encoding($true)

if (-not $Since) {
    $repDir = Join-Path $root 'reports'
    $prev = Get-ChildItem $repDir -Filter '*.html' -ErrorAction SilentlyContinue |
            Where-Object { $_.BaseName -match '^\d{4}-\d{2}-\d{2}$' -and $_.BaseName -lt $day } |
            Sort-Object BaseName -Descending | Select-Object -First 1
    $Since = if ($prev) { ([datetime]$prev.BaseName).AddDays(1) } else { $Date }
}
$sinceDay  = $Since.ToString('yyyy-MM-dd')
$rangeDays = @(for ($d = $Since.Date; $d -le $Date.Date; $d = $d.AddDays(1)) { $d.ToString('yyyy-MM-dd') })

if (-not (Test-Path $outDir)) {
    throw "找不到目標匯出資料夾：$outDir，請先執行 tools\Export-OutlookMail.ps1 -Start $day"
}

# ---------- 字串與 Frontmatter 工具 ----------
function Unquote-Yaml([string]$s) {
    if ($null -eq $s) { return '' }
    ($s -replace '\\"', '"' -replace '\\\\', '\')
}

function Get-QuotedList([string]$s) {
    $out = @()
    if (-not $s) { return $out }
    foreach ($mt in [regex]::Matches($s, '"((?:[^"\\]|\\.)*)"')) {
        $out += (Unquote-Yaml $mt.Groups[1].Value)
    }
    $out
}

function Get-Scalar([string]$s) {
    if ($null -eq $s) { return '' }
    $s = $s.Trim()
    if ($s -match '^"(.*)"$') { return (Unquote-Yaml $Matches[1]) }
    $s
}

function Short-Person([string]$raw) {
    if (-not $raw) { return '' }
    $name = $raw
    if ($raw -match '^(.*?)\s*<([^>]+)>$') { $name = $Matches[1].Trim() }
    $parts = $name -split '/'
    if ($parts.Count -ge 3) { return ($parts[0..1] -join '/') }
    $name
}

$QuoteRx = New-Object regex(
    '^\s*(From:|寄件者[:：]|發件人[:：]|发件人[:：]|-{3,}\s*Original Message|-{3,}\s*原始郵件|_{10,}|On .+ wrote:|Sent from my )',
    'Multiline'
)
$DisclaimerRx = New-Object regex(
    '(?is)(CONFIDENTIALITY NOTICE|This e-mail and any attachment|本電子郵件及任何附件|免責聲明|此郵件及其附件僅供指定收件人).*$'
)

function Clean-Snippet([string]$body, [int]$maxChars) {
    if (-not $body) { return '' }
    $t = ($body -replace "`r`n", "`n" -replace "`r", "`n")
    $mt = $QuoteRx.Match($t)
    if ($mt.Success) { $t = $t.Substring(0, $mt.Index) }
    $t = $DisclaimerRx.Replace($t, '')
    # 移除引用行與多餘空白
    $lines = @($t -split "`n" | Where-Object { $_ -notmatch '^\s*>' } | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    $t = ($lines -join ' ') -replace '\s{2,}', ' '
    $t = $t.Trim()
    if ($t.Length -gt $maxChars) {
        return ($t.Substring(0, $maxChars).TrimEnd() + '…')
    }
    $t
}

# ---------- 讀取 threads.json 與 status.json ----------
$thrFile  = Join-Path $root 'knowledge\threads.json'
$statFile = Join-Path $root 'knowledge\status.json'
$threads  = if (Test-Path $thrFile)  { Get-Content $thrFile -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
$status   = if (Test-Path $statFile) { Get-Content $statFile -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }

$topicList = @()
if ($threads -and $threads.topics) {
    $topicList = @($threads.topics.PSObject.Properties | ForEach-Object { [pscustomobject]@{ Id = $_.Name; T = $_.Value } })
}

function Match-Topic([string]$subject) {
    foreach ($t in $topicList) {
        foreach ($p in @($t.T.match)) {
            if ($p -and $subject.IndexOf($p, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $t.Id }
        }
    }
    return $null
}

function Get-StatusObj([string]$key) {
    if (-not $status -or -not $status.items) { return $null }
    $p = $status.items.PSObject.Properties[$key]
    if ($p) { return $p.Value }
    return $null
}

# ---------- 自動分類樣板信（零 AI Token） ----------
function Try-AutoClassify($m) {
    $fromLow = ($m.FromRaw).ToLower()
    $subj    = $m.Subject

    # 1. postmaster 郵件閘道
    if ($fromLow -match 'postmaster' -or $subj -match 'Blocked\s*/\s*Passed\s*Mail\s*List') {
        $span = ''
        if ($subj -match '(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}~\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2})') {
            $span = $Matches[1] + ' '
        } elseif ($subj -match '(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}~\d{2}:\d{2}:\d{2})') {
            $span = $Matches[1] + ' '
        }
        return [ordered]@{
            type     = '系統通知'
            systems  = @()
            priority = 'low'
            summary  = "${span}郵件閘道攔截／放行清單。"
            action   = ''
        }
    }

    # 2. 104 自動配對人選
    if ($fromLow -match '104' -and $subj -match '104自訂配對人選|配對人選') {
        return [ordered]@{
            type     = '招募'
            systems  = @()
            priority = 'low'
            summary  = "104 系統自動配對人選通知（$subj）。"
            action   = ''
            topic    = 'recruit'
        }
    }

    # 3. 系統自動摘要 / 行銷通知
    if ($fromLow -match 'noreply|no-reply|graitec|google cloud|autodesk forma|newsletter' -or $subj -match '每小時摘要|Webinar|Newsletter|每日摘要') {
        return [ordered]@{
            type     = '系統通知'
            systems  = @()
            priority = 'low'
            summary  = "自動通知／行銷信：$subj。"
            action   = ''
        }
    }

    return $null
}

# ---------- 解析範圍內所有信件 ----------
$toMeNeedAi = New-Object System.Collections.Generic.List[object]
$toMeAuto   = New-Object System.Collections.Generic.List[object]
$ccMeList   = New-Object System.Collections.Generic.List[object]
$otherList  = New-Object System.Collections.Generic.List[object]
$prjaNoDelegate = New-Object System.Collections.Generic.List[object]
$autoStub   = [ordered]@{}

$totalCount = 0
foreach ($rd in $rangeDays) {
    $msgDir = Join-Path $root "mail\$rd\msgs"
    if (-not (Test-Path $msgDir)) { continue }

    $files = Get-ChildItem $msgDir -Filter '*.md' | Sort-Object Name
    foreach ($f in $files) {
        $totalCount++
        $text = [IO.File]::ReadAllText($f.FullName, $Utf8NoBom)
        $fmMatch = [regex]::Match($text, '(?s)^---\r?\n(.*?)\r?\n---')
        if (-not $fmMatch.Success) { continue }
        $fm = @{}
        foreach ($l in ($fmMatch.Groups[1].Value -split "\r?\n")) {
            if ($l -match '^([a-z_]+):\s?(.*)$') { $fm[$Matches[1]] = $Matches[2].TrimEnd("`r") }
        }

        $bodyMatch = [regex]::Match($text, '(?s)````text\r?\n(.*?)\r?\n````')
        $body = if ($bodyMatch.Success) { $bodyMatch.Groups[1].Value } else { '' }

        $fromRaw  = (@(Get-QuotedList $fm['from']) + '')[0]
        $toList   = @(Get-QuotedList $fm['to'])
        $ccList   = @(Get-QuotedList $fm['cc'])
        $subject  = Get-Scalar $fm['subject']
        $folder   = Get-Scalar $fm['folder']
        $atts     = @(Get-QuotedList $fm['attachments'])
        $projects = @(Get-QuotedList $fm['projects'])
        $tags     = @(($fm['tags'] -replace '[\[\]]', '') -split ',\s*' | Where-Object { $_ })
        $received = $fm['received']
        $key      = "$rd/$($f.Name)"
        $topic    = Match-Topic $subject
        $stObj    = Get-StatusObj $key
        $needRead = ($stObj -and $stObj.s -eq 'read')

        $isToMe = ($tags -contains 'to-me')
        $isCcMe = ($tags -contains 'cc-me')

        # 檢查 PRJA 是否漏掉 Delegate
        if ($projects -contains 'Project A') {
            $allPeopleStr = (@($fromRaw) + $toList + $ccList) -join ' '
            if ($allPeopleStr -notmatch 'delegate@example\.com') {
                $prjaNoDelegate.Add([ordered]@{
                    day      = $rd
                    received = $received
                    file     = $f.Name
                    layer    = if ($isToMe) { 'to-me' } elseif ($isCcMe) { 'cc-me' } else { 'other' }
                    from     = Short-Person $fromRaw
                    subject  = $subject
                    atts     = $atts
                    forwarded_in_sent = $false
                })
            }
        }

        $mailMeta = [pscustomobject]@{
            Day      = $rd
            File     = $f.Name
            Received = $received
            FromRaw  = $fromRaw
            Subject  = $subject
            Projects = $projects
            Tags     = $tags
        }

        if ($isToMe) {
            $auto = Try-AutoClassify $mailMeta
            if ($auto) {
                $toMeAuto.Add([ordered]@{
                    day      = $rd
                    received = $received
                    file     = $f.Name
                    from     = Short-Person $fromRaw
                    subject  = $subject
                    projects = $projects
                    auto     = $auto
                })
                $autoStub[$f.Name] = $auto
            } else {
                $keyRecips = @($toList | ForEach-Object { Short-Person $_ } | Select-Object -First 6)
                $toMeNeedAi.Add([ordered]@{
                    day            = $rd
                    received       = $received
                    file           = $f.Name
                    from           = Short-Person $fromRaw
                    from_raw       = $fromRaw
                    to_count       = $toList.Count
                    cc_count       = $ccList.Count
                    key_recipients = $keyRecips
                    subject        = $subject
                    folder         = $folder
                    projects       = $projects
                    attachments    = $atts
                    tags           = $tags
                    matched_topic  = $topic
                    snippet        = Clean-Snippet $body $ToMeBodyMaxChars
                })
            }
        } elseif ($isCcMe) {
            $ccMax = if ($needRead) { $ToMeBodyMaxChars } else { $CcMeBodyMaxChars }
            $ccMeList.Add([ordered]@{
                day           = $rd
                received      = $received
                file          = $f.Name
                from          = Short-Person $fromRaw
                subject       = $subject
                projects      = $projects
                attachments   = $atts
                matched_topic = $topic
                flag_read     = $needRead
                snippet       = Clean-Snippet $body $ccMax
            })
        } else {
            $otherList.Add([ordered]@{
                day           = $rd
                received      = $received
                file          = $f.Name
                from          = Short-Person $fromRaw
                subject       = $subject
                projects      = $projects
                attachments   = $atts
                matched_topic = $topic
                snippet       = Clean-Snippet $body $CcMeBodyMaxChars
            })
        }
    }
}

# ---------- 壓縮活躍 Threads 與待細讀項目 ----------
$activeTopics = New-Object System.Collections.Generic.List[object]
foreach ($t in $topicList) {
    $openFollows = New-Object System.Collections.Generic.List[object]
    foreach ($fl in @($t.T.follow)) {
        $fKey = "topic/$($t.Id)/$($fl.id)"
        $st = Get-StatusObj $fKey
        if ($st -and ($st.s -eq 'done' -or $st.s -eq 'skip')) { continue }
        $openFollows.Add([ordered]@{
            id     = $fl.id
            text   = $fl.text
            status = if ($st) { [string]$st.s } else { '' }
            note   = if ($st) { [string]$st.n } else { '' }
        })
    }
    if ($openFollows.Count -gt 0) {
        $activeTopics.Add([ordered]@{
            id           = $t.Id
            title        = $t.T.title
            project      = $t.T.project
            open_follows = $openFollows
        })
    }
}

$pendingReads = New-Object System.Collections.Generic.List[object]
if ($status -and $status.items) {
    foreach ($p in $status.items.PSObject.Properties) {
        if ($p.Value.s -eq 'read') {
            $pendingReads.Add([ordered]@{
                key  = $p.Name
                note = [string]$p.Value.n
            })
        }
    }
}

# ---------- 單次 Outlook 審計快照（寄件備份 / 刪除郵件 / 行事曆） ----------
$auditObj = $null
if ($IncludeOutlookAudit) {
    $auditStart = $Since.Date.AddDays(-$AuditDaysBack)
    $auditEnd   = (Get-Date).Date.AddDays(1)
    $calStart   = $Since.Date
    $calEnd     = $Date.Date.AddDays($CalendarDaysAhead)

    $sentItems    = New-Object System.Collections.Generic.List[object]
    $deletedItems = New-Object System.Collections.Generic.List[object]
    $calEvents    = New-Object System.Collections.Generic.List[object]
    $auditErrors  = New-Object System.Collections.Generic.List[string]

    try {
        $ol = New-Object -ComObject Outlook.Application
        $ns = $ol.GetNamespace('MAPI')

        # 1. 寄件備份 (olFolderSentMail = 5)，DASL 前後放寬 1 天
        try {
            $fSent = $ns.GetDefaultFolder(5)
            $fmt = 'yyyy-MM-dd HH:mm'
            $daslSent = '@SQL="urn:schemas:httpmail:date" >= ''{0}'' AND "urn:schemas:httpmail:date" < ''{1}''' -f `
                $auditStart.AddDays(-1).ToUniversalTime().ToString($fmt), $auditEnd.AddDays(1).ToUniversalTime().ToString($fmt)
            $items = $fSent.Items.Restrict($daslSent)
            foreach ($it in $items) {
                if ($it.Class -ne 43) { continue }
                $dt = try { [datetime]$it.SentOn } catch { continue }
                if ($dt -lt $auditStart -or $dt -ge $auditEnd) { continue }
                $toNames = @($it.Recipients | Where-Object { $_.Type -eq 1 } | ForEach-Object { $_.Name }) -join '; '
                $ccNames = @($it.Recipients | Where-Object { $_.Type -eq 2 } | ForEach-Object { $_.Name }) -join '; '
                $sentItems.Add([ordered]@{
                    sent    = $dt.ToString('yyyy-MM-dd HH:mm')
                    to      = $toNames
                    cc      = $ccNames
                    subject = [string]$it.Subject
                    snippet = Clean-Snippet ([string]$it.Body) 250
                })
            }
        } catch {
            $auditErrors.Add("寄件備份讀取失敗：$($_.Exception.Message)")
        }

        # 2. 刪除的郵件 (olFolderDeletedItems = 3)，DASL 前後放寬 1 天
        try {
            $fDel = $ns.GetDefaultFolder(3)
            $fmt = 'yyyy-MM-dd HH:mm'
            $daslDel = '@SQL="urn:schemas:httpmail:datereceived" >= ''{0}'' AND "urn:schemas:httpmail:datereceived" < ''{1}''' -f `
                $auditStart.AddDays(-1).ToUniversalTime().ToString($fmt), $auditEnd.AddDays(1).ToUniversalTime().ToString($fmt)
            $items = $fDel.Items.Restrict($daslDel)
            foreach ($it in $items) {
                if ($it.Class -ne 43) { continue }
                $dt = try { [datetime]$it.ReceivedTime } catch { continue }
                if ($dt -lt $auditStart -or $dt -ge $auditEnd) { continue }
                $deletedItems.Add([ordered]@{
                    received = $dt.ToString('yyyy-MM-dd HH:mm')
                    from     = Short-Person ([string]$it.SenderName)
                    subject  = [string]$it.Subject
                    snippet  = Clean-Snippet ([string]$it.Body) 250
                })
            }
        } catch {
            $auditErrors.Add("刪除的郵件讀取失敗：$($_.Exception.Message)")
        }

        # 3. 行事曆 (olFolderCalendar = 9) — 防卡死規範：IncludeRecurrences + Sort("[Start]") 必在 Restrict 之前
        try {
            $fCal = $ns.GetDefaultFolder(9)
            $cItems = $fCal.Items
            $cItems.IncludeRecurrences = $true
            $cItems.Sort('[Start]')
            $cFilter = "[Start] >= '{0}' AND [Start] <= '{1}'" -f $calStart.ToString('g'), $calEnd.ToString('g')
            $restricted = $cItems.Restrict($cFilter)
            $respMap = @{ 0 = 'none'; 1 = 'organized'; 2 = 'tentative'; 3 = 'accepted'; 4 = 'declined'; 5 = 'not-responded' }
            foreach ($ev in $restricted) {
                if ($ev.Class -ne 26) { continue }
                $st = try { [datetime]$ev.Start } catch { continue }
                $en = try { [datetime]$ev.End } catch { $st }
                if ($st -lt $calStart -or $st -gt $calEnd) { continue }
                $rs = $respMap[[int]$ev.ResponseStatus]
                if (-not $rs) { $rs = [string]$ev.ResponseStatus }
                $calEvents.Add([ordered]@{
                    start     = $st.ToString('yyyy-MM-dd HH:mm')
                    end       = $en.ToString('yyyy-MM-dd HH:mm')
                    subject   = [string]$ev.Subject
                    organizer = Short-Person ([string]$ev.Organizer)
                    location  = [string]$ev.Location
                    response  = $rs
                })
            }
        } catch {
            $auditErrors.Add("行事曆讀取失敗：$($_.Exception.Message)")
        }
    } catch {
        $auditErrors.Add("Outlook COM 連線失敗：$($_.Exception.Message)")
    }

    # 交叉比對 PRJA 未含 Delegate 是否已在寄件備份轉寄給 Delegate
    foreach ($item in $prjaNoDelegate) {
        $normSubj = ($item.subject -replace '^(RE|FW|FWD|回覆|轉寄)\s*[:：]\s*', '').Trim()
        foreach ($s in $sentItems) {
            if (($s.to -match 'Delegate|協作同仁|delegate' -or $s.cc -match 'Delegate|協作同仁|delegate') -and $s.subject.IndexOf($normSubj, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                $item.forwarded_in_sent = $true
                break
            }
        }
    }

    $auditObj = [ordered]@{
        generated_at  = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        audit_window  = "$($auditStart.ToString('yyyy-MM-dd')) ~ $($auditEnd.AddDays(-1).ToString('yyyy-MM-dd'))"
        cal_window    = "$($calStart.ToString('yyyy-MM-dd')) ~ $($calEnd.ToString('yyyy-MM-dd'))"
        sent_count    = $sentItems.Count
        deleted_count = $deletedItems.Count
        cal_count     = $calEvents.Count
        errors        = $auditErrors
        sent          = @($sentItems | Sort-Object { $_.sent })
        deleted       = @($deletedItems | Sort-Object { $_.received })
        calendar      = @($calEvents | Sort-Object { $_.start })
    }

    $auditPath = Join-Path $outDir 'audit-snapshot.json'
    [IO.File]::WriteAllText($auditPath, ($auditObj | ConvertTo-Json -Depth 6), $Utf8NoBom)
}

# ---------- 寫出 context.json 與 daily-auto-stub.json ----------
$ctxObj = [ordered]@{
    generated_at         = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    date                 = $day
    since                = $sinceDay
    days                 = $rangeDays
    counts               = [ordered]@{
        total            = $totalCount
        to_me_need_ai    = $toMeNeedAi.Count
        to_me_auto       = $toMeAuto.Count
        cc_me            = $ccMeList.Count
        other            = $otherList.Count
        prja_no_delegate     = @($prjaNoDelegate | Where-Object { -not $_.forwarded_in_sent }).Count
    }
    to_me_need_ai        = $toMeNeedAi
    to_me_auto           = $toMeAuto
    cc_me                = $ccMeList
    other                = $otherList
    prja_missing_delegate    = $prjaNoDelegate
    pending_read_requests = $pendingReads
    active_topics        = $activeTopics
}

$ctxJsonPath = Join-Path $outDir 'context.json'
[IO.File]::WriteAllText($ctxJsonPath, ($ctxObj | ConvertTo-Json -Depth 7), $Utf8NoBom)

$stubPath = Join-Path $outDir 'daily-auto-stub.json'
[IO.File]::WriteAllText($stubPath, ($autoStub | ConvertTo-Json -Depth 5), $Utf8NoBom)

# ---------- 寫出精簡 context.md（UTF-8 with BOM） ----------
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 輕量化盤點 Context：$sinceDay ～ $day")
[void]$sb.AppendLine()
[void]$sb.AppendLine("- 產出時間：$((Get-Date).ToString('yyyy-MM-dd HH:mm'))")
[void]$sb.AppendLine("- 總信件：**$totalCount** 封｜需 AI 判讀（To-me）：**$($toMeNeedAi.Count)**｜自動歸檔樣板：**$($toMeAuto.Count)**｜CC-me：**$($ccMeList.Count)**｜其他：**$($otherList.Count)**")
if ($auditObj) {
    [void]$sb.AppendLine('- 審計快照：寄件備份 **' + $auditObj.sent_count + '** 封｜刪除的郵件 **' + $auditObj.deleted_count + '** 封｜行事曆 **' + $auditObj.cal_count + '** 筆（詳見 `audit-snapshot.json`）')
}
[void]$sb.AppendLine()

[void]$sb.AppendLine("## 1. 需 AI 判讀的 To-me 信件（$($toMeNeedAi.Count) 封）")
[void]$sb.AppendLine()
if ($toMeNeedAi.Count -eq 0) {
    [void]$sb.AppendLine("（無）")
} else {
    $idx = 0
    foreach ($m in $toMeNeedAi) {
        $idx++
        $proj = ($m.projects -join ', ')
        $attStr = if ($m.attachments.Count) { "｜📎 $($m.attachments -join '; ')" } else { '' }
        $topStr = if ($m.matched_topic) { '｜topic:`' + $m.matched_topic + '`' } else { '' }
        [void]$sb.AppendLine("### [$idx] $($m.received.Substring(5,11))｜$($m.from)｜$($m.subject)")
        [void]$sb.AppendLine("- 檔名：``$($m.file)``｜專案：$proj｜To:$($m.to_count) CC:$($m.cc_count)$attStr$topStr")
        [void]$sb.AppendLine("- 摘要：$($m.snippet)")
        [void]$sb.AppendLine()
    }
}

[void]$sb.AppendLine("## 2. 已自動歸檔的樣板信（$($toMeAuto.Count) 封，已寫入 daily-auto-stub.json）")
[void]$sb.AppendLine()
foreach ($a in $toMeAuto) {
    [void]$sb.AppendLine("- $($a.received.Substring(5,11))｜$($a.from)｜$($a.subject) → $($a.auto.summary)")
}
[void]$sb.AppendLine()

[void]$sb.AppendLine("## 3. CC-me 信件（$($ccMeList.Count) 封，第二層）")
[void]$sb.AppendLine()
foreach ($c in $ccMeList) {
    $flag = if ($c.flag_read) { ' **[請細讀]**' } else { '' }
    $proj = ($c.projects -join ',')
    [void]$sb.AppendLine("- $($c.received.Substring(5,11))｜[$proj] $($c.from) — $($c.subject)$flag（$($c.snippet)）")
}
[void]$sb.AppendLine()

if ($otherList.Count -gt 0) {
    [void]$sb.AppendLine("## 4. 其他信件（$($otherList.Count) 封，第三層）")
    [void]$sb.AppendLine()
    foreach ($o in $otherList) {
        [void]$sb.AppendLine("- $($o.received.Substring(5,11))｜[$($o.projects -join ',')] $($o.from) — $($o.subject)（$($o.snippet)）")
    }
    [void]$sb.AppendLine()
}

$missingNotFwd = @($prjaNoDelegate | Where-Object { -not $_.forwarded_in_sent })
[void]$sb.AppendLine("## 5. PRJA 未含 Delegate 檢查（$($missingNotFwd.Count) 封待確認）")
[void]$sb.AppendLine()
if ($missingNotFwd.Count -eq 0) {
    [void]$sb.AppendLine("（全部 PRJA 信件均已涵蓋 Delegate 或已轉寄）")
} else {
    foreach ($x in $missingNotFwd) {
        [void]$sb.AppendLine("- [$($x.layer)] $($x.received.Substring(5,11))｜$($x.from) — $($x.subject)")
    }
}
[void]$sb.AppendLine()

if ($auditObj) {
    [void]$sb.AppendLine("## 6. Outlook 審計快照摘要（$($auditObj.audit_window)）")
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("### 寄件備份（$($auditObj.sent_count)）")
    foreach ($s in $auditObj.sent) {
        [void]$sb.AppendLine("- $($s.sent.Substring(5,11)) → $($s.to)｜$($s.subject)｜$($s.snippet)")
    }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("### 刪除的郵件（$($auditObj.deleted_count)）")
    foreach ($d in $auditObj.deleted) {
        [void]$sb.AppendLine("- $($d.received.Substring(5,11))｜$($d.from)｜$($d.subject)｜$($d.snippet)")
    }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("### 近期行事曆（$($auditObj.cal_count)，$($auditObj.cal_window)）")
    foreach ($e in $auditObj.calendar) {
        [void]$sb.AppendLine("- $($e.start.Substring(5,11))～$($e.end.Substring(11,5))｜$($e.subject)（$($e.organizer)｜$($e.response)）")
    }
    [void]$sb.AppendLine()
}

$ctxMdPath = Join-Path $outDir 'context.md'
[IO.File]::WriteAllText($ctxMdPath, $sb.ToString(), $Utf8Bom)

Write-Host "已產出輕量化 Context："
Write-Host "  $ctxMdPath"
Write-Host "  $ctxJsonPath"
Write-Host "  $stubPath"
if ($auditObj) { Write-Host "  $(Join-Path $outDir 'audit-snapshot.json')" }
Write-Host "統計：總計 $totalCount 封｜To-me 需 AI 判讀 $($toMeNeedAi.Count) 封｜自動樣板 $($toMeAuto.Count) 封｜CC-me $($ccMeList.Count) 封｜其他 $($otherList.Count) 封"
