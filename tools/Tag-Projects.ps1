<#
.SYNOPSIS
  依 tools\projects.json 替已匯出的信件 .md 標上專案，並產出專案 × 人員關係表。
  不需連 Outlook；讀取 mail\<日期>\msgs\*.md。改了 projects.json 後重跑即可。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Tag-Projects.ps1
#>
param(
    [string]$MailRoot,
    [string]$Config
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $MailRoot) { $MailRoot = Join-Path $root 'mail' }
if (-not $Config)   { $Config   = Join-Path $PSScriptRoot 'projects.json' }

$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$Utf8Bom   = New-Object System.Text.UTF8Encoding($true)
$InternalDomainPattern = 'example'   # 改成你公司的信箱網域關鍵字
$UnclassifiedName = '_未分類'

$cfg = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json

# ---------- 小工具 ----------
function Esc-Md([string]$s) {
    if ($null -eq $s) { return '' }
    ($s -replace '\|', '\|' -replace "`r?`n", ' ')
}

function Q([string]$s) {
    '"' + ($s -replace '\\', '\\' -replace '"', '\"') + '"'
}

function Unquote([string]$s) {
    ($s -replace '\\"', '"' -replace '\\\\', '\')
}

function Get-QuotedList([string]$s) {
    $out = @()
    foreach ($mt in [regex]::Matches($s, '"((?:[^"\\]|\\.)*)"')) { $out += (Unquote $mt.Groups[1].Value) }
    $out
}

function New-KeywordRegex([string]$kw) {
    $p = [regex]::Escape($kw)
    if ($kw -match '^[A-Za-z0-9]') { $p = '(?<![A-Za-z0-9])' + $p }
    if ($kw -match '[A-Za-z0-9]$') { $p = $p + '(?![A-Za-z0-9])' }
    New-Object regex($p, 'IgnoreCase')
}

function Test-Any($regexes, [string]$text) {
    if (-not $text) { return $false }
    foreach ($rx in $regexes) { if ($rx.IsMatch($text)) { return $true } }
    $false
}

function Split-Person([string]$s) {
    if ($s -match '^(.*?)\s*<([^>]+)>$') { return [pscustomobject]@{ Name = $Matches[1]; Smtp = $Matches[2].ToLower() } }
    if ($s -match '@') { return [pscustomobject]@{ Name = $s; Smtp = $s.ToLower() } }
    [pscustomobject]@{ Name = $s; Smtp = '' }
}

function Get-Domain([string]$smtp) {
    if ($smtp -match '@(.+)$') { return $Matches[1].ToLower() }
    ''
}

function Short-Name([string]$name) {
    # "amy lin/林小美/ORG-DEPT" -> "amy lin/林小美"
    $parts = $name -split '/'
    if ($parts.Count -ge 3) { return ($parts[0..1] -join '/') }
    $name
}

# 只取最新一段正文，去掉引用的舊信
$QuoteStart = New-Object regex('^\s*(From:|寄件者[:：]|发件人[:：]|-{3,}\s*Original Message|_{10,}|On .+ wrote:)', 'Multiline')
function Get-LatestBody([string]$body) {
    $mt = $QuoteStart.Match($body)
    if ($mt.Success) { return $body.Substring(0, $mt.Index) }
    $body
}

# ---------- 規則 ----------
$projects = @(foreach ($p in $cfg.projects) {
    [pscustomobject]@{ Name = $p.name; Regex = @($p.keywords | ForEach-Object { New-KeywordRegex $_ }) }
})
$groups = @(foreach ($g in $cfg.groups) {
    [pscustomobject]@{
        Name    = $g.name
        Regex   = @($g.keywords | Where-Object { $_ } | ForEach-Object { New-KeywordRegex $_ })
        Senders = @($g.senders | Where-Object { $_ })
    }
})

# ---------- 讀取信件 ----------
$mails = New-Object System.Collections.Generic.List[object]
$changed = 0
$files = Get-ChildItem $MailRoot -Directory | ForEach-Object {
    $d = Join-Path $_.FullName 'msgs'
    if (Test-Path $d) { Get-ChildItem $d -Filter *.md }
}

foreach ($f in $files) {
    $text  = [IO.File]::ReadAllText($f.FullName, $Utf8NoBom)
    $lines = $text -split "`n"
    if ($lines[0].Trim() -ne '---') { continue }
    $end = -1
    for ($i = 1; $i -lt $lines.Count; $i++) { if ($lines[$i].Trim() -eq '---') { $end = $i; break } }
    if ($end -lt 0) { continue }

    $fm = @{}
    for ($i = 1; $i -lt $end; $i++) {
        if ($lines[$i] -match '^([a-z_]+):\s?(.*)$') { $fm[$Matches[1]] = $Matches[2].TrimEnd("`r") }
    }

    $bodyMatch = [regex]::Match($text, '(?s)````text\r?\n(.*)\r?\n````')
    $body = if ($bodyMatch.Success) { $bodyMatch.Groups[1].Value } else { '' }

    $subject = Unquote (($fm['subject'] -replace '^"', '') -replace '"$', '')
    $thread  = Unquote (($fm['thread']  -replace '^"', '') -replace '"$', '')
    $fromRaw = @(Get-QuotedList $fm['from'])
    $from    = if ($fromRaw.Count) { Split-Person $fromRaw[0] } else { Split-Person '' }
    $atts    = @(Get-QuotedList $fm['attachments'])
    $headText = "$subject`n$thread"
    $attText  = $atts -join "`n"
    $latest   = Get-LatestBody $body

    # 專案比對
    $hits = @(); $sources = @()
    foreach ($p in $projects) {
        $src = @()
        if (Test-Any $p.Regex $headText) { $src += 'subject' }
        if (Test-Any $p.Regex $attText)  { $src += 'attachment' }
        if (Test-Any $p.Regex $latest)   { $src += 'body' }
        if ($src.Count) { $hits += $p.Name; $sources += ('{0}:{1}' -f $p.Name, ($src -join '+')) }
    }
    if (-not $hits.Count) {
        foreach ($g in $groups) {
            $bySender = $false
            foreach ($s in $g.Senders) { if ($fromRaw.Count -and $fromRaw[0].IndexOf($s, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $bySender = $true } }
            if ($bySender -or (Test-Any $g.Regex $headText)) { $hits += $g.Name; $sources += ('{0}:{1}' -f $g.Name, $(if ($bySender) { 'sender' } else { 'subject' })); break }
        }
    }
    if (-not $hits.Count) { $hits = @($UnclassifiedName) }

    # 寫回 frontmatter（只在有變化時）
    $newProj = "projects: [" + (($hits | ForEach-Object { Q $_ }) -join ', ') + "]"
    $newSrc  = "project_match: [" + (($sources | ForEach-Object { Q $_ }) -join ', ') + "]"
    $fmLines = New-Object System.Collections.Generic.List[string]
    for ($i = 1; $i -lt $end; $i++) {
        $l = $lines[$i].TrimEnd("`r")
        if ($l -match '^(projects|project_match):') { continue }
        $fmLines.Add($l)
        if ($l -match '^tags:') { $fmLines.Add($newProj); $fmLines.Add($newSrc) }
    }
    if (-not ($fmLines -contains $newProj)) { $fmLines.Add($newProj); $fmLines.Add($newSrc) }
    $rest = ($lines[$end..($lines.Count - 1)] | ForEach-Object { $_.TrimEnd("`r") }) -join "`n"
    $newText = "---`n" + ($fmLines -join "`n") + "`n" + $rest
    if ($newText -ne ($text -replace "`r`n", "`n")) {
        [IO.File]::WriteAllText($f.FullName, $newText, $Utf8Bom)
        $changed++
    }

    $mails.Add([pscustomobject]@{
        Received = [datetime]$fm['received']
        From     = $from
        To       = @(Get-QuotedList $fm['to'] | ForEach-Object { Split-Person $_ })
        Cc       = @(Get-QuotedList $fm['cc'] | ForEach-Object { Split-Person $_ })
        Subject  = $subject
        Thread   = $thread
        Atts     = $atts
        Projects = $hits
        Sources  = $sources
        Link     = ($f.Directory.Parent.Name + '/msgs/' + [uri]::EscapeDataString($f.Name))
    })
}

$mails = @($mails | Sort-Object Received)

# 自己 = 出現在最多封信收件／副本的地址
$me = ($mails | ForEach-Object { @($_.To) + @($_.Cc) | ForEach-Object { $_.Smtp } | Select-Object -Unique } |
       Where-Object { $_ } | Group-Object | Sort-Object Count -Descending | Select-Object -First 1).Name

# ---------- 專案 × 人員統計 ----------
$projNames = @($projects | ForEach-Object { $_.Name }) + @($groups | ForEach-Object { $_.Name }) + @($UnclassifiedName)
$realProjects = @($projects | ForEach-Object { $_.Name })
$stat = @{}     # "專案|key" -> 統計
$people = @{}   # key -> 姓名/地址
# groups.senders 視為自動通知，不算人員
$autoSenders = @($groups | ForEach-Object { $_.Senders })
function Add-Stat($proj, $person, $role) {
    $key = if ($person.Smtp) { $person.Smtp } else { $person.Name }
    if (-not $key -or $key -eq $script:me) { return }
    foreach ($s in $autoSenders) { if ($person.Name -and $person.Name.IndexOf($s, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return } }
    # 同一地址保留最完整的顯示名稱（含中文名者較長）
    if (-not $people.ContainsKey($key) -or $person.Name.Length -gt $people[$key].Name.Length) { $people[$key] = $person }
    $sk = "$proj|$key"
    if (-not $stat.ContainsKey($sk)) { $stat[$sk] = [pscustomobject]@{ Project = $proj; Key = $key; From = 0; To = 0; Cc = 0 } }
    switch ($role) { 'from' { $stat[$sk].From++ } 'to' { $stat[$sk].To++ } 'cc' { $stat[$sk].Cc++ } }
}
foreach ($m in $mails) {
    foreach ($p in $m.Projects) {
        Add-Stat $p $m.From 'from'
        foreach ($x in $m.To) { Add-Stat $p $x 'to' }
        foreach ($x in $m.Cc) { Add-Stat $p $x 'cc' }
    }
}
function Get-Stats($proj) { @($stat.Values | Where-Object { $_.Project -eq $proj }) }
function Total($s) { $s.From + $s.To + $s.Cc }
function Cell($s) {
    if (-not $s) { return '' }
    $parts = @()
    if ($s.From) { $parts += "寄$($s.From)" }
    if ($s.To)   { $parts += "收$($s.To)" }
    if ($s.Cc)   { $parts += "副$($s.Cc)" }
    $parts -join '·'
}

# ---------- PROJECTS.md ----------
$sb = New-Object System.Text.StringBuilder
$dates = @($mails | ForEach-Object { $_.Received.Date } | Select-Object -Unique)
[void]$sb.AppendLine('# 專案 × 人員關係')
[void]$sb.AppendLine()
[void]$sb.AppendLine("- 資料：$($mails.Count) 封，$($dates.Count) 天（$(if ($dates.Count) { $dates[0].ToString('yyyy-MM-dd') + ' ～ ' + $dates[-1].ToString('yyyy-MM-dd') })）")
[void]$sb.AppendLine("- 規則：``tools/projects.json``；一封信可同時屬於多個專案。人員統計不含自己（$me）。")
[void]$sb.AppendLine('- 格式：寄 = 寄件者、收 = 收件者、副 = 副本，數字為封數')
[void]$sb.AppendLine()
[void]$sb.AppendLine('## 總覽')
[void]$sb.AppendLine()
[void]$sb.AppendLine('| 專案 | 信件 | 討論串 | 日期 | 主要寄件人 | 外部單位 |')
[void]$sb.AppendLine('|---|---|---|---|---|---|')
foreach ($pn in $projNames) {
    $pm = @($mails | Where-Object { $_.Projects -contains $pn })
    if (-not $pm.Count) { continue }
    $threads = @($pm | ForEach-Object { $_.Thread } | Select-Object -Unique).Count
    $span = $pm[0].Received.ToString('MM-dd') + $(if ($pm[-1].Received.Date -ne $pm[0].Received.Date) { '～' + $pm[-1].Received.ToString('MM-dd') } else { '' })
    $topSenders = (Get-Stats $pn | Where-Object { $_.From } | Sort-Object From -Descending | Select-Object -First 4 |
        ForEach-Object { "$(Short-Name $people[$_.Key].Name)($($_.From))" }) -join '、'
    $ext = (Get-Stats $pn | ForEach-Object { Get-Domain $_.Key } | Where-Object { $_ -and $_ -notmatch $InternalDomainPattern } | Select-Object -Unique) -join '、'
    $anchor = "#" + ($pn.ToLower() -replace '[^\p{L}\p{N}_ -]', '' -replace ' ', '-')
    [void]$sb.AppendLine("| [$pn]($anchor) | $($pm.Count) | $threads | $span | $(Esc-Md $topSenders) | $ext |")
}

# 人員 × 專案矩陣（只列真正專案）
[void]$sb.AppendLine()
[void]$sb.AppendLine('## 人員 × 專案')
[void]$sb.AppendLine()
[void]$sb.AppendLine('依參與專案數、寄件數排序。跨多個專案的人通常是串連窗口。')
[void]$sb.AppendLine()
[void]$sb.AppendLine('| 人員 | 單位/網域 | ' + ($realProjects -join ' | ') + ' | 專案數 |')
[void]$sb.AppendLine('|---|---|' + ('---|' * $realProjects.Count) + '---|')
$rows = foreach ($key in $people.Keys) {
    $cells = @(); $n = 0; $from = 0; $tot = 0
    foreach ($pn in $realProjects) {
        $s = $stat["$pn|$key"]
        $cells += (Cell $s)
        if ($s) { $n++; $from += $s.From; $tot += (Total $s) }
    }
    if ($n) { [pscustomobject]@{ Key = $key; Cells = $cells; N = $n; From = $from; Tot = $tot } }
}
foreach ($r in ($rows | Sort-Object @{ e = { $_.N }; Descending = $true }, @{ e = { $_.From }; Descending = $true }, @{ e = { $_.Tot }; Descending = $true })) {
    $p = $people[$r.Key]
    $parts = $p.Name -split '/'
    $unit = if ($parts.Count -ge 3) { $parts[-1] } else { Get-Domain $p.Smtp }
    [void]$sb.AppendLine("| $(Esc-Md (Short-Name $p.Name)) | $(Esc-Md $unit) | " + ($r.Cells -join ' | ') + " | $($r.N) |")
}

# 各專案明細
foreach ($pn in $projNames) {
    $pm = @($mails | Where-Object { $_.Projects -contains $pn })
    if (-not $pm.Count) { continue }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("## $pn")
    [void]$sb.AppendLine()
    if ($pn -eq $UnclassifiedName) {
        [void]$sb.AppendLine('沒有命中任何規則。若屬於某專案，把主旨裡的代號加進 ``tools/projects.json`` 後重跑。')
        [void]$sb.AppendLine()
        foreach ($m in $pm) {
            [void]$sb.AppendLine("- $($m.Received.ToString('MM-dd HH:mm')) $(Esc-Md (Short-Name $m.From.Name)) — [$(Esc-Md $m.Subject)]($($m.Link))")
        }
        continue
    }
    [void]$sb.AppendLine('### 討論串')
    [void]$sb.AppendLine()
    foreach ($g in ($pm | Group-Object Thread | Sort-Object Count -Descending)) {
        $last = ($g.Group | Sort-Object Received)[-1]
        $att = @($g.Group | ForEach-Object { $_.Atts } | Select-Object -Unique)
        $attStr = if ($att.Count) { '　📎 ' + (($att | ForEach-Object { '`' + $_ + '`' }) -join '、') } else { '' }
        [void]$sb.AppendLine("- **$(Esc-Md $g.Name)**（$($g.Count) 封，最後 $($last.Received.ToString('MM-dd HH:mm')) [$(Esc-Md (Short-Name $last.From.Name))]($($last.Link))）$attStr")
    }
    $ps = @(Get-Stats $pn | Sort-Object @{ e = { $_.From }; Descending = $true }, @{ e = { $_.To }; Descending = $true }, @{ e = { $_.Cc }; Descending = $true })
    if ($pn -like '_*') { continue }   # 群組不列人員表
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("### 人員（$($ps.Count)）")
    [void]$sb.AppendLine()
    [void]$sb.AppendLine('| 人員 | Email | 寄 | 收 | 副 |')
    [void]$sb.AppendLine('|---|---|---|---|---|')
    foreach ($s in $ps) {
        $p = $people[$s.Key]
        [void]$sb.AppendLine("| $(Esc-Md $p.Name) | $($p.Smtp) | $($s.From) | $($s.To) | $($s.Cc) |")
    }
}
[IO.File]::WriteAllText((Join-Path $MailRoot 'PROJECTS.md'), $sb.ToString(), $Utf8NoBom)

# ---------- CSV（Excel 可開） ----------
$pp = foreach ($s in $stat.Values) {
    $p = $people[$s.Key]
    [pscustomobject]@{ project = $s.Project; name = $p.Name; smtp = $p.Smtp; domain = (Get-Domain $p.Smtp); from = $s.From; to = $s.To; cc = $s.Cc; total = (Total $s) }
}
$csv = ($pp | Sort-Object project, @{ e = { $_.total }; Descending = $true } | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[IO.File]::WriteAllText((Join-Path $MailRoot 'project_people.csv'), $csv, $Utf8Bom)

$pmRows = foreach ($m in $mails) {
    foreach ($p in $m.Projects) {
        [pscustomobject]@{ project = $p; received = $m.Received.ToString('yyyy-MM-dd HH:mm'); from = $m.From.Name; subject = $m.Subject; thread = $m.Thread; match = ($m.Sources -join '; '); file = [uri]::UnescapeDataString($m.Link) }
    }
}
$csv = ($pmRows | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[IO.File]::WriteAllText((Join-Path $MailRoot 'project_mails.csv'), $csv, $Utf8Bom)

# ---------- 統計 ----------
Write-Host "讀取 $($mails.Count) 封，更新 frontmatter $changed 封"
foreach ($pn in $projNames) {
    $c = @($mails | Where-Object { $_.Projects -contains $pn }).Count
    if ($c) { Write-Host ("  {0}: {1}" -f $pn, $c) }
}
Write-Host "輸出：$(Join-Path $MailRoot 'PROJECTS.md')、project_people.csv、project_mails.csv"
