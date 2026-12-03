<#
.SYNOPSIS
  產生每日收件閱讀頁 reports\<日期>.html（本機檔案，不上傳）。
  第一層：我在「收件者」的信，依專案分組，搭配 knowledge\daily\<日期>.json 的註記。
  第二層：CC 給我（或經群組收到）的信，先列出可搜尋，之後再註記。
  跨日脈絡：knowledge\threads.json 的主題串起各日信件；狀態（完成、註記）存在瀏覽器，
  按「匯出狀態」後用 tools\Import-Status.ps1 併入 knowledge\status.json，重建時會帶入。
  涵蓋範圍：-Since 到 -Date。沒給 -Since 時，從上一份報告的隔天開始（跨週末、請假不漏信）。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Build-DailyReport.ps1 -Date 2026-10-28
#>
param(
    [datetime]$Date = (Get-Date).Date.AddDays(-1),
    [datetime]$Since
)

$ErrorActionPreference = 'Stop'
$root    = Split-Path $PSScriptRoot -Parent
$day     = $Date.ToString('yyyy-MM-dd')
$orgFile = Join-Path $root 'knowledge\orgs.json'
$outDir  = Join-Path $root 'reports'
$openCmd = Join-Path $PSScriptRoot 'Open-OutlookMail.ps1'
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

if (-not $Since) {
    $prev = Get-ChildItem $outDir -Filter '*.html' | Where-Object { $_.BaseName -match '^\d{4}-\d{2}-\d{2}$' -and $_.BaseName -lt $day } |
            Sort-Object BaseName -Descending | Select-Object -First 1
    $Since = if ($prev) { ([datetime]$prev.BaseName).AddDays(1) } else { $Date }
}
$sinceDay = $Since.ToString('yyyy-MM-dd')
$rangeDays = @(for ($d = $Since.Date; $d -le $Date.Date; $d = $d.AddDays(1)) { $d.ToString('yyyy-MM-dd') })
$missingDays = @($rangeDays | Where-Object { -not (Test-Path (Join-Path $root "mail\$_\msgs")) })
if ($missingDays.Count) { throw "這些日期還沒匯出：$($missingDays -join '、')，請先執行 Export-OutlookMail.ps1 -Start <日期>" }
$multi = $rangeDays.Count -gt 1
$timeFmt = if ($multi) { 'MM-dd HH:mm' } else { 'HH:mm' }
$pageTitle = if ($multi) { "$sinceDay ～ $day 收件（$($rangeDays.Count) 天）" } else { "$day 收件" }

$orgs = Get-Content $orgFile -Raw -Encoding UTF8 | ConvertFrom-Json
$anns = @{}
foreach ($d in $rangeDays) {
    $f = Join-Path $root "knowledge\daily\$d.json"
    $anns[$d] = if (Test-Path $f) { Get-Content $f -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
}

$thrFile  = Join-Path $root 'knowledge\threads.json'
$statFile = Join-Path $root 'knowledge\status.json'
$threads = $null
if (Test-Path $thrFile) { $threads = Get-Content $thrFile -Raw -Encoding UTF8 | ConvertFrom-Json }
$statusRaw = if (Test-Path $statFile) { [IO.File]::ReadAllText($statFile, $Utf8NoBom) } else { '{"items":{}}' }
$status = $statusRaw | ConvertFrom-Json

function Enc-Html([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }

# ---------- 跨日主題與狀態 ----------
$topicList = @()
if ($threads) { $topicList = @($threads.topics.PSObject.Properties | ForEach-Object { [pscustomobject]@{ Id = $_.Name; T = $_.Value } }) }
function Find-Topic([string]$subject, $a) {
    if ($a -and $a.PSObject.Properties['topic'] -and $a.topic) { return $a.topic }
    foreach ($t in $topicList) {
        foreach ($p in @($t.T.match)) { if ($p -and $subject.IndexOf($p, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $t.Id } }
    }
    $null
}
function Get-Topic([string]$id) { $topicList | Where-Object { $_.Id -eq $id } | Select-Object -First 1 }
function Get-State([string]$key) {
    $p = $status.items.PSObject.Properties[$key]
    if ($p) { $p.Value } else { $null }
}
function Anchor-Id([string]$eid) { 'm-' + $eid.Substring($eid.Length - 16) }
function Mail-Key([string]$d, [string]$file) { "$d/$file" }

# 狀態按鈕：$opts = 'doing','done','skip','read' 的子集；$note 決定是否有註記欄
$stLabel = [ordered]@{ 'doing' = '進行中'; 'done' = '完成'; 'skip' = '不需處理'; 'read' = '請細讀' }
function State-Ctl([string]$key, [string[]]$opts, [bool]$note = $true) {
    $s = '<span class="st" data-ctl="' + (Enc-Html $key) + '">'
    foreach ($o in $opts) { $s += '<button data-s="' + $o + '">' + $stLabel[$o] + '</button>' }
    if ($note) { $s += '<button class="nb">註記</button><textarea hidden rows="2" placeholder="寫下處理情形或補充，匯出後帶回給 Claude"></textarea>' }
    $s + '</span>'
}

# 所有日期（含今天）的信件索引，用來串跨日主題
$history = @(foreach ($d in (Get-ChildItem (Join-Path $root 'mail') -Directory | Where-Object { $_.Name -match '^\d{4}-\d{2}-\d{2}$' -and $_.Name -le $day } | Sort-Object Name)) {
    $dn = $d.Name
    $idx = Join-Path $d.FullName 'index.csv'
    if (-not (Test-Path $idx)) { continue }
    $dAnnFile = Join-Path $root "knowledge\daily\$dn.json"
    $dAnn = if (Test-Path $dAnnFile) { Get-Content $dAnnFile -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
    foreach ($r in (Import-Csv $idx -Encoding UTF8)) {
        $fn = Split-Path $r.file -Leaf
        $a = $null
        if ($dAnn -and $dAnn.mails.PSObject.Properties[$fn]) { $a = $dAnn.mails.PSObject.Properties[$fn].Value }
        $parts = $r.from_name -split '/'
        $who = if ($parts.Count -ge 3) { ($parts[0..($parts.Count - 2)] -join '/') } else { $r.from_name }
        [pscustomobject]@{
            Day = $dn; File = $fn; Received = [datetime]$r.received; From = $who; Subject = $r.subject
            ToMe = (@($r.tags -split ' ') -contains 'to-me'); EntryId = $r.entry_id; Ann = $a; Topic = (Find-Topic $r.subject $a)
        }
    }
})
# 本頁範圍內的信跳到卡片；更早的信直接開 .md 全文（只看最新一頁也找得到）
function Md-Href([string]$d, [string]$file) { '../mail/' + $d + '/msgs/' + [uri]::EscapeDataString($file) }
function Mail-Href($h) {
    if ($h.Day -ge $sinceDay) { '#' + (Anchor-Id $h.EntryId) } else { Md-Href $h.Day $h.File }
}
function Outlook-Link([string]$eid) { '<a class="ol" href="maillink:' + $eid + '" title="在 Outlook 開啟原信">開原信</a>' }

function Unquote([string]$s) { ($s -replace '\\"', '"' -replace '\\\\', '\') }
function Get-QuotedList([string]$s) {
    $out = @()
    if (-not $s) { return $out }
    foreach ($mt in [regex]::Matches($s, '"((?:[^"\\]|\\.)*)"')) { $out += (Unquote $mt.Groups[1].Value) }
    $out
}
function Get-Scalar([string]$s) {
    if ($s -match '^"(.*)"$') { return (Unquote $Matches[1]) }
    $s
}

# ---------- 組織判斷 ----------
function Find-Unit([string]$code) {
    if (-not $code) { return $null }
    $code = ($code -replace '\s+Dept\.?$', '').Trim()
    $u = $orgs.units.PSObject.Properties[$code]
    if ($u) { return [pscustomobject]@{ Key = $code; Info = $u.Value } }
    $prefix = ($code -split '-')[0] + '-*'
    $u = $orgs.units.PSObject.Properties[$prefix]
    if ($u) { return [pscustomobject]@{ Key = $code; Info = $u.Value } }
    $null
}
function Find-Domain([string]$domain) {
    $d = $domain
    while ($d -and $d.Contains('.')) {
        $p = $orgs.domains.PSObject.Properties[$d]
        if ($p) { return [pscustomobject]@{ Key = $d; Info = $p.Value } }
        $d = $d.Substring($d.IndexOf('.') + 1)
    }
    $null
}
# 回傳 { Name, Label, Role, Confirmed, Key }
function Resolve-Person([string]$raw) {
    $name = $raw; $smtp = ''
    if ($raw -match '^(.*?)\s*<([^>]+)>$') { $name = $Matches[1]; $smtp = $Matches[2].ToLower() }
    elseif ($raw -match '@') { $smtp = $raw.ToLower() }
    $via = ''
    if ($name -match '^Teams 中的 (.+)$') { $name = $Matches[1]; $via = 'Teams' }
    $parts = $name -split '/'
    $unit = if ($parts.Count -ge 3) { Find-Unit $parts[-1] } else { $null }
    $domain = if ($smtp -match '@(.+)$') { $Matches[1] } else { '' }
    $short = if ($parts.Count -ge 3) { ($parts[0..($parts.Count - 2)] -join '/') } else { $name }
    if ($unit) {
        $label = $unit.Info.org
        if ($unit.Info.unit) { $label = "$label $($unit.Info.unit)" } else { $label = "$label $($unit.Key)" }
        return [pscustomobject]@{ Name = $short; Smtp = $smtp; Label = $label; Role = $unit.Info.role; Confirmed = [bool]$unit.Info.confirmed; Key = $unit.Key; Via = $via }
    }
    if ($via -eq 'Teams' -and $parts.Count -lt 3) {
        return [pscustomobject]@{ Name = $short; Smtp = ''; Label = '（Teams 訊息，單位未知）'; Role = '未知'; Confirmed = $false; Key = 'teams-unknown'; Via = $via }
    }
    $dom = Find-Domain $domain
    if ($dom) {
        return [pscustomobject]@{ Name = $short; Smtp = $smtp; Label = $dom.Info.org; Role = $dom.Info.role; Confirmed = [bool]$dom.Info.confirmed; Key = $dom.Key; Via = $via }
    }
    $lbl = if ($domain) { $domain } else { '未知' }
    [pscustomobject]@{ Name = $short; Smtp = $smtp; Label = $lbl; Role = '未知'; Confirmed = $false; Key = $lbl; Via = $via }
}

$roleClass = @{ '業主' = 'owner'; '設計顧問' = 'consult'; '工程顧問' = 'consult'; '營造' = 'vendor'; '廠商' = 'vendor'; '內部' = 'internal'; '平台' = 'platform'; '個人' = 'person' }
function Role-Chip($p) {
    $cls = $roleClass[$p.Role]; if (-not $cls) { $cls = 'unknown' }
    $q = if ($p.Confirmed) { '' } else { '<span class="q" title="推測，待確認">?</span>' }
    '<span class="org {0}">{1}<span class="role">{2}</span>{3}</span>' -f $cls, (Enc-Html $p.Label), (Enc-Html $p.Role), $q
}

# ---------- 讀信 ----------
$seenOrgs = @{}
function Note-Org($p, $as) {
    if ($p.Role -eq '平台') { return }
    $k = $p.Label
    if (-not $seenOrgs.ContainsKey($k)) { $seenOrgs[$k] = [pscustomobject]@{ P = $p; From = 0; To = 0 } }
    if ($as -eq 'from') { $seenOrgs[$k].From++ } else { $seenOrgs[$k].To++ }
}

$mails = foreach ($rd in $rangeDays) { foreach ($f in (Get-ChildItem (Join-Path $root "mail\$rd\msgs") -Filter *.md)) {
    $ann = $anns[$rd]
    $text = [IO.File]::ReadAllText($f.FullName, $Utf8NoBom)
    $fmText = [regex]::Match($text, '(?s)^---\r?\n(.*?)\r?\n---').Groups[1].Value
    $fm = @{}
    foreach ($l in ($fmText -split "\r?\n")) { if ($l -match '^([a-z_]+):\s?(.*)$') { $fm[$Matches[1]] = $Matches[2] } }
    $tags = @(($fm['tags'] -replace '[\[\]]', '') -split ',\s*' | Where-Object { $_ })
    $from = Resolve-Person (@(Get-QuotedList $fm['from']) + '')[0]
    $to = @(Get-QuotedList $fm['to'] | ForEach-Object { Resolve-Person $_ })
    $cc = @(Get-QuotedList $fm['cc'] | ForEach-Object { Resolve-Person $_ })
    $layer = if ($tags -contains 'to-me') { 1 } elseif ($tags -contains 'cc-me') { 2 } else { 3 }
    $a = $null
    if ($ann -and $ann.mails.PSObject.Properties[$f.Name]) { $a = $ann.mails.PSObject.Properties[$f.Name].Value }
    [pscustomobject]@{
        File = $f.Name; Received = [datetime]$fm['received']
        Subject = Get-Scalar $fm['subject']; From = $from; To = $to; Cc = $cc
        Projects = @(Get-QuotedList $fm['projects']); Atts = @(Get-QuotedList $fm['attachments'])
        Tags = $tags; EntryId = $fm['entry_id']; Layer = $layer; Ann = $a
        Topic = (Find-Topic (Get-Scalar $fm['subject']) $a); Key = (Mail-Key $rd $f.Name); Day = $rd
    }
} }
$mails = @($mails | Sort-Object Received)

# 自己的地址 = 第一層信中 To 出現最多者
$mySmtp = ($mails | Where-Object { $_.Layer -eq 1 } | ForEach-Object { $_.To | ForEach-Object { $_.Smtp } } | Where-Object { $_ } |
           Group-Object | Sort-Object Count -Descending | Select-Object -First 1).Name

foreach ($m in $mails) {
    if ($m.Layer -ne 1) { continue }
    Note-Org $m.From 'from'
    foreach ($p in $m.To) { if ($p.Smtp -ne $mySmtp) { Note-Org $p 'to' } }
}

function Chip-Groups($list) {
    $g = $list | Group-Object Label | Sort-Object Count -Descending
    (@($g | ForEach-Object {
        $p = $_.Group[0]
        $names = ($_.Group | ForEach-Object { $_.Name }) -join '、'
        '<span title="{0}">{1}<b>×{2}</b></span>' -f (Enc-Html $names), (Role-Chip $p), $_.Count
    }) -join ' ')
}
# 外部單位一律列出；內部超過 6 人時收合
function Recipient-Groups($list) {
    $list = @($list | Where-Object { $_.Smtp -ne $mySmtp })
    $ext = @($list | Where-Object { $_.Role -ne '內部' })
    $int = @($list | Where-Object { $_.Role -eq '內部' })
    $out = ''
    if ($ext.Count) { $out += Chip-Groups $ext }
    if ($int.Count -gt 6) {
        $units = @($int | Group-Object Label).Count
        $out += ' <details class="inner"><summary>公司內部 ' + $int.Count + ' 人／' + $units + ' 個單位</summary>' + (Chip-Groups $int) + '</details>'
    } elseif ($int.Count) {
        $out += ' ' + (Chip-Groups $int)
    }
    $out
}

function Project-Of($m) {
    $real = @($m.Projects | Where-Object { $_ -notlike '_*' })
    if ($real.Count) { return ($real -join ' + ') }
    if ($m.Projects.Count) { return $m.Projects[0] }
    '_未分類'
}
function Project-Order($name) {
    if ($name -notlike '_*') { return 0 }
    switch ($name) { '_行政人資' { 1 } '_未分類' { 2 } '_系統通知' { 9 } default { 5 } }
}

$prioLabel = @{ 'high' = '重要'; 'normal' = '一般'; 'low' = '參考' }

function Mail-Card($m) {
    $a = $m.Ann
    $prio = if ($a -and $a.priority) { $a.priority } else { 'none' }
    $sender = $m.From
    $viaTxt = if ($sender.Via) { ' <span class="via">via ' + (Enc-Html $sender.Via) + '</span>' } else { '' }
    $search = (@($m.Subject, $sender.Name, $sender.Label, (Project-Of $m)) + @($m.To | ForEach-Object { $_.Name + ' ' + $_.Label }) + @($m.Atts))
    if ($a) { $search += @($a.type, $a.summary, $a.action) + @($a.systems) }
    $sb = New-Object System.Text.StringBuilder
    $tp = if ($m.Topic) { Get-Topic $m.Topic } else { $null }
    if ($tp) { $search += $tp.T.title }
    [void]$sb.Append(('<article class="card p-{0}" id="{1}" data-k="{3}" data-search="{2}">' -f $prio, (Anchor-Id $m.EntryId), (Enc-Html (($search -join ' ').ToLower())), (Enc-Html $m.Key)))
    [void]$sb.Append('<header><time>' + $m.Received.ToString($timeFmt) + '</time>')
    if ($a -and $a.priority) { [void]$sb.Append('<span class="prio">' + (Enc-Html $prioLabel[$a.priority]) + '</span>') }
    [void]$sb.Append('<span class="who">' + (Enc-Html $sender.Name) + $viaTxt + '</span>' + (Role-Chip $sender) + '</header>')
    [void]$sb.Append('<h3>' + (Enc-Html $m.Subject) + '</h3>')
    if ($a) {
        [void]$sb.Append('<div class="chips"><span class="type">' + (Enc-Html $a.type) + '</span>')
        foreach ($s in $a.systems) { [void]$sb.Append('<span class="sys">' + (Enc-Html $s) + '</span>') }
        if ($tp) { [void]$sb.Append('<a class="tp" href="#t-' + $tp.Id + '">🧵 ' + (Enc-Html $tp.T.title) + '</a>') }
        [void]$sb.Append('</div><p class="sum">' + (Enc-Html $a.summary) + '</p>')
        if ($a.action) { [void]$sb.Append('<p class="act">➜ ' + (Enc-Html $a.action) + '</p>') }
    } else {
        [void]$sb.Append('<p class="muted">（尚未註記）</p>')
    }
    $toOthers = @($m.To | Where-Object { $_.Smtp -ne $mySmtp })
    if ($toOthers.Count) { [void]$sb.Append('<div class="rcpt"><span class="lbl">收件者</span>' + (Recipient-Groups $toOthers) + '</div>') }
    if ($m.Cc.Count) { [void]$sb.Append('<details class="cc"><summary>副本 ' + $m.Cc.Count + ' 人</summary>' + (Recipient-Groups $m.Cc) + '</details>') }
    if ($m.Atts.Count) { [void]$sb.Append('<div class="atts">' + (($m.Atts | ForEach-Object { '📎 ' + (Enc-Html $_) }) -join '　') + '</div>') }
    $md = Md-Href $m.Day $m.File
    $cmd = 'powershell -ExecutionPolicy Bypass -File "' + $openCmd + '" -EntryId ' + $m.EntryId
    [void]$sb.Append('<footer>' + (Outlook-Link $m.EntryId) + '<a href="' + (Enc-Html $md) + '">.md 全文</a><button data-cmd="' + (Enc-Html $cmd) + '">複製「開原信」指令</button>' +
        (State-Ctl $m.Key @('doing', 'done', 'skip')) + '</footer></article>')
    $sb.ToString()
}

function Compact-Row($m) {
    $search = (@($m.Subject, $m.From.Name, $m.From.Label, (Project-Of $m)) + @($m.To | ForEach-Object { $_.Name + ' ' + $_.Label }) + @($m.Atts)) -join ' '
    $md = Md-Href $m.Day $m.File
    $att = if ($m.Atts.Count) { ' 📎' + $m.Atts.Count } else { '' }
    $toG = Recipient-Groups $m.To
    $tp = if ($m.Topic) { Get-Topic $m.Topic } else { $null }
    $tpA = if ($tp) { '<a class="tp" href="#t-' + $tp.Id + '">🧵 ' + (Enc-Html $tp.T.title) + '</a>' } else { '' }
    ('<li class="row" id="{8}" data-k="{9}" data-search="{0}"><time>{1}</time><span class="who">{2}</span>{3}{10}<a href="{4}">{5}</a>{6} {12}<div class="rcpt small"><span class="lbl">收件者</span>{7}</div>{11}</li>' -f `
        (Enc-Html $search.ToLower()), $m.Received.ToString($timeFmt), (Enc-Html $m.From.Name), (Role-Chip $m.From), (Enc-Html $md), (Enc-Html $m.Subject), $att, $toG,
        (Anchor-Id $m.EntryId), (Enc-Html $m.Key), $tpA, (State-Ctl $m.Key @('read')), (Outlook-Link $m.EntryId))
}

# ---------- 組頁 ----------
$L1 = @($mails | Where-Object { $_.Layer -eq 1 })
$L2 = @($mails | Where-Object { $_.Layer -ne 1 })
$actions = @($L1 | Where-Object { $_.Ann -and $_.Ann.action })
$annotated = @($L1 | Where-Object { $_.Ann }).Count

$body = New-Object System.Text.StringBuilder
[void]$body.Append('<header class="top"><h1>' + (Enc-Html $pageTitle) + '</h1>')
[void]$body.Append('<p class="stats">給我 <b>' + $L1.Count + '</b> 封（已註記 ' + $annotated + '）・待處理 <b>' + $actions.Count + '</b>・CC／群組 <b>' + $L2.Count + '</b> 封</p>')
[void]$body.Append('<div class="tools"><span id="prog"></span><label><input type="checkbox" id="showdone"> 顯示已完成</label>' +
    '<button id="hlbtn" title="反白頁面文字即可加註記">反白註記 <b id="hlcnt">0</b></button><button id="exp" title="存 mail-status_*.json 到專案的 status-export 資料夾（第一次要選資料夾；Shift+按 可重選）">匯出狀態</button><button id="cpy">複製狀態</button><span id="expmsg" role="status" hidden></span>' +
    '<label class="btn">匯入<input type="file" id="imp" accept=".json" hidden></label></div>')
[void]$body.Append('<input id="q" type="search" placeholder="搜尋寄件者、主旨、單位、系統、主題…（兩層都會搜）"></header>')
[void]$body.Append('<section id="hlbox" class="box" hidden><h2>我的反白註記</h2><p class="muted">在頁面上反白任何文字就能加註記；點標記可修改或刪除。按「匯出狀態」會一起帶出。</p><ol id="hllist"></ol></section>')

$hlDays = @($rangeDays | Where-Object { $anns[$_] -and $anns[$_].highlights })
if ($hlDays.Count) {
    $hlTitle = if ($multi) { '這段期間重點' } else { '昨天重點' }
    [void]$body.Append('<section class="box"><h2>' + $hlTitle + '</h2>')
    foreach ($d in $hlDays) {
        if ($multi) { [void]$body.Append('<h3 class="sub">' + $d.Substring(5) + '</h3>') }
        [void]$body.Append('<ul>')
        foreach ($h in $anns[$d].highlights) { [void]$body.Append('<li>' + (Enc-Html $h) + '</li>') }
        [void]$body.Append('</ul>')
    }
    [void]$body.Append('</section>')
}
# 前幾天還沒結案的待處理（已在 status.json 標完成／不需處理者不列；瀏覽器內的狀態由 JS 再隱藏）
$carry = @($history | Where-Object {
    $_.Day -lt $sinceDay -and $_.ToMe -and $_.Ann -and $_.Ann.action -and
    -not ((Get-State (Mail-Key $_.Day $_.File)) -and (Get-State (Mail-Key $_.Day $_.File)).s -in @('done', 'skip'))
})
if ($carry.Count) {
    [void]$body.Append('<section class="box carry"><h2>前幾天未結 <small>' + $carry.Count + '</small></h2><ol>')
    foreach ($h in $carry) {
        $k = Mail-Key $h.Day $h.File
        [void]$body.Append(('<li class="hideable" data-k="{0}"><a href="{1}">{2}</a> <span class="muted">— {3}・{4}</span> {6} {5}</li>' -f
            (Enc-Html $k), (Enc-Html (Mail-Href $h)), (Enc-Html $h.Ann.action), $h.Day.Substring(5), (Enc-Html $h.From), (State-Ctl $k @('doing', 'done', 'skip')), (Outlook-Link $h.EntryId)))
    }
    [void]$body.Append('</ol></section>')
}
if ($actions.Count) {
    [void]$body.Append('<section class="box todo"><h2>需要我處理</h2><ol>')
    foreach ($m in ($actions | Sort-Object @{ e = { if ($_.Ann.priority -eq 'high') { 0 } else { 1 } } }, Received)) {
        [void]$body.Append(('<li class="hideable" data-k="{4}"><a href="#{0}">{1}</a> <span class="muted">— {2}・{3}</span> {5}</li>' -f (Anchor-Id $m.EntryId), (Enc-Html $m.Ann.action),
            (Enc-Html (Project-Of $m).TrimStart('_')), (Enc-Html $m.From.Name), (Enc-Html $m.Key), (State-Ctl $m.Key @('doing', 'done', 'skip') $false)))
    }
    [void]$body.Append('</ol></section>')
}

# 跨日主題：今天有新信的主題展開，其他收合
function Topic-Block($t) {
    $v = $t.T
    $rows = @($history | Where-Object { $_.Topic -eq $t.Id })
    $sb = New-Object System.Text.StringBuilder
    $search = @($v.title, $v.project, $v.understanding) + @($v.events | ForEach-Object { $_.text }) + @($v.follow | ForEach-Object { $_.text })
    [void]$sb.Append('<section class="topic" id="t-' + $t.Id + '" data-search="' + (Enc-Html (($search -join ' ').ToLower())) + '">')
    [void]$sb.Append('<h3>' + (Enc-Html $v.title) + ' <small>' + (Enc-Html $v.project) + '</small></h3>')
    [void]$sb.Append('<p class="und">' + (Enc-Html $v.understanding) + '</p>')
    $ev = @($v.events | Where-Object { $_.date -le $day })
    if ($ev.Count) {
        [void]$sb.Append('<ol class="tl">')
        foreach ($e in $ev) {
            $cls = if ($e.date -ge $sinceDay) { ' class="now"' } else { '' }
            [void]$sb.Append('<li' + $cls + '><time>' + $e.date.Substring(5) + '</time> ' + (Enc-Html $e.text) + '</li>')
        }
        [void]$sb.Append('</ol>')
    }
    $fl = @($v.follow)
    if ($fl.Count) {
        [void]$sb.Append('<div class="follow"><span class="lbl">待追蹤</span><ul>')
        foreach ($o in $fl) {
            $k = "topic/$($t.Id)/$($o.id)"
            [void]$sb.Append('<li data-k="' + (Enc-Html $k) + '"><span class="ft">' + (Enc-Html $o.text) + '</span> ' + (State-Ctl $k @('doing', 'done', 'skip')) + '</li>')
        }
        [void]$sb.Append('</ul></div>')
    }
    $rel = @($v.related | ForEach-Object { Get-Topic $_ } | Where-Object { $_ })
    if ($rel.Count) {
        [void]$sb.Append('<p class="rel"><span class="lbl">相關主題</span>' + (($rel | ForEach-Object { '<a href="#t-' + $_.Id + '">' + (Enc-Html $_.T.title) + '</a>' }) -join '　') + '</p>')
    }
    if ($rows.Count) {
        $nTo = @($rows | Where-Object { $_.ToMe }).Count
        [void]$sb.Append('<details class="tmails"><summary>相關信件 ' + $rows.Count + ' 封（給我 ' + $nTo + '／CC ' + ($rows.Count - $nTo) + '）</summary><ul>')
        foreach ($h in ($rows | Sort-Object Received)) {
            $tag = if ($h.ToMe) { '<span class="lv to">To</span>' } else { '<span class="lv">CC</span>' }
            $txt = if ($h.Ann) { $h.Ann.summary } else { $h.Subject }
            $k = Mail-Key $h.Day $h.File
            $ctl = if ($h.ToMe) { '' } else { ' ' + (State-Ctl $k @('read')) }
            [void]$sb.Append('<li data-k="' + (Enc-Html $k) + '"><time>' + $h.Received.ToString('MM-dd HH:mm') + '</time>' + $tag + '<span class="who">' + (Enc-Html $h.From) + '</span> <a href="' + (Enc-Html (Mail-Href $h)) + '">' + (Enc-Html $txt) + '</a> ' + (Outlook-Link $h.EntryId) + $ctl + '</li>')
        }
        [void]$sb.Append('</ul></details>')
    }
    [void]$sb.Append('</section>')
    $sb.ToString()
}
if ($topicList.Count) {
    $todayIds = @($history | Where-Object { $_.Day -ge $sinceDay -and $_.Topic } | ForEach-Object { $_.Topic } | Select-Object -Unique)
    $live = @($topicList | Where-Object { $todayIds -contains $_.Id })
    $quiet = @($topicList | Where-Object { $tid = $_.Id; ($todayIds -notcontains $tid) -and @($history | Where-Object { $_.Topic -eq $tid }).Count })
    [void]$body.Append('<details class="threads" open><summary><h2 class="layer">跨日脈絡 <small>今天有動靜 ' + $live.Count + ' 個主題</small></h2></summary>')
    [void]$body.Append('<p class="muted">串起截至今天的信（含 CC），「目前理解」截至 ' + (Enc-Html $threads.asof) + '。待追蹤事項可標狀態、寫註記。</p>')
    foreach ($t in $live) { [void]$body.Append((Topic-Block $t)) }
    if ($quiet.Count) {
        [void]$body.Append('<details class="quiet"><summary><h3>今天沒有新信的主題（' + $quiet.Count + '）</h3></summary>')
        foreach ($t in $quiet) { [void]$body.Append((Topic-Block $t)) }
        [void]$body.Append('</details>')
    }
    [void]$body.Append('</details>')
}

# 第一層
[void]$body.Append('<h2 class="layer">第一層：我在收件者的信</h2>')
$groups = $L1 | Group-Object { Project-Of $_ } | Sort-Object @{ e = { Project-Order $_.Name } }, @{ e = { $_.Count }; Descending = $true }
foreach ($g in $groups) {
    $isNoise = ($g.Name -eq '_系統通知')
    $title = $g.Name.TrimStart('_')
    if ($isNoise) {
        [void]$body.Append('<details class="proj"><summary><h2>' + (Enc-Html $title) + ' <small>' + $g.Count + '</small></h2></summary>')
    } else {
        [void]$body.Append('<section class="proj"><h2>' + (Enc-Html $title) + ' <small>' + $g.Count + '</small></h2>')
    }
    $sorted = $g.Group | Sort-Object @{ e = { switch ($_.Ann.priority) { 'high' { 0 } 'normal' { 1 } 'low' { 2 } default { 3 } } } }, Received
    foreach ($m in $sorted) { [void]$body.Append((Mail-Card $m)) }
    if ($isNoise) { [void]$body.Append('</details>') } else { [void]$body.Append('</section>') }
}

# 今日出現的單位
[void]$body.Append('<section class="box"><h2>第一層出現的單位</h2><p class="muted">寄件＝寄信給我的次數；收件＝和我同列收件者的人次。<span class="q">?</span> 表示推測，請到 knowledge/orgs.json 確認。</p><table><tr><th>單位</th><th>寄件</th><th>收件</th></tr>')
foreach ($o in ($seenOrgs.Values | Sort-Object @{ e = { $_.From }; Descending = $true }, @{ e = { $_.To }; Descending = $true })) {
    [void]$body.Append('<tr><td>' + (Role-Chip $o.P) + '</td><td>' + $o.From + '</td><td>' + $o.To + '</td></tr>')
}
[void]$body.Append('</table></section>')

# 第二層
[void]$body.Append('<details class="layer2"><summary><h2 class="layer">第二層：CC 給我／經群組收到（' + $L2.Count + '）</h2></summary><p class="muted">尚未註記，先列出備查。</p>')
foreach ($g in ($L2 | Group-Object { Project-Of $_ } | Sort-Object @{ e = { Project-Order $_.Name } }, @{ e = { $_.Count }; Descending = $true })) {
    [void]$body.Append('<h3 class="sub">' + (Enc-Html $g.Name.TrimStart('_')) + ' <small>' + $g.Count + '</small></h3><ul class="rows">')
    foreach ($m in $g.Group) { [void]$body.Append((Compact-Row $m)) }
    [void]$body.Append('</ul>')
}
[void]$body.Append('</details>')

$css = @'
:root{--bg:#f6f7f9;--card:#fff;--fg:#1d2330;--muted:#6b7280;--line:#e3e6eb;--accent:#2563eb;
--owner:#b45309;--owner-bg:#fef3c7;--consult:#6d28d9;--consult-bg:#ede9fe;--vendor:#0f766e;--vendor-bg:#ccfbf1;
--internal:#1d4ed8;--internal-bg:#dbeafe;--person:#475569;--person-bg:#e2e8f0;--unknown:#9f1239;--unknown-bg:#ffe4e6;
--high:#dc2626;--normal:#2563eb;--low:#9ca3af;--act-bg:#fff7ed;--act-fg:#9a3412}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#111318;--card:#1a1d24;--fg:#e5e7eb;--muted:#9aa1ad;--line:#2b303a;--accent:#60a5fa;
--owner:#fbbf24;--owner-bg:#3a2a07;--consult:#c4b5fd;--consult-bg:#2a2140;--vendor:#5eead4;--vendor-bg:#0f2f2c;
--internal:#93c5fd;--internal-bg:#172540;--person:#cbd5e1;--person-bg:#262b33;--unknown:#fda4af;--unknown-bg:#3b1620;--act-bg:#2c1a0c;--act-fg:#fdba74}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.6 "Segoe UI","Microsoft JhengHei",sans-serif;padding:0 16px 64px}
main{max-width:980px;margin:0 auto}
.top{position:sticky;top:0;background:var(--bg);padding:16px 0 10px;z-index:2;border-bottom:1px solid var(--line)}
h1{margin:0;font-size:24px}.stats{margin:2px 0 8px;color:var(--muted)}
#q{width:100%;padding:9px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--fg);font-size:15px}
h2{font-size:18px;margin:0}h2 small,h3 small{color:var(--muted);font-weight:400}
.layer{margin:28px 0 8px;font-size:20px;display:inline-block}
.box{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 18px;margin:16px 0}
.box ul,.box ol{margin:8px 0 0;padding-left:22px}.todo{border-left:4px solid var(--high)}
.proj{margin:18px 0}.proj>h2,.proj>summary{margin-bottom:8px;cursor:pointer}
details>summary{list-style:none}details>summary::-webkit-details-marker{display:none}
details>summary h2::before{content:"▸ ";color:var(--muted)}details[open]>summary h2::before{content:"▾ "}
.card{background:var(--card);border:1px solid var(--line);border-left:4px solid var(--line);border-radius:10px;padding:12px 16px;margin:10px 0}
.card.p-high{border-left-color:var(--high)}.card.p-normal{border-left-color:var(--normal)}.card.p-low{border-left-color:var(--low)}
.card header{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
time{font-variant-numeric:tabular-nums;color:var(--muted)}
.prio{font-size:12px;padding:0 6px;border-radius:4px;background:var(--line)}
.p-high .prio{background:var(--high);color:#fff}
.who{font-weight:600}.via{font-weight:400;color:var(--muted);font-size:12px}
.card h3{margin:6px 0;font-size:16px;font-weight:600;overflow-wrap:anywhere}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0}
.type,.sys{font-size:12px;padding:1px 8px;border-radius:999px;border:1px solid var(--line)}
.type{background:var(--fg);color:var(--bg);border-color:var(--fg)}
.sum{margin:6px 0}.act{margin:6px 0;padding:6px 10px;border-radius:6px;background:var(--act-bg);color:var(--act-fg);font-weight:600}
.muted{color:var(--muted)}
.org{display:inline-flex;align-items:center;gap:4px;font-size:12px;padding:1px 8px;border-radius:999px;white-space:nowrap}
.org .role{opacity:.7}.org .role::before{content:"・"}
.owner{color:var(--owner);background:var(--owner-bg)}.consult{color:var(--consult);background:var(--consult-bg)}
.vendor{color:var(--vendor);background:var(--vendor-bg)}.internal{color:var(--internal);background:var(--internal-bg)}
.person,.platform{color:var(--person);background:var(--person-bg)}.unknown{color:var(--unknown);background:var(--unknown-bg)}
.q{display:inline-block;font-size:10px;width:14px;height:14px;line-height:14px;text-align:center;border-radius:50%;background:var(--unknown);color:#fff}
.rcpt{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-top:6px;font-size:13px}
.rcpt b{font-weight:600;margin-left:2px}.lbl{color:var(--muted);font-size:12px;margin-right:2px}
.inner{display:inline}.inner summary{display:inline;cursor:pointer;font-size:12px;color:var(--muted);text-decoration:underline dotted}
.inner[open]{display:flex;flex-wrap:wrap;gap:6px;flex-basis:100%}
.cc{margin-top:4px;font-size:13px}.cc summary{color:var(--muted);cursor:pointer}.cc[open]{display:flex;flex-wrap:wrap;gap:6px}
.atts{margin-top:6px;font-size:13px;color:var(--muted);overflow-wrap:anywhere}
.card footer{display:flex;gap:12px;align-items:center;margin-top:8px;font-size:13px}
a{color:var(--accent)}button{font:inherit;font-size:12px;padding:2px 8px;border:1px solid var(--line);border-radius:6px;background:transparent;color:var(--muted);cursor:pointer}
table{border-collapse:collapse;width:100%;margin-top:8px;font-size:14px}td,th{padding:4px 8px;border-bottom:1px solid var(--line);text-align:left}
th{color:var(--muted);font-weight:500}td:not(:first-child),th:not(:first-child){text-align:right;width:60px}
.layer2{margin-top:24px}.sub{margin:14px 0 4px;font-size:15px}
.rows{list-style:none;padding:0;margin:0}.row{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:8px 12px;margin:6px 0;display:flex;flex-wrap:wrap;gap:6px 8px;align-items:center}
.row a{flex-basis:100%;overflow-wrap:anywhere}.small{font-size:12px;margin-top:0;flex-basis:100%}
.hide{display:none!important}
.tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 8px;font-size:13px;color:var(--muted)}
#prog{margin-right:auto}.btn{font-size:12px;padding:2px 8px;border:1px solid var(--line);border-radius:6px;cursor:pointer}
.st{display:inline-flex;flex-wrap:wrap;gap:4px;align-items:center;margin-left:auto}
.st button.on{background:var(--accent);border-color:var(--accent);color:#fff}
.st button[data-s="done"].on{background:#16a34a;border-color:#16a34a}.st button[data-s="skip"].on{background:var(--low);border-color:var(--low)}
.st button[data-s="read"].on{background:var(--high);border-color:var(--high)}
.st button.nb.on{border-color:var(--accent);color:var(--accent)}
.st textarea{flex-basis:100%;width:100%;min-width:240px;font:inherit;font-size:13px;padding:6px 8px;border:1px solid var(--line);border-radius:6px;background:var(--bg);color:var(--fg)}
.card footer{flex-wrap:wrap}
.card.k-done,.card.k-skip{opacity:.55}.card.k-hasnote{opacity:1}.card.k-doing{box-shadow:inset 0 0 0 2px var(--accent)}
li.k-done>a,li.k-skip>a,li.k-done .ft,li.k-skip .ft{text-decoration:line-through;color:var(--muted)}
li.k-hasnote>a,li.k-hasnote .ft{text-decoration:none;color:var(--fg)}
.done-fold{margin:8px 0 2px;padding:6px 10px;border:1px dashed var(--line);border-radius:8px;background:rgba(128,128,128,.04)}
.done-fold>summary{cursor:pointer;font-size:13px;color:var(--muted);user-select:none}
.done-fold>summary::before{content:"▸ ";margin-right:2px}
.done-fold[open]>summary::before{content:"▾ "}
.done-fold>ol,.done-fold>ul{margin:6px 0 0;padding-left:20px}
.done-fold>.card{margin:8px 0}
.row.k-read{border-color:var(--high)}
.carry{border-left:4px solid var(--owner)}
.box li{margin:4px 0}.box li .st{margin-left:6px}
.tp{font-size:12px;padding:1px 8px;border-radius:999px;background:var(--consult-bg);color:var(--consult);text-decoration:none}
.threads{margin-top:8px}.topic{background:var(--card);border:1px solid var(--line);border-left:4px solid var(--consult);border-radius:10px;padding:12px 16px;margin:10px 0}
.topic h3{margin:0 0 4px;font-size:16px}.topic h3 small{color:var(--muted);font-weight:400}
.und{margin:4px 0 8px}.tl{margin:0 0 8px;padding-left:20px;font-size:14px}.tl li.now{font-weight:600}
.tl time{margin-right:4px}.follow ul{margin:4px 0;padding-left:20px}.follow li{margin:4px 0}
.follow li .st{margin-left:6px}.rel{font-size:13px;margin:6px 0}
.tmails{font-size:13px}.tmails summary{cursor:pointer;color:var(--muted)}.tmails ul{list-style:none;padding:0;margin:6px 0}
.tmails li{padding:2px 0;border-bottom:1px dashed var(--line)}.tmails time{margin-right:6px}
.lv{font-size:11px;padding:0 5px;border-radius:4px;background:var(--line);margin-right:6px}.lv.to{background:var(--internal-bg);color:var(--internal)}
.ol{font-size:12px;padding:1px 8px;border:1px solid var(--accent);border-radius:6px;text-decoration:none;white-space:nowrap}
.ol::before{content:"✉ "}.tmails li .st{margin-left:4px}.tmails li.k-read{background:var(--unknown-bg)}
mark.hl{background:#fde68a;color:inherit;border-radius:2px;cursor:pointer;padding:0 1px}
mark.hl[data-tag="疑問"],mark.hl[data-tag="待確認"]{background:#bfdbfe}mark.hl[data-tag="更正"]{background:#fecaca}mark.hl[data-tag="重要"]{background:#fdba74}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]) mark.hl{background:#713f12}:root:not([data-theme="light"]) mark.hl[data-tag="疑問"],:root:not([data-theme="light"]) mark.hl[data-tag="待確認"]{background:#1e3a8a}:root:not([data-theme="light"]) mark.hl[data-tag="更正"]{background:#7f1d1d}:root:not([data-theme="light"]) mark.hl[data-tag="重要"]{background:#7c2d12}}
mark.hl.flash{outline:3px solid var(--accent)}
.hlpop{position:absolute;z-index:20;width:min(380px,calc(100vw - 16px));background:var(--card);color:var(--fg);border:1px solid var(--line);border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.2);padding:10px 12px;font-size:14px}
.hlq{font-weight:600;overflow-wrap:anywhere}.hlctx{font-size:12px;margin:2px 0 6px;overflow-wrap:anywhere}
.hltags{display:flex;gap:4px;flex-wrap:wrap;margin-bottom:6px}.hltags button.on{background:var(--accent);border-color:var(--accent);color:#fff}
.hlpop textarea{width:100%;font:inherit;font-size:13px;padding:6px 8px;border:1px solid var(--line);border-radius:6px;background:var(--bg);color:var(--fg)}
.hlbtns{display:flex;gap:6px;justify-content:flex-end;margin-top:6px}.hlbtns .pri{background:var(--accent);border-color:var(--accent);color:#fff}
#hllist{padding-left:22px}#hllist li{margin:8px 0}.hln{margin:2px 0 0;padding:4px 8px;border-left:3px solid var(--accent);background:var(--bg);font-size:14px;white-space:pre-wrap}
#hlbtn b{font-weight:600}
.quiet summary h3{display:inline;font-size:15px;color:var(--muted);cursor:pointer}
main [id]{scroll-margin-top:var(--toph,180px)}
.jumpflash{outline:3px solid var(--accent);outline-offset:2px;border-radius:8px}
#backbtn{position:fixed;right:16px;bottom:20px;z-index:30;font-size:14px;padding:8px 14px;border-radius:999px;background:var(--accent);border-color:var(--accent);color:#fff;box-shadow:0 6px 18px rgba(0,0,0,.25);max-width:calc(100vw - 32px);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#exp{border-color:var(--accent);color:var(--accent)}#exp:disabled{opacity:.6;cursor:progress}
#expmsg{flex-basis:100%;font-size:12px;padding:4px 8px;border-radius:6px;background:var(--internal-bg);color:var(--internal);overflow-wrap:anywhere}
#expmsg.bad{background:var(--unknown-bg);color:var(--unknown)}
'@

$js = @'
const q=document.getElementById('q');
q.addEventListener('input',()=>{const t=q.value.trim().toLowerCase();
 document.querySelectorAll('[data-search]').forEach(e=>e.classList.toggle('hide',t&&!e.dataset.search.includes(t)));
 if(t){document.querySelectorAll('details.proj,details.layer2').forEach(d=>d.open=true);
  document.querySelectorAll('details.done-fold').forEach(d=>{if(d.querySelector('[data-search]:not(.hide)'))d.open=true;});}});
document.querySelectorAll('button[data-cmd]').forEach(b=>b.addEventListener('click',async()=>{
 try{await navigator.clipboard.writeText(b.dataset.cmd);b.textContent='已複製';}catch(e){prompt('複製這行到 PowerShell 執行',b.dataset.cmd);}
 setTimeout(()=>b.textContent='複製「開原信」指令',1500);}));
// ---------- 狀態：瀏覽器 localStorage＋knowledge\status.json 基準，取較新的 ----------
let S={};try{S=JSON.parse(localStorage.getItem('mailstate')||'{}')||{};}catch(e){S={};}
function mergeIn(items){for(const[k,v]of Object.entries(items||{})){if(!S[k]||(S[k].t||0)<(v.t||0))S[k]=v;}}
mergeIn((BASE||{}).items);
function save(){try{localStorage.setItem('mailstate',JSON.stringify(S));}catch(e){}}
function hasUserNote(k){
 const v=S[k];
 if(v&&v.n&&v.n.trim()&&!/^封存[（(]/.test(v.n.trim()))return true;
 for(const h of Object.values(S)){if(h&&h.kind==='hl'&&!h.del&&h.key===k)return true;}
 return false;}
const foldGroups=[];
function initFolds(){
 const addList=(listEl,tag)=>{if(!listEl)return;
  const items=[...listEl.children].filter(el=>el.matches('li[data-k]'));if(!items.length)return;
  items.forEach((el,i)=>el.dataset.ord=i);
  const det=document.createElement('details');det.className='done-fold';det.hidden=true;
  const sum=document.createElement('summary');const inner=document.createElement(tag);
  det.append(sum,inner);listEl.after(det);
  foldGroups.push({activeBox:listEl,det,sum,inner,items,isCard:false});};
 document.querySelectorAll('.todo>ol,.carry>ol').forEach(el=>addList(el,'ol'));
 document.querySelectorAll('.follow>ul').forEach(el=>addList(el,'ul'));
 document.querySelectorAll('.proj').forEach(proj=>{
  const items=[...proj.children].filter(el=>el.matches('.card[data-k]'));if(!items.length)return;
  items.forEach((el,i)=>el.dataset.ord=i);
  const det=document.createElement('details');det.className='done-fold';det.hidden=true;
  const sum=document.createElement('summary');det.append(sum);proj.append(det);
  foldGroups.push({activeBox:proj,det,sum,inner:det,items,isCard:true});});}
initFolds();
function foldAll(){
 const show=document.getElementById('showdone').checked;
 for(const g of foldGroups){
  let folded=0;
  for(const el of g.items){
   const k=el.dataset.k,s=(S[k]||{}).s||'',hn=hasUserNote(k);
   el.classList.toggle('k-hasnote',hn);
   const shouldFold=(s==='done'||s==='skip')&&!hn;
   if(shouldFold){folded++;g.inner.appendChild(el);}
   else if(g.isCard){g.activeBox.insertBefore(el,g.det);}
   else{g.activeBox.appendChild(el);}}
  g.det.hidden=(folded===0);
  if(folded>0){g.sum.textContent=`已收合：已完成／不需處理（${folded} 筆）`;if(show)g.det.open=true;}}}
function paint(){
 document.querySelectorAll('[data-k]').forEach(e=>{const s=(S[e.dataset.k]||{}).s||'';
  e.classList.remove('k-doing','k-done','k-skip','k-read');if(s)e.classList.add('k-'+s);});
 document.querySelectorAll('[data-ctl]').forEach(c=>{const v=S[c.dataset.ctl]||{};
  c.querySelectorAll('button[data-s]').forEach(b=>b.classList.toggle('on',v.s===b.dataset.s));
  const ta=c.querySelector('textarea');if(!ta)return;
  if(document.activeElement!==ta)ta.value=v.n||'';if(v.n)ta.hidden=false;
  c.querySelector('.nb').classList.toggle('on',!!v.n);});
 foldAll();
 const cnt=sel=>{const l=[...document.querySelectorAll(sel)];return[l.length,l.filter(e=>/k-(done|skip)/.test(e.className)).length];};
 const[a,ad]=cnt('.todo li[data-k]'),[c,cd]=cnt('.carry li[data-k]'),[f,fd]=cnt('.follow li[data-k]');
 document.getElementById('prog').textContent=`今日待處理 ${ad}/${a}・前幾天未結 ${c-cd}・主題待追蹤 ${fd}/${f}`;}
document.addEventListener('click',e=>{const b=e.target.closest('[data-ctl] button');if(!b)return;
 const c=b.closest('[data-ctl]'),k=c.dataset.ctl;
 if(b.classList.contains('nb')){const ta=c.querySelector('textarea');ta.hidden=!ta.hidden;if(!ta.hidden)ta.focus();return;}
 const cur=(S[k]||{}).s;S[k]=Object.assign({},S[k]||{},{s:cur===b.dataset.s?'':b.dataset.s,t:Date.now()});save();paint();});
document.addEventListener('input',e=>{const ta=e.target.closest('[data-ctl] textarea');if(!ta)return;
 const k=ta.closest('[data-ctl]').dataset.ctl;S[k]=Object.assign({},S[k]||{},{n:ta.value,t:Date.now()});save();});
document.addEventListener('focusout',e=>{if(e.target.matches('[data-ctl] textarea'))paint();});
document.getElementById('showdone').addEventListener('change',e=>{document.body.classList.toggle('showdone',e.target.checked);
 document.querySelectorAll('details.done-fold').forEach(d=>{if(!d.hidden)d.open=e.target.checked;});});
function dump(){const items={};for(const[k,v]of Object.entries(S)){if(v&&(v.s||v.n||v.kind))items[k]=v;}
 return JSON.stringify({exported:new Date().toISOString(),page:DAY,items},null,1);}
// 匯出狀態：直接寫進專案的 status-export 資料夾（File System Access API，只對這一頁有效，不動瀏覽器預設下載路徑）。
// 第一次會請你選資料夾，資料夾 handle 存在 IndexedDB；Shift+按 可重選。瀏覽器不支援或取消時才退回一般下載。
// 2026-11-24 修正：以前按下去先等 IndexedDB 再要權限，等待中瀏覽器的「使用者點擊」授權會過期或卡住，按鈕看起來沒反應。
// 現在：資料夾 handle 在頁面載入時先讀好（有逾時），按下立刻顯示「匯出中…」，每一步都有逾時，失敗一律退回下載，並在按鈕旁留下明確訊息。
const withTO=(p,ms)=>Promise.race([p,new Promise((_,ng)=>setTimeout(()=>ng(new Error('逾時')),ms))]);
function hdb(){return new Promise((ok,ng)=>{const r=indexedDB.open('mailexport',1);r.onupgradeneeded=()=>r.result.createObjectStore('h');r.onsuccess=()=>ok(r.result);r.onerror=()=>ng(r.error);r.onblocked=()=>ng(new Error('IndexedDB blocked'));});}
async function hget(){const db=await hdb();return new Promise(ok=>{const q=db.transaction('h').objectStore('h').get('dir');q.onsuccess=()=>ok(q.result||null);q.onerror=()=>ok(null);});}
async function hput(v){const db=await hdb();return new Promise(ok=>{const t=db.transaction('h','readwrite');t.objectStore('h').put(v,'dir');t.oncomplete=ok;t.onerror=ok;});}
let expDir=null;withTO(hget(),1500).then(d=>{expDir=d;}).catch(()=>{});
const expBtn=document.getElementById('exp'),expMsg=document.getElementById('expmsg');
function expSay(t,bad){expMsg.textContent=t;expMsg.classList.toggle('bad',!!bad);expMsg.hidden=false;clearTimeout(expSay.h);expSay.h=setTimeout(()=>expMsg.hidden=true,12000);}
function expDownload(name,why){
 try{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([dump()],{type:'application/json'}));a.download=name;document.body.appendChild(a);a.click();a.remove();
  expSay('已下載到「下載」資料夾：'+name+(why?'（'+why+'）':''));}
 catch(err){expSay('匯出失敗：'+(err&&err.message||err)+'。請改按「複製狀態」貼給 Claude。',true);}}
// 2026-11-25 再修：按鈕仍會卡在「匯出中…」（requestPermission 跳出的權限列不明顯、又沒有逾時）。
// 現在一般按下「不再跳任何權限詢問」：資料夾權限本來就是 granted 才直接寫入，否則立刻改下載；
// 只有 Shift+按 才重選資料夾（唯一會詢問的路徑）。另有 8 秒總看門狗：任何一步卡住就改下載並恢復按鈕。
let expBusy=false;
expBtn.addEventListener('click',async e=>{
 if(expBusy)return;expBusy=true;expBtn.textContent='匯出中…';
 const d=new Date(),p=n=>String(n).padStart(2,'0');
 const name=`mail-status_${d.getFullYear()}${p(d.getMonth()+1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}.json`;
 let finished=false;
 const finish=()=>{if(finished)return false;finished=true;clearTimeout(dog);expBusy=false;expBtn.textContent='匯出狀態';return true;};
 const fallback=why=>{if(finish())expDownload(name,why);};
 const dog=setTimeout(()=>fallback('資料夾寫入逾時'),8000);
 try{
  if(!window.showDirectoryPicker){fallback('瀏覽器不支援直接寫入資料夾');return;}
  let dir=null;
  if(e.shiftKey){
   try{dir=await showDirectoryPicker({id:'mailexport',mode:'readwrite',startIn:'desktop'});}
   catch(err){if(err&&err.name==='AbortError'){if(finish())expSay('已取消選資料夾，沒有匯出。');return;}
    fallback('無法開啟資料夾選擇');return;}
   expDir=dir;withTO(hput(dir),1500).catch(()=>{});
  }else{
   if(!expDir){try{expDir=await withTO(hget(),1500);}catch(err){}}
   if(expDir){let perm='denied';try{perm=await withTO(expDir.queryPermission({mode:'readwrite'}),1500);}catch(err){}
    if(perm==='granted')dir=expDir;}
   if(!dir){fallback(expDir?'資料夾需重新授權：Shift+按一下可重選':'尚未選資料夾：Shift+按一下可選 status-export');return;}
  }
  const fh=await withTO(dir.getFileHandle(name,{create:true}),3000),w=await withTO(fh.createWritable(),3000);
  await withTO(w.write(dump()),3000);await withTO(w.close(),3000);
  if(finish())expSay(`已存到 ${dir.name}\\${name}`+(dir.name==='status-export'?'':'（建議改存 OUTLOOK\\status-export：Shift+按一下可重選）'));}
 catch(err){console.log('寫入資料夾失敗，改用下載',err);fallback('寫入資料夾失敗：'+(err&&err.message||err));}});
document.getElementById('cpy').addEventListener('click',async e=>{const b=e.target;
 try{await navigator.clipboard.writeText(dump());b.textContent='已複製，貼回給 Claude';}catch(err){b.textContent='複製失敗，請改用匯出';}
 setTimeout(()=>b.textContent='複製狀態',2500);});
document.getElementById('imp').addEventListener('change',async e=>{const f=e.target.files[0];if(!f)return;
 try{mergeIn(JSON.parse(await f.text()).items);save();paint();paintHL();}catch(err){console.log('匯入失敗',err);}});
// ---------- 反白註記：選取文字 → 跳出註記框，存成 hl/<id>，連同所在信件／主題與前後文 ----------
const HLTAGS=['重要','疑問','待確認','更正'];
const pop=document.createElement('div');pop.className='hlpop';pop.hidden=true;
pop.innerHTML='<div class="hlq"></div><div class="hlctx muted"></div><div class="hltags">'+HLTAGS.map(t=>'<button data-tag="'+t+'">'+t+'</button>').join('')+
 '</div><textarea rows="3" placeholder="這段文字的註記、疑問或更正…"></textarea><div class="hlbtns"><button data-act="save" class="pri">儲存</button><button data-act="del">刪除</button><button data-act="cancel">取消</button></div>';
document.body.appendChild(pop);
const popTa=pop.querySelector('textarea');let draft=null;
const byKey=k=>k.startsWith('#')?[document.getElementById(k.slice(1))].filter(Boolean):[...document.querySelectorAll('[data-k="'+CSS.escape(k)+'"]')];
function ctxOf(node){const el=node.nodeType===1?node:node.parentElement;
 const c=el.closest('[data-k],.topic,section.box')||el.closest('main');
 const key=c.dataset.k||(c.id?'#'+c.id:'#main');
 const h=c.querySelector('h3,h2');let label=h?h.textContent.trim():'';
 if(c.matches('li')){const a=c.querySelector('a');label=(a||c).textContent.trim();}
 const tp=c.closest('.topic');if(tp&&tp!==c)label=tp.querySelector('h3').textContent.trim()+' › '+label;
 return{c,key,label:label.slice(0,160)};}
function blockOf(node,c){const el=node.nodeType===1?node:node.parentElement;const k=el.closest('p,li,h2,h3,td,.hln');return k&&c.contains(k)?k:c;}
function aroundOf(c,q){const t=c.textContent.replace(/\s+/g,' '),qq=q.replace(/\s+/g,' '),i=t.indexOf(qq);return i<0?'':t.slice(Math.max(0,i-80),i+qq.length+80);}
function wrap(c,q,id,tag){
 const w=document.createTreeWalker(c,NodeFilter.SHOW_TEXT,{acceptNode:n=>n.parentElement.closest('textarea,button,script,style,.hlpop')?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_ACCEPT});
 const ns=[];let full='',n;while((n=w.nextNode())){ns.push([n,full.length]);full+=n.data;}
 const s=full.indexOf(q);if(s<0)return false;const e=s+q.length;
 for(const[n,o]of ns){const a=Math.max(s,o),b=Math.min(e,o+n.data.length);if(a>=b)continue;
  let t=n;if(a>o)t=t.splitText(a-o);if(b-a<t.data.length)t.splitText(b-a);
  const m=document.createElement('mark');m.className='hl';m.dataset.hl=id;if(tag)m.dataset.tag=tag;
  t.parentNode.insertBefore(m,t);m.appendChild(t);}
 return true;}
function hlItems(){return Object.entries(S).filter(([k,v])=>v&&v.kind==='hl'&&!v.del).sort((a,b)=>(a[1].c||a[1].t)-(b[1].c||b[1].t));}
function paintHL(){
 document.querySelectorAll('mark.hl[data-hl]').forEach(m=>{const p=m.parentNode;m.replaceWith(...m.childNodes);p.normalize();});
 const list=document.getElementById('hllist');list.textContent='';
 for(const[id,v]of hlItems()){
  const els=byKey(v.key);const first=els[v.idx]||els[0];let ok=false;
  for(const el of(first?[first,...els.filter(x=>x!==first)]:[])){if(wrap(el,v.q,id,v.tag)){ok=true;break;}}
  const li=document.createElement('li');const mk=document.createElement('mark');mk.className='hl';if(v.tag)mk.dataset.tag=v.tag;
  mk.textContent=v.q.length>120?v.q.slice(0,120)+'…':v.q;li.append(mk);
  const meta=document.createElement('span');meta.className='muted';
  meta.textContent=' — '+(v.label||v.key)+(v.tag?'・'+v.tag:'')+(v.page&&v.page!==DAY?'・'+v.page+' 頁':'')+(ok?'':'（原文已不在本頁）');li.append(meta);
  if(v.n){const d=document.createElement('div');d.className='hln';d.textContent=v.n;li.append(d);}
  if(ok){const a=document.createElement('a');a.href='#';a.textContent='跳到';a.className='hlgo';a.dataset.go=id;li.append(' ',a);}
  list.append(li);}
 document.getElementById('hlcnt').textContent=hlItems().length;}
function openPop(rect){
 pop.querySelector('.hlq').textContent='「'+(draft.q.length>160?draft.q.slice(0,160)+'…':draft.q)+'」';
 pop.querySelector('.hlctx').textContent=draft.label||draft.key;
 pop.querySelectorAll('[data-tag]').forEach(b=>b.classList.toggle('on',b.dataset.tag===draft.tag));
 pop.querySelector('[data-act="del"]').hidden=!!draft.isNew;popTa.value=draft.n||'';pop.hidden=false;
 const w=pop.offsetWidth;pop.style.left=Math.max(8,Math.min(rect.left+scrollX,scrollX+innerWidth-w-8))+'px';
 pop.style.top=(rect.bottom+scrollY+8)+'px';popTa.focus();}
function closePop(){pop.hidden=true;draft=null;}
function onSelect(e){
 if(e.target.closest('.hlpop,textarea,input,button,.top,mark.hl'))return;
 setTimeout(()=>{const sel=getSelection();if(!sel.rangeCount||sel.isCollapsed)return;
  const q=sel.toString().trim();if(q.length<2)return;
  const r=sel.getRangeAt(0);if(!document.querySelector('main').contains(r.commonAncestorContainer))return;
  const ctx=ctxOf(r.commonAncestorContainer);
  draft={id:'hl/'+Date.now().toString(36),q,key:ctx.key,idx:Math.max(0,byKey(ctx.key).indexOf(ctx.c)),label:ctx.label,around:aroundOf(blockOf(r.commonAncestorContainer,ctx.c),q),tag:'',n:'',isNew:true};
  openPop(r.getBoundingClientRect());},10);}
document.addEventListener('mouseup',onSelect);document.addEventListener('touchend',onSelect);
document.addEventListener('mousedown',e=>{if(!pop.hidden&&!e.target.closest('.hlpop'))closePop();});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!pop.hidden)closePop();});
document.addEventListener('click',e=>{
 const m=e.target.closest('main mark.hl[data-hl]');
 if(m){const id=m.dataset.hl;draft=Object.assign({id},S[id],{isNew:false});openPop(m.getBoundingClientRect());return;}
 const g=e.target.closest('a.hlgo');
 if(g){e.preventDefault();const t=document.querySelector('main mark.hl[data-hl="'+CSS.escape(g.dataset.go)+'"]');
  if(t)jumpTo(t,g);}});
pop.addEventListener('click',e=>{const b=e.target.closest('button');if(!b||!draft)return;
 if(b.dataset.tag){draft.tag=draft.tag===b.dataset.tag?'':b.dataset.tag;pop.querySelectorAll('[data-tag]').forEach(x=>x.classList.toggle('on',x.dataset.tag===draft.tag));return;}
 const id=draft.id;
 if(b.dataset.act==='save'){const{isNew,id:_,...v}=draft;S[id]=Object.assign(v,{kind:'hl',n:popTa.value,page:v.page||DAY,c:v.c||Date.now(),t:Date.now()});}
 else if(b.dataset.act==='del'){S[id]=Object.assign({},S[id],{del:true,t:Date.now()});}
 else{closePop();return;}
 save();closePop();getSelection().removeAllRanges();paintHL();foldAll();});
document.getElementById('hlbtn').addEventListener('click',()=>{const b=document.getElementById('hlbox');b.hidden=!b.hidden;if(!b.hidden)b.scrollIntoView({block:'nearest'});});
// ---------- 頁內跳轉：點清單跳到下方詳細時記住出發點，右下角「↩ 回到…」一鍵回原來的查驗區塊（瀏覽器「上一頁」也可以） ----------
const topEl=document.querySelector('.top');
function setTopH(){document.documentElement.style.setProperty('--toph',(topEl?topEl.offsetHeight:0)+12+'px');}
setTopH();addEventListener('resize',setTopH);
const jumpStack=[];
const backBtn=document.createElement('button');backBtn.id='backbtn';backBtn.hidden=true;document.body.appendChild(backBtn);
function flash(el){el.classList.remove('jumpflash');void el.offsetWidth;el.classList.add('jumpflash');setTimeout(()=>el.classList.remove('jumpflash'),1800);}
function openTo(el){for(let d=el.closest('details');d;d=d.parentElement&&d.parentElement.closest('details'))d.open=true;}
function originOf(a){return a.closest('li,article,.topic,.row,section.box')||a;}
function originLabel(o){const s=o.closest('section.box,.topic,details,article');const h=s&&s.querySelector('h2,h3');return h?h.textContent.replace(/\s+/g,' ').replace(/^[▸▾]\s*/,'').trim().slice(0,24):'剛才的位置';}
function paintBack(){const top=jumpStack[jumpStack.length-1];backBtn.hidden=!top;if(top)backBtn.textContent='↩ 回到「'+top.label+'」'+(jumpStack.length>1?' ('+jumpStack.length+')':'');}
function jumpTo(t,from){
 if(from){const o=originOf(from),it={el:o,label:originLabel(o),h:false};jumpStack.push(it);try{history.pushState({jump:jumpStack.length},'');it.h=true;}catch(_){}}
 openTo(t);setTopH();t.scrollIntoView({behavior:'smooth',block:t.matches('mark')?'center':'start'});flash(t);paintBack();}
function goBack(){const o=jumpStack.pop();paintBack();if(!o||!o.el.isConnected)return;openTo(o.el);o.el.scrollIntoView({behavior:'smooth',block:'center'});flash(o.el);}
backBtn.addEventListener('click',()=>{const top=jumpStack[jumpStack.length-1];if(!top)return;if(top.h)history.back();else goBack();});
addEventListener('popstate',()=>{if(jumpStack.length)goBack();});
document.addEventListener('click',e=>{
 const a=e.target.closest('main a[href^="#"]');if(!a||a.classList.contains('hlgo')||e.ctrlKey||e.metaKey||e.shiftKey)return;
 const id=decodeURIComponent(a.getAttribute('href').slice(1));if(!id)return;
 const t=document.getElementById(id);if(!t)return;
 e.preventDefault();jumpTo(t,a);});
paint();paintHL();
'@

$html = '<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' +
    (Enc-Html $pageTitle) + '</title><style>' + $css + '</style></head><body><main>' + $body.ToString() + '</main><script>' +
    'const BASE=' + ($statusRaw -replace '</', '<\/') + ';const DAY="' + $day + '";' + $js + '</script></body></html>'

$out = Join-Path $outDir "$day.html"
[IO.File]::WriteAllText($out, $html, $Utf8NoBom)
Write-Host "輸出：$out"
Write-Host "第一層 $($L1.Count) 封（已註記 $annotated），待處理 $($actions.Count)，第二層 $($L2.Count) 封"
$missing = @($L1 | Where-Object { -not $_.Ann -and -not ($_.Projects -contains '_系統通知') })
if ($missing.Count) { Write-Host "第一層尚未註記：" -ForegroundColor Yellow; $missing | ForEach-Object { Write-Host "  $($_.File)" } }
