<#
.SYNOPSIS
  把閱讀頁「匯出狀態」下載的 mail-status_*.json 合併進 knowledge\status.json（每筆取時間較新者），
  並列出這次有變動的項目，方便帶回給 Claude 迭代更新知識。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Import-Status.ps1
  不給 -Path 時，取專案 status-export 資料夾與「下載」資料夾中最新的 mail-status_*.json。
#>
param(
    [string]$Path
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$statFile = Join-Path $root 'knowledge\status.json'
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

if (-not $Path) {
    $dirs = @((Join-Path $root 'status-export'), $root, (Join-Path $env:USERPROFILE 'Downloads'))
    $f = $dirs | ForEach-Object { Get-ChildItem $_ -Filter 'mail-status_*.json' -ErrorAction SilentlyContinue } |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $f) { throw "在 $($dirs -join '、') 找不到 mail-status_*.json，請先在閱讀頁按「匯出狀態」" }
    $Path = $f.FullName
}
Write-Host "匯入：$Path"

$in = [IO.File]::ReadAllText($Path, $Utf8NoBom) | ConvertFrom-Json
$cur = if (Test-Path $statFile) { [IO.File]::ReadAllText($statFile, $Utf8NoBom) | ConvertFrom-Json } else { $null }

$items = [ordered]@{}
if ($cur) { foreach ($p in $cur.items.PSObject.Properties) { $items[$p.Name] = $p.Value } }

$label = @{ 'doing' = '進行中'; 'done' = '完成'; 'skip' = '不需處理'; 'read' = '請細讀'; '' = '註記' }
$changed = @()
foreach ($p in $in.items.PSObject.Properties) {
    $old = $items[$p.Name]
    if ($old -and [double]$old.t -ge [double]$p.Value.t) { continue }
    $items[$p.Name] = $p.Value
    $changed += [pscustomobject]@{ Key = $p.Name; V = $p.Value }
}

$out = [ordered]@{ updated = (Get-Date).ToString('s'); items = $items }
[IO.File]::WriteAllText($statFile, ($out | ConvertTo-Json -Depth 5), $Utf8NoBom)

# 每筆變動轉成一行文字；反白註記（kind=hl）帶出原文、所在位置、前後文
function Format-Change($c) {
    $v = $c.V
    if ($v.kind -eq 'hl') {
        if ($v.del) { return "- [刪除反白] 「$($v.q)」（$($v.label)）" }
        $tag = if ($v.tag) { "・$($v.tag)" } else { '' }
        $line = "- [反白$tag] $($v.label)（$($v.key)，$($v.page) 頁）`n  原文：「$($v.q)」"
        if ($v.around) { $line += "`n  前後文：…$($v.around)…" }
        if ($v.n) { $line += "`n  註記：$($v.n)" }
        return $line
    }
    $s = $label[[string]$v.s]; if (-not $s) { $s = [string]$v.s }
    $n = if ($v.n) { "｜註記：$($v.n)" } else { '' }
    "- [$s] $($c.Key)$n"
}
$lines = @($changed | ForEach-Object { Format-Change $_ })

Write-Host "寫入：$statFile（共 $($items.Count) 筆，本次變動 $($changed.Count) 筆）"
$lines | ForEach-Object { Write-Host $_ }

# 變動紀錄：每次匯入附加一段，讓 agent 看得到每一輪補充了什麼
if ($lines.Count) {
    $log = Join-Path $root 'knowledge\status-log.md'
    $head = "`n## $((Get-Date).ToString('yyyy-MM-dd HH:mm')) 匯入 $(Split-Path $Path -Leaf)（$($lines.Count) 筆）`n"
    [IO.File]::AppendAllText($log, $head + ($lines -join "`n") + "`n", $Utf8NoBom)
    Write-Host "已附加到 $log"
}
