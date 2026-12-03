# 建立空的知識庫骨架（已存在的檔案不會覆寫）。第一次安裝或換電腦時執行一次。
$root = Split-Path $PSScriptRoot -Parent
$k = Join-Path $root 'knowledge'
New-Item -ItemType Directory -Force (Join-Path $k 'daily') | Out-Null
foreach ($d in 'mail','reports','status-export') { New-Item -ItemType Directory -Force (Join-Path $root $d) | Out-Null }
$today = (Get-Date).ToString('yyyy-MM-dd')
$files = [ordered]@{
  'threads.json'  = '{"asof":"' + $today + '","topics":{},"glossary":{}}'
  'status.json'   = '{"updated":"","items":{}}'
  'orgs.json'     = '{"units":{},"domains":{}}'
  'todo-next.md'  = "# 下次盤點待辦（$today 建立）`r`n"
  'status-log.md' = "# 狀態紀錄`r`n"
}
$utf8bom = New-Object System.Text.UTF8Encoding($true)
foreach ($name in $files.Keys) {
  $p = Join-Path $k $name
  if (Test-Path $p) { Write-Output ("保留既有：" + $name) }
  else { [IO.File]::WriteAllText($p, $files[$name], $utf8bom); Write-Output ("建立：" + $name) }
}
