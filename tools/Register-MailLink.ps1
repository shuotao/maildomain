<#
.SYNOPSIS
  在目前使用者（HKCU，不需系統管理員）註冊 maillink: 連結，讓閱讀頁點一下就在 Outlook 開原信。
  -Uninstall 移除。瀏覽器第一次點時會詢問是否開啟，可勾「一律允許」。
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tools\Register-MailLink.ps1
#>
param([switch]$Uninstall)

$key = 'HKCU:\Software\Classes\maillink'
if ($Uninstall) {
    Remove-Item $key -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host '已移除 maillink: 連結'
    return
}
$script = Join-Path $PSScriptRoot 'Open-OutlookMail.ps1'
$cmd = 'powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $script + '" -Url "%1"'
New-Item -Path "$key\shell\open\command" -Force | Out-Null
Set-ItemProperty -Path $key -Name '(default)' -Value 'URL:Outlook 原信'
Set-ItemProperty -Path $key -Name 'URL Protocol' -Value ''
Set-ItemProperty -Path "$key\shell\open\command" -Name '(default)' -Value $cmd
Write-Host "已註冊 maillink: → $cmd"
