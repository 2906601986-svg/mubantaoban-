[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$packageRoot = Split-Path -Parent $PSScriptRoot
$shortcutPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'REPLACE PS Batch Tool.lnk'
$launcher = Join-Path $packageRoot '启动便携版.cmd'
$icon = Join-Path $packageRoot 'Program\启动资源\ReplaceBatch.ico'

if (-not (Test-Path -LiteralPath $launcher -PathType Leaf)) { throw 'Launcher is missing.' }
$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = $launcher
$shortcut.WorkingDirectory = $packageRoot
if (Test-Path -LiteralPath $icon) { $shortcut.IconLocation = $icon }
$shortcut.Description = 'REPLACE PS Batch Tool'
$shortcut.Save()
Write-Host "Desktop shortcut created: $shortcutPath" -ForegroundColor Green
Read-Host 'Press Enter to close'
