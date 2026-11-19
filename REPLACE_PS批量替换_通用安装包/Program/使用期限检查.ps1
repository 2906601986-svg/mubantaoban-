[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$packageRoot = Split-Path -Parent $PSScriptRoot
$settingsFolder = Join-Path $PSScriptRoot '配置'
$configPath = Join-Path $settingsFolder '发行期限.json'
$statePath = Join-Path $settingsFolder '.replace-runtime-state.json'

function Get-NumberProperty {
    param([object]$Object, [string]$Name, [int]$Default)
    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    $value = 0
    if (-not [int]::TryParse([string]$property.Value, [ref]$value)) { return $Default }
    return $value
}

if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
    throw '缺少发行期限配置。请使用“设置使用期限.cmd”重新设置。'
}

$config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
$durationMinutes = Get-NumberProperty -Object $config -Name 'durationMinutes' -Default -1
if ($durationMinutes -lt 0) { throw '发行期限配置无效。请使用“设置使用期限.cmd”重新设置。' }

# 0 means permanent. No state is created, so a permanent package stays portable.
if ($durationMinutes -eq 0) { return }

New-Item -ItemType Directory -Path $settingsFolder -Force | Out-Null
$now = [DateTime]::UtcNow
$startedAt = $now
$lastSeen = $now

if (Test-Path -LiteralPath $statePath -PathType Leaf) {
    try {
        $state = Get-Content -LiteralPath $statePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $startedAt = [DateTime]::Parse([string]$state.startedAtUtc).ToUniversalTime()
        $lastSeen = [DateTime]::Parse([string]$state.lastSeenUtc).ToUniversalTime()
    }
    catch {
        throw '使用期限状态文件无法读取，脚本已停止启动。请重新发行该安装包。'
    }
}

# A meaningful rollback makes the local limit fail closed instead of extending it.
if ($now -lt $lastSeen.AddMinutes(-3)) {
    throw '检测到系统时间回退，脚本已停止启动。'
}

$expiresAt = $startedAt.AddMinutes($durationMinutes)
if ($now -ge $expiresAt) {
    throw ('本安装包的可用时间已结束（首次启动后 {0} 分钟）。' -f $durationMinutes)
}

$state = [ordered]@{
    schema = 'ReplaceBatchOfflineRuntimeStateV1'
    startedAtUtc = $startedAt.ToString('o')
    lastSeenUtc = $now.ToString('o')
    durationMinutes = $durationMinutes
    expiresAtUtc = $expiresAt.ToString('o')
}
[System.IO.File]::WriteAllText($statePath, ($state | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($true)))
