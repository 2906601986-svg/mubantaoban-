[CmdletBinding()]
param(
    [int]$DurationMinutes = -1,
    [switch]$NoPause
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptArchive = $PSScriptRoot
$developmentPackage = Join-Path $scriptArchive '开发包'
$outputFolder = Join-Path $scriptArchive '输出'
$releaseArchiveRoot = Join-Path $scriptArchive '发行记录'

if (-not (Test-Path -LiteralPath $developmentPackage -PathType Container)) {
    throw '未找到“开发包”。此发行工具只能用于对应独立脚本源档。'
}
foreach ($folderName in @('模板','表格','图片素材')) {
    if (-not (Test-Path -LiteralPath (Join-Path $developmentPackage $folderName) -PathType Container)) {
        throw "开发包缺少 [$folderName] 目录。"
    }
}

Write-Host ''
Write-Host 'REPLACE / 独立脚本受限安装包发行' -ForegroundColor Cyan
Write-Host '本工具只会发行当前独立脚本，不会读取其它脚本。'
Write-Host '可输入：0 = 永久，5 = 5 分钟，60 = 60 分钟，180 = 180 分钟。'
$minutes = $DurationMinutes
if ($minutes -lt 0) {
    $answer = Read-Host '请输入接收方首次启动后可使用的分钟数'
    if (-not [int]::TryParse($answer, [ref]$minutes) -or $minutes -lt 0) { throw '请输入 0 或正整数分钟数。' }
}

$label = if ($minutes -eq 0) { '永久' } else { "${minutes}分钟" }
$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$safeName = Split-Path -Leaf $scriptArchive
$workRoot = Join-Path ([IO.Path]::GetTempPath()) ('ReplaceBatchRelease_' + [guid]::NewGuid().ToString('N'))
$stagedPackage = Join-Path $workRoot 'REPLACE_PS批量替换'
$zipPath = Join-Path $outputFolder ("REPLACE_PS批量替换_{0}_离线版_{1}_{2}.zip" -f $safeName, $label, $timestamp)

try {
    New-Item -ItemType Directory -Path $workRoot, $outputFolder, $releaseArchiveRoot -Force | Out-Null
    Copy-Item -LiteralPath $developmentPackage -Destination $stagedPackage -Recurse -Force
    foreach ($relative in @('Program\配置\.replace-runtime-state.json','Program\配置\photoshop-connection.json','Program\配置\access-cycle.json','Program\配置\app-file-paths.json')) {
        $item = Join-Path $stagedPackage $relative
        if (Test-Path -LiteralPath $item) { Remove-Item -LiteralPath $item -Force }
    }
    $durationConfig = [ordered]@{
        schema = 'ReplaceBatchOfflineDurationV1'
        durationMinutes = $minutes
        description = if ($minutes -eq 0) { 'Permanent offline package.' } else { "Receiver may use this package for $minutes minutes after the first successful start." }
    }
    [IO.File]::WriteAllText((Join-Path $stagedPackage 'Program\配置\发行期限.json'), ($durationConfig | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($true)))
    $notice = @('REPLACE / PS Batch Tool','',"This offline package is valid for: $label",'The timer starts after the recipient first successfully launches the tool.','After the limit is reached, the tool will not start.') -join [Environment]::NewLine
    [IO.File]::WriteAllText((Join-Path $stagedPackage '使用期限.txt'), $notice, (New-Object Text.UTF8Encoding($true)))
    Compress-Archive -LiteralPath $stagedPackage -DestinationPath $zipPath -CompressionLevel Optimal

    $releaseRecord = Join-Path $releaseArchiveRoot $timestamp
    New-Item -ItemType Directory -Path $releaseRecord -Force | Out-Null
    Copy-Item -LiteralPath $developmentPackage -Destination (Join-Path $releaseRecord '开发包快照') -Recurse -Force
    Copy-Item -LiteralPath $zipPath -Destination (Join-Path $releaseRecord ([IO.Path]::GetFileName($zipPath))) -Force
    $record = @('独立脚本发行记录',('生成时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),('使用期限：' + $label),'','开发包快照和安装包 ZIP 已保存于此。') -join [Environment]::NewLine
    [IO.File]::WriteAllText((Join-Path $releaseRecord '发行说明.txt'), $record, (New-Object Text.UTF8Encoding($true)))
    Write-Host "已生成：$zipPath" -ForegroundColor Green
    Write-Host "已存档：$releaseRecord" -ForegroundColor Cyan
}
finally {
    if (Test-Path -LiteralPath $workRoot) { Remove-Item -LiteralPath $workRoot -Recurse -Force }
}

if (-not $NoPause) { Read-Host '按 Enter 关闭' }
