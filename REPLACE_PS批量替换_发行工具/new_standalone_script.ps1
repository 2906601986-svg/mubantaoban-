[CmdletBinding()]
param(
    [string]$ScriptName = '',
    [switch]$NoPause
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$toolRoot = $PSScriptRoot
$projectRoot = Split-Path -Parent $toolRoot
$masterPackage = Join-Path $projectRoot 'REPLACE_PS批量替换_通用安装包'
$archiveRoot = Join-Path $toolRoot '独立脚本存档'
$releaseTemplate = Join-Path $toolRoot '独立脚本发行模板.ps1'

function Get-SafeFolderName {
    param([string]$Name)
    $safe = ($Name -replace '[\\/:*?"<>|]', '-').Trim()
    if ([string]::IsNullOrWhiteSpace($safe)) { throw '独立脚本名称不能为空。' }
    return $safe
}

try {
    if (-not (Test-Path -LiteralPath $masterPackage -PathType Container)) {
        throw '未找到通用母包，无法创建独立脚本源档。'
    }
    if (-not (Test-Path -LiteralPath $releaseTemplate -PathType Leaf)) {
        throw '未找到独立脚本发行模板，无法创建独立脚本源档。'
    }
    if ([string]::IsNullOrWhiteSpace($ScriptName)) {
        $ScriptName = Read-Host '请输入新独立脚本名称'
    }
    $safeName = Get-SafeFolderName $ScriptName
    $scriptArchive = Join-Path $archiveRoot $safeName
    $developmentPackage = Join-Path $scriptArchive '开发包'
    if (Test-Path -LiteralPath $scriptArchive) {
        throw "独立脚本存档已存在：$scriptArchive。为保证每次新建都单独存档，请换一个新名称。"
    }

    New-Item -ItemType Directory -Path $archiveRoot -Force | Out-Null
    Copy-Item -LiteralPath $masterPackage -Destination $developmentPackage -Recurse -Force
    # A new script begins without another batch's templates, workbooks or images.
    foreach ($folderName in @('模板','表格','图片素材','替换完成文件','日志')) {
        $folder = Join-Path $developmentPackage $folderName
        Get-ChildItem -LiteralPath $folder -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    # CMD uses the active OEM code page and can corrupt a Chinese .ps1 filename.
    # Keep the visible Chinese filename, but point the double-click entry at an ASCII copy.
    Copy-Item -LiteralPath $releaseTemplate -Destination (Join-Path $scriptArchive '生成受限安装包.ps1') -Force
    Copy-Item -LiteralPath $releaseTemplate -Destination (Join-Path $scriptArchive 'build_limited_package.ps1') -Force
    $cmd = "@echo off`r`npowershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File `"%~dp0build_limited_package.ps1`"`r`npause`r`n"
    [IO.File]::WriteAllText((Join-Path $scriptArchive '生成受限安装包.cmd'), $cmd, (New-Object Text.UTF8Encoding($false)))
    $note = @(
        '# 独立脚本源档',
        '',
        ('脚本名称：' + $ScriptName),
        ('创建时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        '',
        '此开发包是从通用母包新建的独立副本。',
        '请仅在本目录的“模板、表格、图片素材”中写入此脚本所需文件。',
        '不会读取、覆盖或混入其他独立脚本的模板数据。',
        '模板保留提供时的原文件名；信息表命名为“模板原名 + 批量替换信息表.xlsx”。',
        '每轮生成会保存到“替换完成文件\\时间戳\\源文件”，不会覆盖旧结果。',
        '双击本目录的“生成受限安装包.cmd”即可直接发行当前脚本。',
        '每次发行会在本目录的“发行记录”保留对应 ZIP 和开发包快照。'
    ) -join [Environment]::NewLine
    [IO.File]::WriteAllText((Join-Path $scriptArchive '独立脚本说明.md'), $note, (New-Object Text.UTF8Encoding($true)))
    Write-Host "已创建独立脚本源档：$scriptArchive" -ForegroundColor Green
    Write-Host "请将本脚本的模板、表格和图片素材写入：$developmentPackage" -ForegroundColor Cyan
}
finally {
    if (-not $NoPause) { Read-Host '按 Enter 关闭' }
}
