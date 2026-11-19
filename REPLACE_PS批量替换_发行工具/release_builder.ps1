[CmdletBinding()]
param(
    [int]$DurationMinutes = -1,
    [string]$TemplatePackage = '',
    [switch]$NoPause
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$toolRoot = $PSScriptRoot
$projectRoot = Split-Path -Parent $toolRoot
$masterPackage = Join-Path $projectRoot 'REPLACE_PS批量替换_通用安装包'
$outputFolder = Join-Path $toolRoot '输出'
$templatePackageRoot = Join-Path $toolRoot '独立模板包'
$archiveRoot = Join-Path $toolRoot '独立脚本存档'

if (-not (Test-Path -LiteralPath $masterPackage -PathType Container)) {
    throw '未找到通用母包。请将发行工具与 REPLACE_PS批量替换_通用安装包 放在同一目录。'
}

Write-Host ''
Write-Host 'REPLACE / PS 批量处理工具 - 离线安装包发行' -ForegroundColor Cyan
Write-Host '此工具在本机生成最终 ZIP；接收方不需要也无法设置期限。'
Write-Host '每次只选择一套独立模板包；生成后的安装包不会带入其他模板。'

$availablePackages = [System.Collections.Generic.List[object]]::new()
if (Test-Path -LiteralPath $templatePackageRoot -PathType Container) {
    foreach ($item in @(Get-ChildItem -LiteralPath $templatePackageRoot -Directory | Sort-Object Name)) {
        if ((Test-Path -LiteralPath (Join-Path $item.FullName '模板') -PathType Container) -and (Test-Path -LiteralPath (Join-Path $item.FullName '表格') -PathType Container)) {
            [void]$availablePackages.Add([pscustomobject]@{ Name=$item.Name; DisplayName=('模板包 · ' + $item.Name); Kind='profile'; SourcePath=$item.FullName })
        }
    }
}
if (Test-Path -LiteralPath $archiveRoot -PathType Container) {
    foreach ($item in @(Get-ChildItem -LiteralPath $archiveRoot -Directory | Sort-Object Name)) {
        $developmentPackage = Join-Path $item.FullName '开发包'
        if ((Test-Path -LiteralPath (Join-Path $developmentPackage '模板') -PathType Container) -and (Test-Path -LiteralPath (Join-Path $developmentPackage '表格') -PathType Container)) {
            [void]$availablePackages.Add([pscustomobject]@{ Name=$item.Name; DisplayName=('独立脚本 · ' + $item.Name); Kind='standalone'; SourcePath=$developmentPackage })
        }
    }
}
if ($availablePackages.Count -eq 0) {
    throw '没有可发行的模板包或独立脚本源档。请先新建独立脚本源档，或建立模板包。'
}

$selectedPackage = $null
if (-not [string]::IsNullOrWhiteSpace($TemplatePackage)) {
    $selectedPackage = @($availablePackages | Where-Object { $_.Name -ieq $TemplatePackage }) | Select-Object -First 1
    if ($null -eq $selectedPackage) { throw "未找到独立脚本或模板包：$TemplatePackage" }
}
else {
    Write-Host ''
    Write-Host '请选择本次要发行的独立模板包：' -ForegroundColor Cyan
    for ($index = 0; $index -lt $availablePackages.Count; $index++) {
        Write-Host ('  [{0}] {1}' -f ($index + 1), $availablePackages[$index].DisplayName)
    }
    $choice = Read-Host '输入序号'
    $choiceNumber = 0
    if (-not [int]::TryParse($choice, [ref]$choiceNumber) -or $choiceNumber -lt 1 -or $choiceNumber -gt $availablePackages.Count) {
        throw '模板包选择无效。'
    }
    $selectedPackage = $availablePackages[$choiceNumber - 1]
}
Write-Host ('本次发行来源：' + $selectedPackage.DisplayName) -ForegroundColor Green

Write-Host '可输入：0 = 永久，5 = 5 分钟，60 = 60 分钟，180 = 180 分钟。'
$minutes = $DurationMinutes
if ($minutes -lt 0) {
    $answer = Read-Host '请输入接收方首次启动后可使用的分钟数'
    if (-not [int]::TryParse($answer, [ref]$minutes) -or $minutes -lt 0) {
        throw '请输入 0 或正整数分钟数。'
    }
}

$label = if ($minutes -eq 0) { '永久' } else { "${minutes}分钟" }
$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$workRoot = Join-Path ([IO.Path]::GetTempPath()) ('ReplaceBatchRelease_' + [guid]::NewGuid().ToString('N'))
$stagedPackage = Join-Path $workRoot 'REPLACE_PS批量替换'
$safePackageName = ($selectedPackage.Name -replace '[\\/:*?"<>|]', '-').Trim()
$zipPath = Join-Path $outputFolder ("REPLACE_PS批量替换_{0}_离线版_{1}_{2}.zip" -f $safePackageName, $label, $timestamp)

try {
    New-Item -ItemType Directory -Path $workRoot, $outputFolder -Force | Out-Null
    if ($selectedPackage.Kind -eq 'standalone') {
        # Standalone source archives carry their own runtime copy. This allows
        # later code or variable changes without changing any other script.
        Copy-Item -LiteralPath $selectedPackage.SourcePath -Destination $stagedPackage -Recurse -Force
    }
    else {
        Copy-Item -LiteralPath $masterPackage -Destination $stagedPackage -Recurse -Force
        # A profile-based recipient package contains exactly one template package.
        foreach ($folderName in @('模板', '表格', '图片素材')) {
            $destinationFolder = Join-Path $stagedPackage $folderName
            Get-ChildItem -LiteralPath $destinationFolder -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
            $sourceFolder = Join-Path $selectedPackage.SourcePath $folderName
            if (Test-Path -LiteralPath $sourceFolder -PathType Container) {
                Get-ChildItem -LiteralPath $sourceFolder -Force | ForEach-Object {
                    Copy-Item -LiteralPath $_.FullName -Destination $destinationFolder -Recurse -Force
                }
            }
        }
    }

    # The receiver gets a fixed package: remove the issuer-only setting tool
    # and any old runtime or machine-specific connection state.
    foreach ($relative in @('Program\配置\.replace-runtime-state.json','Program\配置\photoshop-connection.json','Program\配置\access-cycle.json','Program\配置\app-file-paths.json')) {
        $item = Join-Path $stagedPackage $relative
        if (Test-Path -LiteralPath $item) { Remove-Item -LiteralPath $item -Force }
    }

    $durationConfig = [ordered]@{
        schema = 'ReplaceBatchOfflineDurationV1'
        durationMinutes = $minutes
        description = if ($minutes -eq 0) { 'Permanent offline package.' } else { "Receiver may use this package for $minutes minutes after the first successful start." }
    }
    $configPath = Join-Path $stagedPackage 'Program\配置\发行期限.json'
    [IO.File]::WriteAllText($configPath, ($durationConfig | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($true)))

    $durationNotice = @(
        'REPLACE / PS Batch Tool',
        '',
        "This offline package is valid for: $label",
        'The timer starts after the recipient first successfully launches the tool.',
        'After the limit is reached, the tool will not start.'
    ) -join [Environment]::NewLine
    [IO.File]::WriteAllText((Join-Path $stagedPackage '使用期限.txt'), $durationNotice, (New-Object Text.UTF8Encoding($true)))

    $readmePath = Join-Path $stagedPackage '使用说明.md'
    if (Test-Path -LiteralPath $readmePath) {
        $readme = [IO.File]::ReadAllText($readmePath)
        $readme = $readme -replace '(?s)## 发行使用期限.*?(?=\r?\n## |\z)', ("## 本安装包使用期限`r`n`r`n此包已由发行方设置为：**$label**。有效期从首次成功启动后开始计算，到期后不能启动。`r`n`r`n")
        $readme = "# 独立模板安装包`r`n`r`n本安装包仅包含模板包：**$($selectedPackage.Name)**。`r`n`r`n" + $readme
        [IO.File]::WriteAllText($readmePath, $readme, (New-Object Text.UTF8Encoding($true)))
    }

    Compress-Archive -LiteralPath $stagedPackage -DestinationPath $zipPath -CompressionLevel Optimal

    # Keep an immutable archive for every independently issued template. The
    # editable source package remains under 独立模板包; this dated snapshot is
    # for rollback, later field additions, and recreating the same installer.
    $archiveFolder = Join-Path (Join-Path $archiveRoot $safePackageName) $timestamp
    New-Item -ItemType Directory -Path $archiveFolder -Force | Out-Null
    Copy-Item -LiteralPath $selectedPackage.SourcePath -Destination (Join-Path $archiveFolder (if ($selectedPackage.Kind -eq 'standalone') { '开发包快照' } else { '模板包源文件' })) -Recurse -Force
    Copy-Item -LiteralPath $zipPath -Destination (Join-Path $archiveFolder ([System.IO.Path]::GetFileName($zipPath))) -Force
    $archiveNote = @(
        '独立脚本发行存档',
        ('独立脚本：' + $selectedPackage.Name),
        ('生成时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        ('使用期限：' + $label),
        '',
        '源文件快照：后续可据此修改模板、表格、素材或脚本逻辑，再重新发行。',
        '安装包 ZIP：此版本可用于回退或重新发送。'
    ) -join [Environment]::NewLine
    [IO.File]::WriteAllText((Join-Path $archiveFolder '发行说明.txt'), $archiveNote, (New-Object Text.UTF8Encoding($true)))
    Write-Host ''
    Write-Host "已生成最终可发送包：$zipPath" -ForegroundColor Green
    Write-Host "有效期：$label（从对方首次成功启动开始）" -ForegroundColor Green
    Write-Host '该 ZIP 内不含“设置使用期限”工具。' -ForegroundColor Yellow
    Write-Host "已保存独立脚本存档：$archiveFolder" -ForegroundColor Cyan
}
finally {
    if (Test-Path -LiteralPath $workRoot) { Remove-Item -LiteralPath $workRoot -Recurse -Force }
}

if (-not $NoPause) { Read-Host '按 Enter 关闭' }
