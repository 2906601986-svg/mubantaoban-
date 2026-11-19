[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot '配置\画板任务_测试.json'),
    [switch]$PlanOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$maxArtboardsPerFile = 20
$artboardsPerRow = 5
$script:progressPath = ''

function Set-RunFailureProgress {
    param([string]$Message)

    if ([string]::IsNullOrWhiteSpace($script:progressPath)) { return }
    try {
        $lines = @(
            'status=失败',
            'stage=' + (($Message -replace '[\r\n=]', ' ').Trim()),
            'current=0',
            'total=0',
            'artboardName=',
            'fileName=',
            'fileRange=',
            'psbIndex=0',
            'psbTotal=0',
            'overallCurrent=0',
            'overallTotal=0',
            'updatedAt=' + (Get-Date).ToString('o')
        )
        [System.IO.File]::WriteAllLines($script:progressPath, $lines, (New-Object System.Text.UTF8Encoding($true)))
    }
    catch { }
}

trap {
    Set-RunFailureProgress -Message $_.Exception.Message
    throw
}

function Resolve-LocalPath {
    param([string]$Path, [string]$BaseDirectory)
    if ([System.IO.Path]::IsPathRooted($Path)) { return [System.IO.Path]::GetFullPath($Path) }
    return [System.IO.Path]::GetFullPath((Join-Path $BaseDirectory $Path))
}

function Require-Text {
    param($Object, [string]$Name, [string]$Context)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or [string]::IsNullOrWhiteSpace([string]$property.Value)) {
        throw "$Context 缺少必填字段：$Name"
    }
    return [string]$property.Value
}

function Optional-Text {
    param($Object, [string]$Name)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return [string]$property.Value
}

function Connect-Photoshop {
    param([string]$ExecutablePath, [string]$ProgId, [string]$ExpectedVersionPrefix)

    if (-not (Test-Path -LiteralPath $ExecutablePath -PathType Leaf)) {
        throw "未找到 Photoshop 程序：$ExecutablePath"
    }

    $app = $null
    $connectedProgId = ''
    # A manually opened Photoshop can register only the generic ProgID even
    # though this task was saved with a versioned ProgID.  Always try both
    # before creating another COM server.
    $candidateProgIds = @($ProgId, 'Photoshop.Application' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    foreach ($candidateProgId in $candidateProgIds) {
        try {
            $app = [Runtime.InteropServices.Marshal]::GetActiveObject($candidateProgId)
            if ($null -ne $app) { $connectedProgId = $candidateProgId; break }
        }
        catch { }
    }
    if ($null -eq $app) {
        # Create the registered automation server directly. Starting Photoshop normally does
        # not always expose an automation object, especially when another UI-only instance is open.
        try {
            $app = New-Object -ComObject $ProgId
            $connectedProgId = $ProgId
        }
        catch {
            throw "无法启动 Photoshop 2025 自动化接口 [$ProgId]。请先保存并关闭所有 Photoshop 窗口，再从离线入口重新提交。详情：$($_.Exception.Message)"
        }
    }
    if ($null -eq $app) { throw "Photoshop 未提供自动化接口 [$ProgId]。" }

    # A freshly-created Photoshop COM server can expose an empty Version
    # property for a few seconds while its UI process is completing startup.
    # Let it become ready before deciding whether a requested version prefix
    # is compatible; an empty value must not reject a working 2025 automation
    # object registered as Photoshop.Application.190.
    try { $app.Visible = $true } catch { }
    $version = ''
    $versionDeadline = (Get-Date).AddSeconds(8)
    do {
        try { $version = [string]$app.Version } catch { $version = '' }
        if (-not [string]::IsNullOrWhiteSpace($version)) { break }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $versionDeadline)
    # The portable package intentionally supports several desktop Photoshop
    # versions.  When its launcher writes an empty expected prefix, use the
    # version already exposed by the locally connected Photoshop instance.
    if (-not [string]::IsNullOrWhiteSpace($version) -and -not [string]::IsNullOrWhiteSpace($ExpectedVersionPrefix) -and -not $version.StartsWith($ExpectedVersionPrefix, [System.StringComparison]::Ordinal)) {
        throw "已连接的 Photoshop 版本为 $version，不是要求的 $ExpectedVersionPrefix*。请关闭其他版本后重试。"
    }
    if ([string]::IsNullOrWhiteSpace($version)) { Write-Warning "Photoshop 已连接，但自动化对象未返回版本号；将继续使用已指定接口 $ProgId。" }
    # Do not validate process paths here.  In restricted Windows sessions the
    # Photoshop UI process can be valid yet deny Path/StartTime inspection,
    # which previously prevented a working COM connection from being used.
    return [pscustomobject]@{ Application=$app; ProgId=$connectedProgId }
}

function Test-TemplateNotOpen {
    param($Application, [string]$TemplatePath)
    for ($index = 1; $index -le $Application.Documents.Count; $index++) {
        $document = $Application.Documents.Item($index)
        try {
            $path = [System.IO.Path]::GetFullPath([string]$document.FullName)
            if ([string]::Equals($path, $TemplatePath, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw '模板已在 Photoshop 中打开。请先保存并关闭模板，再启动画板批处理，以确保输出严格来自磁盘上的源模板。'
            }
        }
        catch [System.Management.Automation.RuntimeException] { throw }
        catch { }
    }
}

$configFile = Resolve-Path -LiteralPath $ConfigPath -ErrorAction Stop
$baseDirectory = Split-Path -Parent $configFile.Path
$config = Get-Content -LiteralPath $configFile.Path -Raw -Encoding UTF8 | ConvertFrom-Json
$configuredWorkingDirectory = Optional-Text $config 'workingDirectory'
if ([string]::IsNullOrWhiteSpace($configuredWorkingDirectory)) { $configuredWorkingDirectory = 'E:\PS\套版脚本文件存放\暂存' }
try {
    $workingDirectory = Resolve-LocalPath $configuredWorkingDirectory $baseDirectory
    [System.IO.Directory]::CreateDirectory($workingDirectory) | Out-Null
} catch {
    # 若目标电脑不存在 E: 盘或该目录不可写，退回到任务文件旁，确保便携版仍能运行。
    $workingDirectory = Join-Path $baseDirectory '运行记录'
    [System.IO.Directory]::CreateDirectory($workingDirectory) | Out-Null
    Write-Warning "无法使用指定暂存目录 [$configuredWorkingDirectory]，已临时改用：$workingDirectory"
}
$templateMode = Optional-Text $config 'templateMode'
$isVehicleTemplate = $templateMode -eq 'twoImageVehicleTemplate'
$isSizeTemplate = $templateMode -eq 'sizeTextTemplate'
$isExternalTemplate = $templateMode -eq 'externalTemplatePackage'
if (-not $isVehicleTemplate -and -not $isSizeTemplate -and -not $isExternalTemplate -and -not [string]::IsNullOrWhiteSpace($templateMode)) { throw "不支持的模板模式：$templateMode" }

$photoshopExecutable = Resolve-LocalPath (Require-Text $config 'photoshopExecutable' '配置文件') $baseDirectory
$photoshopProgId = Optional-Text $config 'photoshopProgId'
if ([string]::IsNullOrWhiteSpace($photoshopProgId)) { $photoshopProgId = 'Photoshop.Application.190' }
$templatePath = Resolve-LocalPath (Require-Text $config 'templatePath' '配置文件') $baseDirectory
$outputDirectory = Resolve-LocalPath (Require-Text $config 'outputDirectory' '配置文件') $baseDirectory
$outputName = Require-Text $config 'outputName' '配置文件'
$expectedVersion = Optional-Text $config 'expectedPhotoshopVersionPrefix'
$exportFormats = @('PSB')
$exportFormatsProperty = $config.PSObject.Properties['exportFormats']
if ($null -ne $exportFormatsProperty -and $null -ne $exportFormatsProperty.Value) {
    $exportFormats = @($exportFormatsProperty.Value | ForEach-Object { ([string]$_).ToUpperInvariant() } | Where-Object { $_ -in @('PSB','PNG','JPG') } | Select-Object -Unique)
    if ($exportFormats.Count -lt 1) { throw '任务未选择可用输出格式。' }
}
$exportRootDirectory = Optional-Text $config 'exportRootDirectory'
if ([string]::IsNullOrWhiteSpace($exportRootDirectory)) { $exportRootDirectory = Split-Path -Parent $outputDirectory }
$exportRootDirectory = Resolve-LocalPath $exportRootDirectory $baseDirectory
$deleteTemporaryPsb = ((Optional-Text $config 'deleteTemporaryPsb').ToLowerInvariant() -in @('true','1','yes'))
foreach ($format in @('PNG','JPG')) { if ($exportFormats -contains $format) { [System.IO.Directory]::CreateDirectory((Join-Path $exportRootDirectory $format)) | Out-Null } }
# 每类画板模板均可在任务配置中指定每行数和每份文件的画板数。
# 未指定时保留既有默认值：每行 5 个、每份 20 个。
$configuredColumnsText = Optional-Text $config 'columns'
$configuredMaxText = Optional-Text $config 'maxArtboardsPerFile'
if (-not [string]::IsNullOrWhiteSpace($configuredColumnsText)) {
    try { $artboardsPerRow = [int]$configuredColumnsText }
    catch { throw "任务配置的 columns 必须是正整数：$configuredColumnsText" }
}
if (-not [string]::IsNullOrWhiteSpace($configuredMaxText)) {
    try { $maxArtboardsPerFile = [int]$configuredMaxText }
    catch { throw "任务配置的 maxArtboardsPerFile 必须是正整数：$configuredMaxText" }
}
if ($artboardsPerRow -lt 1 -or $artboardsPerRow -gt 10) { throw "每行画板数无效：$artboardsPerRow" }
if ($maxArtboardsPerFile -lt 1 -or $maxArtboardsPerFile -gt 60) { throw "每份文件画板数无效：$maxArtboardsPerFile" }
if (($maxArtboardsPerFile % $artboardsPerRow) -ne 0) { throw "每份文件画板数 $maxArtboardsPerFile 必须能被每行数 $artboardsPerRow 整除。" }
$columns = $artboardsPerRow
$gap = [int](Require-Text $config 'artboardGapPx' '配置文件')
$width = [int](Require-Text $config 'artboardWidthPx' '配置文件')
$height = [int](Require-Text $config 'artboardHeightPx' '配置文件')

if (-not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { throw "未找到模板：$templatePath" }
if ($gap -lt 0 -or $width -lt 1 -or $height -lt 1) { throw '画板尺寸或间距无效。' }
if ($null -eq $config.layerMap) { throw '配置文件缺少 layerMap。' }
$externalFields = @()
if ($isExternalTemplate) {
    [void](Require-Text $config.layerMap 'rootGroup' 'layerMap')
    $fieldsProperty = $config.layerMap.PSObject.Properties['fields']
    if ($null -eq $fieldsProperty -or $null -eq $fieldsProperty.Value) { throw '外部模板包 layerMap 缺少 fields。' }
    $externalFields = @($fieldsProperty.Value)
    if ($externalFields.Count -lt 1 -or $externalFields.Count -gt 8) { throw '外部模板包 fields 必须为 1 到 8 项。' }
    $knownKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($field in $externalFields) {
        $key = Require-Text $field 'key' '外部模板字段'
        $layer = Require-Text $field 'layer' '外部模板字段'
        $type = (Require-Text $field 'type' '外部模板字段').ToLowerInvariant()
        if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $knownKeys.Add($key)) { throw "外部模板字段 key 无效或重复：$key" }
        if ($type -notin @('image','text','smartobjecttext','smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice')) { throw "外部模板字段 $key 的 type 必须是 image、text、smartobjecttext、smartobjectchoice、groupchoice、childgroupchoice 或 dependentgroupchoice。" }
        if ([string]::IsNullOrWhiteSpace($layer)) { throw "外部模板字段 $key 缺少 layer。" }
        if ($type -eq 'smartobjecttext' -and [string]::IsNullOrWhiteSpace((Optional-Text $field 'innerTextLayer'))) { throw "外部模板字段 $key 缺少 innerTextLayer。" }
        $hideWhenEmptyText = (Optional-Text $field 'hideWhenEmpty').ToLowerInvariant()
        if ($hideWhenEmptyText -in @('true','1','yes') -and $type -ne 'text') { throw "外部模板字段 $key 的 hideWhenEmpty 只能用于 text。" }
        $layerPathProperty = $field.PSObject.Properties['layerPath']
        if ($null -ne $layerPathProperty -and $null -ne $layerPathProperty.Value) {
            # Empty JSON arrays deserialize to $null in some PowerShell versions.
            # An absent path means normal layer-name lookup, not an invalid path.
            $layerPath = @($layerPathProperty.Value | Where-Object { $null -ne $_ })
            if ($layerPath.Count -gt 8) { throw "外部模板字段 $key 的 layerPath 最多只能包含 8 个层级。" }
            foreach ($pathPart in $layerPath) {
                if ($pathPart -is [byte] -or $pathPart -is [int16] -or $pathPart -is [int32] -or $pathPart -is [int64]) {
                    if ([int]$pathPart -lt 0) { throw "外部模板字段 $key 的 layerPath 索引不能为负数。" }
                } elseif ([string]::IsNullOrWhiteSpace([string]$pathPart)) {
                    throw "外部模板字段 $key 的 layerPath 包含空层级。"
                }
            }
        }
        if ($type -in @('smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice')) {
            $optionsProperty = $field.PSObject.Properties['options']
            if ($null -eq $optionsProperty -or $null -eq $optionsProperty.Value) { throw "外部模板字段 $key 缺少 options。" }
            $seenOptions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($rawOption in @($optionsProperty.Value)) {
                $optionValue = ([string]$rawOption).Trim()
                if ([string]::IsNullOrWhiteSpace($optionValue) -or -not $seenOptions.Add($optionValue)) { throw "外部模板字段 $key 的 options 无效或重复。" }
            }
            if ($seenOptions.Count -lt 2) { throw "外部模板字段 $key 至少需要两个可选项。" }
        }
        foreach ($linkedPropertyName in @('linkedLayers','linkedDeleteLayers')) {
            $linkedProperty = $field.PSObject.Properties[$linkedPropertyName]
            if ($null -eq $linkedProperty -or $null -eq $linkedProperty.Value) { continue }
            # Old launchers wrote an explicit empty array for every field.
            # Treat that as absent so saved tasks remain compatible, while
            # retaining the type and content checks for an actual association.
            $rawLinkedLayers = @($linkedProperty.Value)
            if ($rawLinkedLayers.Count -eq 0) { continue }
            if ($type -ne 'groupchoice') { throw "外部模板字段 $key 的 $linkedPropertyName 只能用于 groupchoice。" }
            $linkedNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($rawLinkedLayer in $rawLinkedLayers) {
                $linkedLayer = ([string]$rawLinkedLayer).Trim()
                if ([string]::IsNullOrWhiteSpace($linkedLayer) -or -not $linkedNames.Add($linkedLayer)) { throw "外部模板字段 $key 的 $linkedPropertyName 包含无效或重复图层名。" }
            }
        }
    }
}
if ($isExternalTemplate) {
    foreach ($childField in $externalFields) {
        $childType = (Require-Text $childField 'type' '外部模板字段').ToLowerInvariant()
        if ($childType -ne 'childgroupchoice') { continue }
        $childKey = Require-Text $childField 'key' '外部模板字段'
        $parentKey = Require-Text $childField 'parentField' '外部模板字段'
        $parentMatches = @($externalFields | Where-Object { ((Require-Text $_ 'key' '外部模板字段') -eq $parentKey) -and ((Require-Text $_ 'type' '外部模板字段').ToLowerInvariant() -eq 'groupchoice') })
        if ($parentMatches.Count -ne 1) { throw "外部模板字段 $childKey 的 parentField 必须引用同一模板中的 groupchoice 字段。" }
        $childOrderProperty = $childField.PSObject.Properties['childOrder']
        if ($null -eq $childOrderProperty -or $null -eq $childOrderProperty.Value) { throw "外部模板字段 $childKey 缺少 childOrder。" }
        $childOrder = @($childOrderProperty.Value | ForEach-Object { ([string]$_).Trim() })
        if ($childOrder.Count -ne 3 -or @($childOrder | Where-Object { [string]::IsNullOrWhiteSpace($_) }).Count -gt 0 -or @($childOrder | Select-Object -Unique).Count -ne 3) { throw "外部模板字段 $childKey 的 childOrder 必须包含三个不重复的层级名称。" }
        $choiceOptions = @($childField.PSObject.Properties['options'].Value | ForEach-Object { ([string]$_).Trim() })
        foreach ($choiceOption in $choiceOptions) { if ($childOrder -notcontains $choiceOption) { throw "外部模板字段 $childKey 的 childOrder 缺少选项：$choiceOption" } }
    }
    foreach ($dependentField in $externalFields) {
        $dependentType = (Require-Text $dependentField 'type' '外部模板字段').ToLowerInvariant()
        if ($dependentType -ne 'dependentgroupchoice') { continue }
        $dependentKey = Require-Text $dependentField 'key' '外部模板字段'
        $parentKey = Require-Text $dependentField 'parentField' '外部模板字段'
        $parentMatches = @($externalFields | Where-Object { ((Require-Text $_ 'key' '外部模板字段') -eq $parentKey) -and ((Require-Text $_ 'type' '外部模板字段').ToLowerInvariant() -eq 'groupchoice') })
        if ($parentMatches.Count -ne 1) { throw "外部模板字段 $dependentKey 的 parentField 必须引用同一模板中的 groupchoice 字段。" }
        $suffix = Require-Text $dependentField 'childGroupSuffix' '外部模板字段'
        if ($suffix -notmatch '^[1-9][0-9]*$') { throw "外部模板字段 $dependentKey 的 childGroupSuffix 必须为正整数。" }
    }
}$requiredLayerNames = if ($isVehicleTemplate) { @('rootGroup','car1Layer','car2Layer','modelLayer','yearLayer') } elseif ($isSizeTemplate) { @('rootGroup','titleLayer','rearWiperLayer','frontWiper1Layer','frontWiper2Layer') } elseif ($isExternalTemplate) { @() } else { @('rootGroup', 'infoGroup', 'vehicleGroup', 'vehicleLayer', 'brandLayer', 'modelLayer', 'yearLayer', 'additionalInfoLayer') }
foreach ($name in $requiredLayerNames) {
    [void](Require-Text $config.layerMap $name 'layerMap')
}

$jobs = @($config.jobs)
if ($jobs.Count -eq 0) { throw '配置文件至少需要一条 jobs 数据。' }

$preparedJobs = @()
$artboardNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
for ($index = 0; $index -lt $jobs.Count; $index++) {
    $job = $jobs[$index]
    $context = "第 $($index + 1) 条任务"
    $configuredSequence = $job.PSObject.Properties['sequence']
    $sequence = if ($null -ne $configuredSequence -and -not [string]::IsNullOrWhiteSpace([string]$configuredSequence.Value)) { [int]$configuredSequence.Value } else { $index + 1 }
    if ($sequence -lt 1) { throw "$context 的 sequence 必须为正整数。" }
    if ($isVehicleTemplate) {
        $car1Image = Resolve-LocalPath (Require-Text $job 'car1Image' $context) $baseDirectory
        $car2Image = Resolve-LocalPath (Require-Text $job 'car2Image' $context) $baseDirectory
        foreach ($imagePath in @($car1Image,$car2Image)) { if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) { throw "$context 未找到图片：$imagePath" }; if ([System.IO.Path]::GetExtension($imagePath) -ine '.png') { throw "$context 的两张图片必须是 PNG 文件。" } }
        $artboardName = Require-Text $job 'artboardName' $context
        if ($artboardName.Length -gt 180 -or $artboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $artboardNames.Add($artboardName)) { throw "$context 的画板命名无效或重复：$artboardName" }
        $preparedJobs += [ordered]@{ sequence=$sequence; car1Image=$car1Image.Replace('\','/'); car2Image=$car2Image.Replace('\','/'); model=(Require-Text $job 'model' $context); year=(Require-Text $job 'year' $context); artboardName=$artboardName }
    } elseif ($isSizeTemplate) {
        $artboardName = Require-Text $job 'artboardName' $context
        if ($artboardName.Length -gt 180 -or $artboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $artboardNames.Add($artboardName)) { throw "$context 的画板命名无效或重复：$artboardName" }
        $preparedJobs += [ordered]@{ sequence=$sequence; title=(Require-Text $job 'title' $context); rearWiper1=(Require-Text $job 'rearWiper1' $context); frontWiper1=(Require-Text $job 'frontWiper1' $context); frontWiper2=(Require-Text $job 'frontWiper2' $context); artboardName=$artboardName }
    } elseif ($isExternalTemplate) {
        $artboardName = Require-Text $job 'artboardName' $context
        if ($artboardName.Length -gt 180 -or $artboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $artboardNames.Add($artboardName)) { throw "$context 的画板命名无效或重复：$artboardName" }
        $valuesProperty = $job.PSObject.Properties['values']
        if ($null -eq $valuesProperty -or $null -eq $valuesProperty.Value) { throw "$context 缺少 values。" }
        $preparedValues = [ordered]@{}
        foreach ($field in $externalFields) {
            $key = Require-Text $field 'key' '外部模板字段'
            $type = (Require-Text $field 'type' '外部模板字段').ToLowerInvariant()
            $requiredProperty = $field.PSObject.Properties['required']
            $requiredText = if ($null -eq $requiredProperty -or $null -eq $requiredProperty.Value) { 'true' } else { ([string]$requiredProperty.Value).ToLowerInvariant() }
            $isRequired = -not ($requiredText -in @('false','0','no'))
            $value = Optional-Text $valuesProperty.Value $key
            if ($isRequired -and [string]::IsNullOrWhiteSpace($value)) { throw "$context 的外部字段 [$key] 为必填。" }
            if ($type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($value)) {
                $imagePath = Resolve-LocalPath $value $baseDirectory
                if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) { throw "$context 未找到图片：$imagePath" }
                if ([System.IO.Path]::GetExtension($imagePath) -ine '.png') { throw "$context 的外部图片字段 [$key] 必须是 PNG 文件。" }
                $value = $imagePath.Replace('\','/')
            }
            if ($type -in @('smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice') -and ($isRequired -or -not [string]::IsNullOrWhiteSpace($value))) {
                $choiceOptions = @($field.PSObject.Properties['options'].Value | ForEach-Object { ([string]$_).Trim() })
                if ($choiceOptions -notcontains $value) { throw "$context 的外部选项字段 [$key] 必须为：$($choiceOptions -join '、')。" }
            }
            if ($type -eq 'dependentgroupchoice' -and -not [string]::IsNullOrWhiteSpace($value)) {
                $parentKey = Require-Text $field 'parentField' '外部模板字段'
                $parentValue = Optional-Text $valuesProperty.Value $parentKey
                if ([string]::IsNullOrWhiteSpace($parentValue)) { throw "$context 的外部字段 [$key] 需要先选择对应型号组。" }
            }
            $preparedValues[$key] = $value
        }
        $preparedJobs += [ordered]@{ sequence=$sequence; artboardName=$artboardName; values=$preparedValues }
    } else {
        $vehicleImage = Resolve-LocalPath (Require-Text $job 'vehicleImage' $context) $baseDirectory
        if (-not (Test-Path -LiteralPath $vehicleImage -PathType Leaf)) { throw "$context 未找到车型图片：$vehicleImage" }
        if ([System.IO.Path]::GetExtension($vehicleImage) -ine '.png') { throw "$context 的车型图片必须是 PNG 文件，以嵌入智能对象方式保留原始像素数据。" }
        $fit = (Optional-Text $job 'vehicleFit').ToLowerInvariant(); if ([string]::IsNullOrEmpty($fit)) { $fit = 'fit' }; if ($fit -notin @('fit', 'fill', 'stretch')) { throw "$context 的 vehicleFit 只能是 fit、fill 或 stretch。" }
        $preparedJobs += [ordered]@{ sequence=$sequence; brand=(Require-Text $job 'brand' $context); model=(Require-Text $job 'model' $context); year=(Require-Text $job 'year' $context); additionalInfo=(Optional-Text $job 'additionalInfo'); vehicleImage=$vehicleImage.Replace('\','/'); vehicleFit=$fit }
    }
}

New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
$startedAt = Get-Date
$logDirectory = Join-Path $workingDirectory '运行日志'
New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null

function Resolve-RunStatePath {
    param([string]$ConfiguredPath, [string]$FallbackName)
    $candidate = if ([string]::IsNullOrWhiteSpace($ConfiguredPath)) { Join-Path $workingDirectory $FallbackName } else { Resolve-LocalPath $ConfiguredPath $baseDirectory }
    $parent = Split-Path -Parent $candidate
    if ([string]::IsNullOrWhiteSpace($parent)) { throw "运行状态文件路径无效：$candidate" }
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
    return $candidate
}

function Write-RunProgress {
    param(
        [string]$Status,
        [string]$Stage,
        [int]$Current = 0,
        [int]$Total = 0,
        [string]$ArtboardName = '',
        [string]$FileName = $outputName,
        [string]$FileRange = '',
        [int]$PsbIndex = 1,
        [int]$PsbTotal = 1,
        [int]$OverallCurrent = 0,
        [int]$OverallTotal = 0
    )
    $lines = @(
        'status=' + $Status,
        'stage=' + $Stage,
        'current=' + $Current,
        'total=' + $Total,
        'artboardName=' + ($ArtboardName -replace '[\r\n=]', ' '),
        'fileName=' + ($FileName -replace '[\r\n=]', ' '),
        'fileRange=' + ($FileRange -replace '[\r\n=]', ' '),
        'psbIndex=' + $PsbIndex,
        'psbTotal=' + $PsbTotal,
        'overallCurrent=' + $OverallCurrent,
        'overallTotal=' + $OverallTotal,
        'updatedAt=' + (Get-Date).ToString('o')
    )
    # UI 会高频读取这个文件；遇到短暂读锁时重试，不能因此中止整个 PS 任务。
    $writeError = $null
    for ($attempt = 0; $attempt -lt 40; $attempt++) {
        try {
            [System.IO.File]::WriteAllLines($progressPath, $lines, (New-Object System.Text.UTF8Encoding($true)))
            return
        }
        catch {
            $writeError = $_
            Start-Sleep -Milliseconds 75
        }
    }
    # 进度属于辅助信息，不能因为旧版界面持有文件句柄而阻止 Photoshop 启动。
    # 重新打开新版界面后会以共享读取方式恢复实时进度。
    Write-Warning ('无法更新进度文件，任务将继续执行：' + $writeError.Exception.Message)
    return
}

$progressPath = Resolve-RunStatePath -ConfiguredPath (Optional-Text $config 'progressPath') -FallbackName ('运行进度\\artboards-progress-' + $startedAt.ToString('yyyyMMdd-HHmmss') + '.txt')
$script:progressPath = $progressPath
$controlPath = Resolve-RunStatePath -ConfiguredPath (Optional-Text $config 'controlPath') -FallbackName ('运行控制\\artboards-control-' + $startedAt.ToString('yyyyMMdd-HHmmss') + '.txt')
if (-not (Test-Path -LiteralPath $controlPath -PathType Leaf)) {
    [System.IO.File]::WriteAllText($controlPath, "paused=false`r`n", (New-Object System.Text.UTF8Encoding($true)))
}

# 第一条进度也必须使用真实分卷信息。否则父任务或子任务刚启动时会把
# UI 已显示的 1/3、01-05、0/5 短暂覆盖成默认的 1/1、0/0。
$initialPsbTotal = [int][Math]::Ceiling($preparedJobs.Count / [double]$maxArtboardsPerFile)
if ($initialPsbTotal -lt 1) { $initialPsbTotal = 1 }
$configuredPsbIndex = [int](Optional-Text $config 'psbIndex')
$configuredPsbTotal = [int](Optional-Text $config 'psbTotal')
$configuredRange = Optional-Text $config 'fileRange'
if ($configuredPsbIndex -lt 1) { $configuredPsbIndex = 1 }
if ($configuredPsbTotal -lt 1) { $configuredPsbTotal = $initialPsbTotal }
if ([string]::IsNullOrWhiteSpace($configuredRange)) {
    $rangeWidth = [Math]::Max(2, $preparedJobs.Count.ToString().Length)
    $firstSequence = $preparedJobs[0].sequence
    $lastSequence = $preparedJobs[[Math]::Min($maxArtboardsPerFile, $preparedJobs.Count) - 1].sequence
    $configuredRange = (('{0:D' + $rangeWidth + '}-{1:D' + $rangeWidth + '}') -f $firstSequence, $lastSequence)
}
$initialArtboardTotal = [Math]::Min($maxArtboardsPerFile, $preparedJobs.Count)
Write-RunProgress -Status '等待启动' -Stage '正在准备 Photoshop 自动化连接' -Current 0 -Total $initialArtboardTotal -FileRange $configuredRange -PsbIndex $configuredPsbIndex -PsbTotal $configuredPsbTotal

if ($preparedJobs.Count -gt $maxArtboardsPerFile) {
    # 每个源文件的画板上限由当前模板配置决定；记录数可继续增加，
    # 脚本会拆为多个独立 PSB，并让每个子任务复用本脚本。
    $nameWidth = [Math]::Max(2, $preparedJobs.Count.ToString().Length)
    $batchConfigDirectory = Join-Path $workingDirectory ('分卷任务-' + $startedAt.ToString('yyyyMMdd-HHmmss'))
    New-Item -ItemType Directory -Path $batchConfigDirectory -Force | Out-Null
    $batches = @()
    $psbTotal = [int][Math]::Ceiling($preparedJobs.Count / [double]$maxArtboardsPerFile)
    for ($start = 0; $start -lt $preparedJobs.Count; $start += $maxArtboardsPerFile) {
        $end = [Math]::Min($start + $maxArtboardsPerFile - 1, $preparedJobs.Count - 1)
        $firstSequence = $preparedJobs[$start].sequence
        $lastSequence = $preparedJobs[$end].sequence
        $rangeFormat = '{0:D' + $nameWidth + '}-{1:D' + $nameWidth + '}'
        $rangeName = $rangeFormat -f $firstSequence, $lastSequence
        $partName = $outputName + '_' + $rangeName
        $partOutputPath = Join-Path $outputDirectory ($partName + '.psb')
        if (Test-Path -LiteralPath $partOutputPath) { throw "为避免覆盖，输出已存在：$partOutputPath" }

        $partJobs = @()
        for ($jobIndex = $start; $jobIndex -le $end; $jobIndex++) { $partJobs += $preparedJobs[$jobIndex] }
        $partConfig = [ordered]@{
            templateMode = $templateMode
            photoshopExecutable = $photoshopExecutable
            photoshopProgId = $photoshopProgId
            expectedPhotoshopVersionPrefix = $expectedVersion
            templatePath = $templatePath
            outputDirectory = $outputDirectory
            exportRootDirectory = $exportRootDirectory
            exportFormats = @($exportFormats)
            deleteTemporaryPsb = $deleteTemporaryPsb
            workingDirectory = $workingDirectory
            progressPath = $progressPath
            controlPath = $controlPath
            fileRange = $rangeName
            psbIndex = [int]($batches.Count + 1)
            psbTotal = $psbTotal
            overallOffset = $start
            overallTotal = $preparedJobs.Count
            outputName = $partName
            columns = $columns
            maxArtboardsPerFile = $maxArtboardsPerFile
            artboardGapPx = $gap
            artboardWidthPx = $width
            artboardHeightPx = $height
            layerMap = $config.layerMap
            jobs = $partJobs
        }
        $partConfigPath = Join-Path $batchConfigDirectory ('画板任务_' + $rangeName + '.json')
        [System.IO.File]::WriteAllText($partConfigPath, ($partConfig | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($true)))
        $batches += [pscustomobject]@{ index = [int]($batches.Count + 1); total = $psbTotal; range = $rangeName; taskPath = $partConfigPath; outputPath = $partOutputPath; artboardCount = $partJobs.Count }
    }

    Write-Host "共 $($preparedJobs.Count) 条记录，按每 $maxArtboardsPerFile 个画板拆分为 $($batches.Count) 个 PSB 源文件。" -ForegroundColor Cyan
    if ($PlanOnly) {
        $batches | Select-Object range,artboardCount,outputPath,taskPath | Format-Table -AutoSize
        Write-Host '仅生成分卷计划和子任务 JSON；未启动 Photoshop，未生成成品。' -ForegroundColor Yellow
        return
    }
    foreach ($batch in $batches) {
        Write-Host "开始生成分卷 $($batch.range)：$($batch.artboardCount) 个画板" -ForegroundColor Cyan
        Write-RunProgress -Status '开始分卷' -Stage ('开始生成分卷 ' + $batch.range) -Current 0 -Total $batch.artboardCount -FileName ([System.IO.Path]::GetFileNameWithoutExtension($batch.outputPath)) -FileRange $batch.range -PsbIndex $batch.index -PsbTotal $batch.total
        & (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -ConfigPath $batch.taskPath
        if ($LASTEXITCODE -ne 0 -or (($exportFormats -contains 'PSB') -and -not (Test-Path -LiteralPath $batch.outputPath -PathType Leaf))) {
            throw "分卷 $($batch.range) 未完成。已完成的分卷会保留在输出文件夹中。"
        }
    }
    $manifestPath = Join-Path $logDirectory ('分卷输出-' + $startedAt.ToString('yyyyMMdd-HHmmss') + '.json')
    [pscustomobject]@{
        startedAt = $startedAt.ToString('o')
        completedAt = (Get-Date).ToString('o')
        sourceTask = $configFile.Path
        totalArtboards = $preparedJobs.Count
        maxArtboardsPerFile = $maxArtboardsPerFile
        outputs = $batches
    } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
    $lastBatch = $batches[$batches.Count - 1]
    Write-RunProgress -Status '全部完成' -Stage '所有分卷已保存' -Current $lastBatch.artboardCount -Total $lastBatch.artboardCount -FileName ([System.IO.Path]::GetFileNameWithoutExtension($lastBatch.outputPath)) -FileRange $lastBatch.range -PsbIndex $lastBatch.index -PsbTotal $lastBatch.total -OverallCurrent $preparedJobs.Count -OverallTotal $preparedJobs.Count
    Write-Host "全部 $($batches.Count) 个 PSB 分卷已保存到：$outputDirectory" -ForegroundColor Green
    Write-Host "分卷清单：$manifestPath" -ForegroundColor Cyan
    return
}

$outputPath = Join-Path $outputDirectory ($outputName + '.psb')
if (Test-Path -LiteralPath $outputPath) { throw "为避免覆盖，输出已存在：$outputPath" }
$choiceCacheDirectory = ''
if ($isExternalTemplate -and @($externalFields | Where-Object { ([string]$_.type).ToLowerInvariant() -in @('smartobjectchoice','smartobjecttext') }).Count -gt 0) {
    $choiceCacheDirectory = Join-Path $workingDirectory ('智能对象缓存-' + $startedAt.ToString('yyyyMMdd-HHmmss'))
    New-Item -ItemType Directory -Path $choiceCacheDirectory -Force | Out-Null
}
$payload = [ordered]@{
    templateMode = $templateMode
    templatePath = $templatePath.Replace('\', '/')
    outputPath = $outputPath.Replace('\', '/')
    exportRootDirectory = $exportRootDirectory.Replace('\', '/')
    exportFormats = @($exportFormats)
    deleteTemporaryPsb = $deleteTemporaryPsb
    documentName = $outputName
    columns = $columns
    gap = $gap
    width = $width
    height = $height
    progressPath = $progressPath.Replace('\', '/')
    controlPath = $controlPath.Replace('\', '/')
    fileName = $outputName
    fileRange = (Optional-Text $config 'fileRange')
    psbIndex = [int](Optional-Text $config 'psbIndex')
    psbTotal = [int](Optional-Text $config 'psbTotal')
    overallOffset = [int](Optional-Text $config 'overallOffset')
    overallTotal = [int](Optional-Text $config 'overallTotal')
    choiceCacheDirectory = $choiceCacheDirectory.Replace('\', '/')
    layerMap = $config.layerMap
    jobs = $preparedJobs
}
$payloadJson = $payload | ConvertTo-Json -Compress -Depth 6

$javaScript = @"
(function () {
    var payload = $payloadJson;
    if (!(payload.exportFormats instanceof Array)) payload.exportFormats = [payload.exportFormats];
    if (!payload.psbIndex || payload.psbIndex < 1) payload.psbIndex = 1;
    if (!payload.psbTotal || payload.psbTotal < 1) payload.psbTotal = 1;
    if (!payload.overallOffset || payload.overallOffset < 0) payload.overallOffset = 0;
    if (!payload.overallTotal || payload.overallTotal < 1) payload.overallTotal = payload.jobs.length;
    function hasExportFormat(formatName) {
        for (var formatIndex = 0; formatIndex < payload.exportFormats.length; formatIndex++) {
            if (String(payload.exportFormats[formatIndex]).toUpperCase() === String(formatName).toUpperCase()) return true;
        }
        return false;
    }
    var source = null, batch = null, stage = '初始化', progressStatus = '运行中';
    var progressCurrent = 0, progressTotal = 0, progressArtboardName = '';
    function cTID(value) { return charIDToTypeID(value); }
    function sTID(value) { return stringIDToTypeID(value); }
    function px(value) { return value.as('px'); }
    function progressSafe(value) { return String(value === undefined || value === null ? '' : value).replace(/[\r\n=]/g, ' '); }
    function writeProgress(status) {
        if (status) progressStatus = status;
        // Photoshop ExtendScript 的 File.open('w') 在 UI 正在轮询时会偶发失败；
        // 不能静默丢弃本画板的进度，短暂重试后才继续主任务。
        for (var progressAttempt = 0; progressAttempt < 8; progressAttempt++) {
            var file = null;
            try {
                file = new File(payload.progressPath);
                file.encoding = 'UTF8';
                if (file.open('w')) {
                    file.write('status=' + progressSafe(progressStatus) + '\r\n');
                    file.write('stage=' + progressSafe(stage) + '\r\n');
                    file.write('current=' + progressCurrent + '\r\n');
                    file.write('total=' + progressTotal + '\r\n');
                    file.write('artboardName=' + progressSafe(progressArtboardName) + '\r\n');
                    file.write('fileName=' + progressSafe(payload.fileName) + '\r\n');
                    file.write('fileRange=' + progressSafe(payload.fileRange) + '\r\n');
                    file.write('psbIndex=' + payload.psbIndex + '\r\n');
                    file.write('psbTotal=' + payload.psbTotal + '\r\n');
                    file.write('overallCurrent=' + (payload.overallOffset + progressCurrent) + '\r\n');
                    file.write('overallTotal=' + payload.overallTotal + '\r\n');
                    file.close();
                    return true;
                }
            } catch (ignoreProgressError) {
                try { if (file !== null) file.close(); } catch (ignoreCloseError) {}
            }
            $.sleep(75);
        }
        return false;
    }
    function setStage(value) { stage = value; writeProgress(); }
    function isPauseRequested() {
        try {
            if (!payload.controlPath) return false;
            var control = new File(payload.controlPath);
            if (!control.exists || !control.open('r')) return false;
            var text = control.read(); control.close();
            return /paused\s*=\s*true/i.test(text);
        } catch (ignoreControlError) { return false; }
    }
    function waitWhilePaused(index, total, artboardName) {
        progressCurrent = index + 1; progressTotal = total; progressArtboardName = artboardName;
        var wasPaused = false;
        while (isPauseRequested()) {
            wasPaused = true;
            writeProgress('已暂停');
            $.sleep(350);
        }
        if (wasPaused) writeProgress('继续生成');
    }
    function getBounds(layer) { return [px(layer.bounds[0]), px(layer.bounds[1]), px(layer.bounds[2]), px(layer.bounds[3])]; }
    function safeName(value) {
        var text = String(value);
        var invalid = ['\\\\', '/', ':', '*', '?', '"', '<', '>', '|'];
        for (var i = 0; i < invalid.length; i++) text = text.split(invalid[i]).join('-');
        while (text.indexOf('  ') >= 0) text = text.split('  ').join(' ');
        return text.substr(0, 180);
    }
    function pad(number) { return number < 10 ? '0' + number : String(number); }
    function convertLayerGroupToArtboard(document, group, name, left, top, width, height) {
        // Photoshop 2025 does not allow a LayerSet from another document to be
        // duplicated directly inside an artboard LayerSet.  First duplicate the
        // template as a normal top-level group, then convert that group into an
        // artboard through the native Action Manager event.
        app.activeDocument = document;
        document.activeLayer = group;
        var descriptor = new ActionDescriptor();
        var reference = new ActionReference();
        reference.putEnumerated(cTID('Lyr '), cTID('Ordn'), cTID('Trgt'));
        descriptor.putReference(cTID('null'), reference);
        var rect = new ActionDescriptor();
        rect.putDouble(cTID('Top '), top);
        rect.putDouble(cTID('Left'), left);
        rect.putDouble(cTID('Btom'), top + height);
        rect.putDouble(cTID('Rght'), left + width);
        var artboard = new ActionDescriptor();
        artboard.putObject(sTID('artboardRect'), sTID('classFloatRect'), rect);
        artboard.putBoolean(sTID('autoPositionEnabled'), false);
        artboard.putBoolean(sTID('autoExpandEnabled'), false);
        descriptor.putObject(sTID('artboard'), sTID('artboard'), artboard);
        executeAction(sTID('artboardFromLayerGroupEvent'), descriptor, DialogModes.NO);
        var converted = document.activeLayer;
        converted.name = name;
        return converted;
    }
    function saveAsPsb(document, outputPath) {
        app.activeDocument = document;
        var descriptor = new ActionDescriptor();
        var formatOptions = new ActionDescriptor();
        formatOptions.putBoolean(sTID('maximizeCompatibility'), true);
        descriptor.putObject(sTID('as'), sTID('largeDocumentFormat'), formatOptions);
        descriptor.putPath(sTID('in'), new File(outputPath));
        descriptor.putBoolean(sTID('copy'), true);
        descriptor.putBoolean(sTID('lowerCase'), true);
        descriptor.putBoolean(sTID('layers'), true);
        executeAction(sTID('save'), descriptor, DialogModes.NO);
    }
    function exportArtboardCopy(document, index, artboardName) {
        var left = (index % payload.columns) * (payload.width + payload.gap);
        var top = Math.floor(index / payload.columns) * (payload.height + payload.gap);
        var copy = null;
        try {
            setStage('导出画板 ' + artboardName);
            app.activeDocument = document;
            copy = document.duplicate('__EXPORT__' + index, true);
            copy.crop([UnitValue(left, 'px'), UnitValue(top, 'px'), UnitValue(left + payload.width, 'px'), UnitValue(top + payload.height, 'px')]);
            copy.flatten();
            if (hasExportFormat('PNG')) {
                var pngOptions = new ExportOptionsSaveForWeb();
                pngOptions.format = SaveDocumentType.PNG;
                pngOptions.PNG8 = false;
                pngOptions.transparency = true;
                pngOptions.interlaced = false;
                pngOptions.includeProfile = true;
                copy.exportDocument(new File(payload.exportRootDirectory + '/PNG/' + safeName(artboardName) + '.png'), ExportType.SAVEFORWEB, pngOptions);
            }
            if (hasExportFormat('JPG')) {
                var jpgOptions = new ExportOptionsSaveForWeb();
                jpgOptions.format = SaveDocumentType.JPEG;
                jpgOptions.quality = 100;
                jpgOptions.optimized = true;
                jpgOptions.includeProfile = true;
                copy.exportDocument(new File(payload.exportRootDirectory + '/JPG/' + safeName(artboardName) + '.jpg'), ExportType.SAVEFORWEB, jpgOptions);
            }
        } finally {
            if (copy !== null) { try { copy.close(SaveOptions.DONOTSAVECHANGES); } catch (exportCloseError) {} }
            app.activeDocument = document;
        }
    }
    function exportArtboards(document, names) {
        if (!hasExportFormat('PNG') && !hasExportFormat('JPG')) return;
        for (var exportIndex = 0; exportIndex < names.length; exportIndex++) exportArtboardCopy(document, exportIndex, names[exportIndex]);
    }
    function fitVehicle(layer, originalBounds, mode) {
        var current = getBounds(layer);
        var currentWidth = current[2] - current[0], currentHeight = current[3] - current[1];
        var targetWidth = originalBounds[2] - originalBounds[0], targetHeight = originalBounds[3] - originalBounds[1];
        if (currentWidth <= 0 || currentHeight <= 0) throw new Error('车型图片没有可用边界。');
        var horizontal = targetWidth / currentWidth, vertical = targetHeight / currentHeight;
        if (mode === 'stretch') layer.resize(horizontal * 100, vertical * 100, AnchorPosition.MIDDLECENTER);
        else {
            var factor = mode === 'fill' ? Math.max(horizontal, vertical) : Math.min(horizontal, vertical);
            layer.resize(factor * 100, factor * 100, AnchorPosition.MIDDLECENTER);
        }
        current = getBounds(layer);
        layer.translate((originalBounds[0] + originalBounds[2] - current[0] - current[2]) / 2, (originalBounds[1] + originalBounds[3] - current[1] - current[3]) / 2);
    }
    function placeEmbeddedPng(document, sourcePath) {
        app.activeDocument = document;
        var descriptor = new ActionDescriptor();
        descriptor.putPath(cTID('null'), new File(sourcePath));
        descriptor.putEnumerated(cTID('FTcs'), cTID('QCSt'), cTID('Qcsa'));
        executeAction(cTID('Plc '), descriptor, DialogModes.NO);
        var placed = document.activeLayer;
        if (placed.kind !== LayerKind.SMARTOBJECT) throw new Error('PNG 未能作为嵌入式智能对象置入。');
        return placed;
    }
    function replaceSmartObjectContents(document, vehicle, sourcePath) {
        app.activeDocument = document;
        document.activeLayer = vehicle;
        var descriptor = new ActionDescriptor();
        descriptor.putPath(cTID('null'), new File(sourcePath));
        executeAction(sTID('placedLayerReplaceContents'), descriptor, DialogModes.NO);
    }
    function replaceSmartObjectWithEmbeddedChoice(document, targetLayer, sourcePath, fieldKey) {
        var originalBounds = getBounds(targetLayer);
        var originalName = targetLayer.name;
        var originalVisible = targetLayer.visible;
        var originalOpacity = targetLayer.opacity;
        var originalBlend = targetLayer.blendMode;
        var parent = targetLayer.parent;
        var anchor = null;
        for (var index = 0; index < parent.artLayers.length; index++) {
            if (parent.artLayers[index] !== targetLayer) { anchor = parent.artLayers[index]; break; }
        }
        if (anchor === null) throw new Error('智能对象字段 [' + fieldKey + '] 的父组没有可用于置入的保留图层。');
        document.activeLayer = targetLayer;
        targetLayer.remove();
        document.activeLayer = anchor;
        var inserted = placeEmbeddedPng(document, sourcePath);
        var currentParent = anchor.parent;
        if (inserted.parent.id !== currentParent.id) {
            inserted.move(currentParent, ElementPlacement.INSIDE);
            inserted = document.activeLayer;
        }
        if (inserted.parent.id !== currentParent.id) throw new Error('智能对象字段 [' + fieldKey + '] 的新内容未进入原图层组。');
        inserted.name = originalName;
        inserted.opacity = originalOpacity;
        inserted.blendMode = originalBlend;
        // This runs before artboard conversion, where Photoshop permits transform.
        fitVehicle(inserted, originalBounds, 'fit');
        inserted.visible = originalVisible;
        return inserted;
    }
    function replaceNormalLayerWithEmbeddedImage(document, targetLayer, sourcePath, fieldKey) {
        // A few customer templates use a normal pixel layer as the vehicle
        // placeholder instead of a Smart Object.  Place the incoming PNG
        // before deleting that placeholder so a failed placement never
        // destroys the source artwork.
        var originalBounds = getBounds(targetLayer);
        var originalName = targetLayer.name;
        var originalVisible = targetLayer.visible;
        var originalOpacity = targetLayer.opacity;
        var originalBlend = targetLayer.blendMode;
        var parent = targetLayer.parent;
        var inserted = null;
        if (parent === null || parent.typename !== 'LayerSet') throw new Error('图片字段 [' + fieldKey + '] 的普通图层必须位于图层组内。');
        try {
            app.activeDocument = document;
            document.activeLayer = targetLayer;
            inserted = placeEmbeddedPng(document, sourcePath);
            if (inserted.parent.id !== parent.id) {
                inserted.move(parent, ElementPlacement.INSIDE);
                inserted = document.activeLayer;
            }
            if (inserted.parent.id !== parent.id) throw new Error('图片字段 [' + fieldKey + '] 的新 PNG 未进入原图层组。');
            // This is intentionally completed before artboard conversion.
            // Photoshop 2025 can reject Resize/Translate on an artboard.
            fitVehicle(inserted, originalBounds, 'fit');
            inserted.name = originalName;
            inserted.opacity = originalOpacity;
            inserted.blendMode = originalBlend;
            inserted.visible = originalVisible;
            targetLayer.remove();
            return inserted;
        } catch (normalImageError) {
            // Leave the original target intact whenever embedding or fitting
            // fails.  The temporary embedded layer is safe to discard.
            if (inserted !== null) { try { inserted.remove(); } catch (removeInsertedError) {} }
            throw normalImageError;
        }
    }
    function textCacheToken(value) {
        var text = String(value), hash = 0;
        for (var index = 0; index < text.length; index++) hash = ((hash * 31) + text.charCodeAt(index)) & 0x7fffffff;
        return text.length + '_' + hash.toString(16);
    }
    function applySmartObjectText(document, targetLayer, textLayerName, textValue, fieldKey) {
        if (targetLayer.kind !== LayerKind.SMARTOBJECT) throw new Error('外部模板字段 [' + fieldKey + '] 的目标图层不是智能对象。');
        if (!payload.choiceCacheDirectory) throw new Error('智能对象文字缓存目录未初始化。');
        var cacheFile = new File(payload.choiceCacheDirectory + '/' + fieldKey + '_text_' + textCacheToken(textValue) + '.psd');
        var inner = null;
        try {
            if (!cacheFile.exists) {
                app.activeDocument = document;
                document.activeLayer = targetLayer;
                executeAction(sTID('placedLayerEditContents'), new ActionDescriptor(), DialogModes.NO);
                inner = app.activeDocument;
                var innerTextLayer = findLayerByName(inner, textLayerName);
                if (innerTextLayer === null) throw new Error('智能对象字段 [' + fieldKey + '] 内未找到文字图层：' + textLayerName);
                if (innerTextLayer.kind !== LayerKind.TEXT) throw new Error('智能对象字段 [' + fieldKey + '] 内的图层不是文字图层：' + textLayerName);
                innerTextLayer.textItem.contents = String(textValue);
                var psdOptions = new PhotoshopSaveOptions();
                psdOptions.layers = true;
                psdOptions.maximizeCompatibility = true;
                inner.saveAs(cacheFile, psdOptions, true, Extension.LOWERCASE);
                inner.close(SaveOptions.DONOTSAVECHANGES);
                inner = null;
            }
            app.activeDocument = document;
            replaceSmartObjectContents(document, targetLayer, cacheFile.fsName);
        } catch (textError) {
            if (inner !== null) { try { inner.close(SaveOptions.DONOTSAVECHANGES); } catch (closeError) {} }
            app.activeDocument = document;
            throw textError;
        }
    }
    function applySmartObjectChoice(document, targetLayer, selectedValue, options, fieldKey) {
        if (targetLayer.kind !== LayerKind.SMARTOBJECT) throw new Error('外部模板字段 [' + fieldKey + '] 的目标图层不是智能对象。');
        if (!payload.choiceCacheDirectory) throw new Error('智能对象选项缓存目录未初始化。');
        var safeValue = String(selectedValue).replace(/[^A-Za-z0-9_\-\u4e00-\u9fa5]/g, '_');
        var cacheFile = new File(payload.choiceCacheDirectory + '/' + fieldKey + '_' + safeValue + '.psd');
        var inner = null;
        try {
            app.activeDocument = document;
            var isolatedLayer = targetLayer;
            if (!cacheFile.exists) {
                // Read the embedded source, switch only the requested option,
                // and save a PSD copy. asCopy=true leaves the shared source untouched.
                app.activeDocument = document;
                document.activeLayer = isolatedLayer;
                executeAction(sTID('placedLayerEditContents'), new ActionDescriptor(), DialogModes.NO);
                inner = app.activeDocument;
                var optionLayers = [];
                for (var optionIndex = 0; optionIndex < options.length; optionIndex++) {
                    var optionLayer = findLayerByName(inner, options[optionIndex]);
                    if (optionLayer === null) throw new Error('智能对象字段 [' + fieldKey + '] 内未找到选项图层：' + options[optionIndex]);
                    optionLayers.push(optionLayer);
                }
                var matched = false;
                for (var visibilityIndex = 0; visibilityIndex < optionLayers.length; visibilityIndex++) {
                    var isSelected = options[visibilityIndex] === selectedValue;
                    optionLayers[visibilityIndex].visible = isSelected;
                    if (isSelected) matched = true;
                }
                if (!matched) throw new Error('智能对象字段 [' + fieldKey + '] 选择项无效：' + selectedValue);
                var psdOptions = new PhotoshopSaveOptions();
                psdOptions.layers = true;
                psdOptions.maximizeCompatibility = true;
                inner.saveAs(cacheFile, psdOptions, true, Extension.LOWERCASE);
                inner.close(SaveOptions.DONOTSAVECHANGES);
                inner = null;
            }
            app.activeDocument = document;
            replaceSmartObjectWithEmbeddedChoice(document, isolatedLayer, cacheFile.fsName, fieldKey);
        } catch (choiceError) {
            if (inner !== null) { try { inner.close(SaveOptions.DONOTSAVECHANGES); } catch (closeError) {} }
            app.activeDocument = document;
            throw choiceError;
        }
    }
    function replaceVehicleWithEmbeddedSmartObject(document, root, vehicle, sourcePath, mode) {
        // Do not call resize() or translate() here.  In some Photoshop 2025
        // artboard contexts those commands show “Transform is not available”.
        // Placing with the target layer selected inserts the PNG smart object in
        // the same layer group; we then remove only the configured source layer.
        var originalName = vehicle.name;
        var originalVisible = vehicle.visible, originalOpacity = vehicle.opacity, originalBlend = vehicle.blendMode;
        // The requested replacement behavior is delete-first: remove exactly
        // the configured vehicle layer, then place the PNG into its vehicle
        // group.  This avoids selecting an art layer for an unavailable
        // transform operation.
        var targetVehicleGroup = root.layerSets.getByName(payload.layerMap.vehicleGroup);
        var insertionAnchor = null;
        for (var siblingIndex = 0; siblingIndex < targetVehicleGroup.artLayers.length; siblingIndex++) {
            if (targetVehicleGroup.artLayers[siblingIndex] !== vehicle) { insertionAnchor = targetVehicleGroup.artLayers[siblingIndex]; break; }
        }
        if (insertionAnchor === null) throw new Error('车型图层组中没有可用于置入 PNG 的保留图层。');
        setStage('删除指定车型层');
        document.activeLayer = vehicle;
        vehicle.remove();
        // Place requires a normal art layer as the active insertion anchor in
        // Photoshop 2025.  Selecting a LayerSet here returns an invalid placed
        // object, so use the surviving sibling in the same vehicle group.
        document.activeLayer = insertionAnchor;
        setStage('直接置入 PNG 智能对象');
        var inserted = placeEmbeddedPng(document, sourcePath);
        setStage('确认 PNG 智能对象');
        // Deleting a child invalidates the group reference retained above;
        // reacquire it before examining the new smart object’s parent.
        var currentVehicleGroup = root.layerSets.getByName(payload.layerMap.vehicleGroup);
        setStage('验证 PNG 图层归属');
        if (inserted.parent.id !== currentVehicleGroup.id) {
            inserted.move(currentVehicleGroup, ElementPlacement.INSIDE);
            inserted = document.activeLayer;
        }
        if (inserted.parent.id !== currentVehicleGroup.id) throw new Error('置入的 PNG 未进入指定车型图层所在的图层组。');
        // Do not inspect or transform the placed object again.  Photoshop 2025
        // can invalidate the post-Place DOM handle in an artboard.  The PNG is
        // already an embedded smart object in the correct group, retaining its
        // native pixels with Photoshop's default visible/normal/100% settings.
        setStage('已完成 PNG 直接置入');
    }
    function findLayerIndex(layers, target) {
        for (var index = 0; index < layers.length; index++) if (layers[index] === target) return index;
        return -1;
    }
    function findLayerByName(container, name) {
        for (var layerIndex = 0; layerIndex < container.layers.length; layerIndex++) {
            var layer = container.layers[layerIndex];
            if (layer.name === name) return layer;
            if (layer.typename === 'LayerSet') {
                var child = findLayerByName(layer, name);
                if (child !== null) return child;
            }
        }
        return null;
    }
    function findLayerByPath(container, path) {
        if (!path || path.length < 1) return null;
        var current = container;
        for (var pathIndex = 0; pathIndex < path.length; pathIndex++) {
            if (current === null || current.typename !== 'LayerSet') return null;
            var pathPart = path[pathIndex];
            if (typeof pathPart === 'number') {
                if (pathPart < 0 || pathPart >= current.layers.length) return null;
                current = current.layers[pathPart];
            } else {
                // The first named node may sit inside a copied artboard wrapper.
                // Once found, remaining named nodes are resolved directly.
                current = pathIndex === 0 ? findLayerByName(current, String(pathPart)) : findDirectLayerByName(current, String(pathPart));
            }
        }
        return current;
    }
    function findExternalTargetLayer(root, field) {
        // A configured path is deliberately more specific than a display
        // name: templates commonly contain repeated names such as “图层 1”.
        // Use the saved relative path first, then fall back to the legacy
        // name lookup only when the path is unavailable in a copied artboard.
        if (field.layerPath && field.layerPath.length > 0) {
            var byPath = findLayerByPath(root, field.layerPath);
            if (byPath !== null) return byPath;
        }
        return findLayerByName(root, field.layer);
    }
    function hasDirectChoiceOptions(group, options) {
        if (group === null || group.typename !== 'LayerSet' || !options || options.length === 0) return false;
        for (var optionIndex = 0; optionIndex < options.length; optionIndex++) {
            if (findDirectLayerByName(group, normalizedChoiceName(options[optionIndex])) === null) return false;
        }
        return true;
    }
    function findLinkedChoiceTarget(root, anchorLayer, name, options, anchorPath) {
        // First try the exact sibling of the configured primary group. This
        // is the stable source-document location when the wrapper survives.
        if (anchorPath && anchorPath.length > 1) {
            var siblingPath = [];
            for (var siblingIndex = 0; siblingIndex < anchorPath.length - 1; siblingIndex++) siblingPath.push(anchorPath[siblingIndex]);
            siblingPath.push(name);
            var siblingByPath = findLayerByPath(root, siblingPath);
            if (siblingByPath !== null) return siblingByPath;
        }
        // Prefer the configured group's own ancestry. It prevents another
        // same-named layer elsewhere in a template from being selected first.
        // A copied/converted artboard can wrap the original template group,
        // or flatten a named wrapper into the primary group's parent.
        var cursor = anchorLayer;
        for (var parentDepth = 0; cursor !== null && parentDepth < 16; parentDepth++) {
            var parentGroup = null;
            try { parentGroup = cursor.parent; } catch (parentLookupError) { parentGroup = null; }
            if (parentGroup === null) break;
            if (parentGroup.typename === 'LayerSet') {
                var directTarget = findDirectLayerByName(parentGroup, name);
                if (directTarget !== null) return directTarget;
                // Some templates lose the wrapper group when converted to an
                // artboard. Their option image layers become direct siblings
                // of the configured text-choice group. Returning the parent
                // lets applyGroupChoice act on those direct option layers
                // while still leaving unrelated siblings untouched.
                if (hasDirectChoiceOptions(parentGroup, options)) return parentGroup;
                if (parentGroup === root) break;
            }
            cursor = parentGroup;
        }
        return findExternalTargetLayer(root, { layer: name, layerPath: null });
    }
    function normalizedChoiceName(value) {
        return String(value).replace(/^\s+|\s+$/g, '');
    }
    function findDirectLayerByName(group, name) {
        if (group === null || group.typename !== 'LayerSet') return null;
        var wanted = normalizedChoiceName(name);
        for (var directIndex = 0; directIndex < group.layers.length; directIndex++) {
            if (normalizedChoiceName(group.layers[directIndex].name) === wanted) return group.layers[directIndex];
        }
        return null;
    }
    function applyGroupChoice(group, selectedValue, options, key, deleteUnselected) {
        if (group === null || group.typename !== 'LayerSet') throw new Error('外部模板字段 [' + key + '] 的目标必须是图层组。');
        if (!options || options.length < 2) throw new Error('外部模板字段 [' + key + '] 缺少可选项。');
        var wanted = normalizedChoiceName(selectedValue);
        var hasSelection = wanted !== '';
        var chosen = null;
        var candidates = [];
        for (var optionIndex = 0; optionIndex < options.length; optionIndex++) {
            var optionName = normalizedChoiceName(options[optionIndex]);
            var candidate = findDirectLayerByName(group, optionName);
            if (candidate === null) throw new Error('外部模板字段 [' + key + '] 找不到选项图层：' + optionName);
            var show = hasSelection && optionName === wanted;
            candidates.push({ layer: candidate, show: show });
            if (show) chosen = candidate;
        }
        for (var candidateIndex = 0; candidateIndex < candidates.length; candidateIndex++) {
            if (hasSelection && deleteUnselected === true && !candidates[candidateIndex].show) candidates[candidateIndex].layer.remove();
            else candidates[candidateIndex].layer.visible = candidates[candidateIndex].show;
        }
        if (!hasSelection) return null;
        if (chosen === null) throw new Error('外部模板字段 [' + key + '] 的选择无效：' + selectedValue);
        return chosen;
    }
    function applyChildGroupChoice(group, selectedParent, selectedChild, parentOptions, childOrder, key) {
        var selectedGroup = applyGroupChoice(group, selectedParent, parentOptions, key, false);
        if (!childOrder || childOrder.length !== 3) throw new Error('外部模板字段 [' + key + '] 的 childOrder 必须为三个层级。');
        var wanted = normalizedChoiceName(selectedChild);
        var found = false;
        for (var childIndex = 0; childIndex < selectedGroup.layers.length; childIndex++) {
            var showChild = childIndex < childOrder.length && normalizedChoiceName(childOrder[childIndex]) === wanted;
            selectedGroup.layers[childIndex].visible = showChild;
            if (showChild) found = true;
        }
        if (!found) throw new Error('外部模板字段 [' + key + '] 找不到大中小选择：' + selectedChild);
    }
    function applyDependentGroupChoice(group, selectedParent, selectedChild, parentOptions, childGroupSuffix, childOptions, key) {
        var selectedModelGroup = applyGroupChoice(group, selectedParent, parentOptions, key, false);
        if (selectedModelGroup === null) throw new Error('外部模板字段 [' + key + '] 缺少型号组选择。');
        var childGroupName = String(selectedParent) + '-' + String(childGroupSuffix);
        var childGroup = findDirectLayerByName(selectedModelGroup, childGroupName);
        if (childGroup === null || childGroup.typename !== 'LayerSet') throw new Error('外部模板字段 [' + key + '] 找不到子组：' + childGroupName);
        // Some source templates keep an entire -1/-2 subgroup hidden by
        // default (not only its large/medium/small children). The chosen
        // option must also reveal that parent subgroup.
        childGroup.visible = true;
        applyGroupChoice(childGroup, selectedChild, childOptions, key + ' / ' + childGroupName, false);
    }
    function isArtboardLayerSet(layer) {
        if (layer === null || layer.typename !== 'LayerSet') return false;
        try {
            var artboardReference = new ActionReference();
            artboardReference.putIdentifier(cTID('Lyr '), layer.id);
            return executeActionGet(artboardReference).hasKey(sTID('artboard'));
        } catch (artboardLookupError) { return false; }
    }
    function resolveTemplateRoot(document) {
        var configuredRoot = payload.layerMap.rootGroup;
        if (configuredRoot !== '__DOCUMENT_ROOT__') return document.layerSets.getByName(configuredRoot);
        // A prebuilt wrapper is the fastest path when the template has one.
        try { return document.layerSets.getByName('__BATCH_DOCUMENT_ROOT__'); } catch (noPrebuiltRoot) {}
        // Current supplied PSDs are already independent 2000×2000 artboards.
        // Copy that artboard only; unrelated document-root helper groups must
        // not be mixed into the generated artboard.
        for (var rootLayerIndex = 0; rootLayerIndex < document.layers.length; rootLayerIndex++) {
            if (isArtboardLayerSet(document.layers[rootLayerIndex])) return document.layers[rootLayerIndex];
        }
        // Do not move document-level LayerSets. Photoshop rejects that operation
        // for many PSDs with “非法参数”. The caller copies document-root layers
        // directly into each destination artboard group instead.
        return null;
    }
    function copyDocumentRootAsGroup(source, destination, name) {
        var copiedLayerIds = [];
        // document.layers[0] is the visual top. Inserting bottom-to-top at the
        // destination document root preserves the original stacking order.
        for (var index = source.layers.length - 1; index >= 0; index--) {
            var original = source.layers[index];
            // Photoshop only allows a layer to be copied from the front
            // document. Copy it to the destination document root first: it
            // cannot copy a top-level LayerSet directly into another LayerSet.
            app.activeDocument = source;
            if (original.typename === 'ArtLayer') {
                try { if (original.isBackgroundLayer) original.isBackgroundLayer = false; } catch (backgroundConversionError) {}
            }
            var copiedLayer = original.duplicate(destination, ElementPlacement.PLACEATBEGINNING);
            copiedLayerIds.push(copiedLayer.id);
        }
        if (copiedLayerIds.length === 0) throw new Error('模板没有可复制的顶层图层。');
        app.activeDocument = destination;
        function selectLayerById(layerId, append) {
            var selectDescriptor = new ActionDescriptor();
            var selectReference = new ActionReference();
            selectReference.putIdentifier(cTID('Lyr '), layerId);
            selectDescriptor.putReference(cTID('null'), selectReference);
            selectDescriptor.putBoolean(cTID('MkVs'), false);
            if (append) selectDescriptor.putEnumerated(sTID('selectionModifier'), sTID('selectionModifierType'), sTID('addToSelectionContinuous'));
            executeAction(cTID('slct'), selectDescriptor, DialogModes.NO);
        }
        for (var copiedIndex = 0; copiedIndex < copiedLayerIds.length; copiedIndex++) selectLayerById(copiedLayerIds[copiedIndex], copiedIndex > 0);
        // The native Make-LayerSet action is the only reliable way to wrap a
        // mixture of document-level ArtLayers and LayerSets in Photoshop 2025.
        var makeDescriptor = new ActionDescriptor();
        var makeReference = new ActionReference();
        makeReference.putClass(sTID('layerSection'));
        makeDescriptor.putReference(cTID('null'), makeReference);
        var fromReference = new ActionReference();
        fromReference.putEnumerated(cTID('Lyr '), cTID('Ordn'), cTID('Trgt'));
        makeDescriptor.putReference(cTID('From'), fromReference);
        executeAction(cTID('Mk  '), makeDescriptor, DialogModes.NO);
        var group = destination.activeLayer;
        if (group === null || group.typename !== 'LayerSet') throw new Error('无法将模板顶层内容编组。');
        group.name = name;
        return group;
    }
    function updateTemplateCopy(document, root, job, vehicleLayerIndex) {
        if (payload.templateMode === 'externalTemplatePackage') {
            var externalFields = payload.layerMap.fields;
            for (var externalIndex = 0; externalIndex < externalFields.length; externalIndex++) {
                var externalField = externalFields[externalIndex];
                var targetLayer = findExternalTargetLayer(root, externalField);
                if (targetLayer === null) throw new Error('找不到外部模板字段 [' + externalField.key + '] 的图层：' + externalField.layer + '。请确认图层名称或 layerPath 定位信息。');
                var externalValue = job.values[externalField.key];
                if (externalField.type === 'text') {
                    if (targetLayer.kind !== LayerKind.TEXT) throw new Error('外部模板字段 [' + externalField.key + '] 的目标图层不是文字图层。');
                    // Opt-in blank handling: leave all established text
                    // behavior unchanged unless the manifest specifically
                    // requests that an empty value hides its text layer.
                    if (externalField.hideWhenEmpty === true && (externalValue === null || externalValue === undefined || String(externalValue) === '')) {
                        targetLayer.visible = false;
                    } else {
                        if (externalField.hideWhenEmpty === true) targetLayer.visible = true;
                        targetLayer.textItem.contents = externalValue;
                    }
                } else if (externalField.type === 'image') {
                    if (externalValue === null || externalValue === undefined || externalValue === '') {
                        if (externalField.required !== false) throw new Error('外部模板字段 [' + externalField.key + '] 缺少 PNG 图片。');
                        continue;
                    }
                    setStage('替换外部图片图层 ' + externalField.layer + ' / ' + job.sequence);
                    if (targetLayer.kind === LayerKind.SMARTOBJECT) {
                        replaceSmartObjectContents(document, targetLayer, externalValue);
                    } else if (targetLayer.kind === LayerKind.NORMAL) {
                        replaceNormalLayerWithEmbeddedImage(document, targetLayer, externalValue, externalField.key);
                    } else {
                        throw new Error('外部模板字段 [' + externalField.key + '] 的目标图层必须是智能对象或普通像素图层。');
                    }
                } else if (externalField.type === 'smartobjecttext') {
                    if (!externalField.innerTextLayer) throw new Error('外部模板字段 [' + externalField.key + '] 缺少智能对象内部文字图层定义。');
                    if (externalValue === null || externalValue === undefined || externalValue === '') {
                        if (externalField.required !== false) throw new Error('外部模板字段 [' + externalField.key + '] 缺少文字内容。');
                        continue;
                    }
                    setStage('替换智能对象文字 ' + externalField.layer + ' / ' + job.sequence);
                    applySmartObjectText(document, targetLayer, externalField.innerTextLayer, externalValue, externalField.key);
                } else if (externalField.type === 'smartobjectchoice') {
                    if (!externalField.options || externalField.options.length < 2) throw new Error('外部模板字段 [' + externalField.key + '] 缺少可选项。');
                    setStage('设置智能对象选项 ' + externalField.layer + ' / ' + job.sequence);
                    applySmartObjectChoice(document, targetLayer, externalValue, externalField.options, externalField.key);
                } else if (externalField.type === 'groupchoice') {
                    setStage('设置型号组 ' + externalField.layer + ' / ' + job.sequence);
                    applyGroupChoice(targetLayer, externalValue, externalField.options, externalField.key, false);
                    var linkedLayers = externalField.linkedLayers || [];
                    for (var linkedIndex = 0; linkedIndex < linkedLayers.length; linkedIndex++) {
                        var linkedName = String(linkedLayers[linkedIndex]);
                        var linkedTarget = findLinkedChoiceTarget(root, targetLayer, linkedName, externalField.options, externalField.layerPath);
                        if (linkedTarget === null) throw new Error('外部模板字段 [' + externalField.key + '] 找不到联动图层：' + linkedName);
                        applyGroupChoice(linkedTarget, externalValue, externalField.options, externalField.key + ' / ' + linkedName, false);
                    }
                    var linkedDeleteLayers = externalField.linkedDeleteLayers || [];
                    for (var linkedDeleteIndex = 0; linkedDeleteIndex < linkedDeleteLayers.length; linkedDeleteIndex++) {
                        var linkedDeleteName = String(linkedDeleteLayers[linkedDeleteIndex]);
                        var linkedDeleteTarget = findLinkedChoiceTarget(root, targetLayer, linkedDeleteName, externalField.options, externalField.layerPath);
                        if (linkedDeleteTarget === null) throw new Error('外部模板字段 [' + externalField.key + '] 找不到联动删除图层：' + linkedDeleteName);
                        applyGroupChoice(linkedDeleteTarget, externalValue, externalField.options, externalField.key + ' / ' + linkedDeleteName, true);
                    }
                } else if (externalField.type === 'childgroupchoice') {
                    if (!externalField.parentField) throw new Error('外部模板字段 [' + externalField.key + '] 缺少 parentField。');
                    var selectedParent = job.values[externalField.parentField];
                    var parentField = null;
                    for (var parentFieldIndex = 0; parentFieldIndex < externalFields.length; parentFieldIndex++) {
                        if (externalFields[parentFieldIndex].key === externalField.parentField) { parentField = externalFields[parentFieldIndex]; break; }
                    }
                    if (parentField === null || parentField.type !== 'groupchoice' || !parentField.options) throw new Error('外部模板字段 [' + externalField.key + '] 找不到对应的型号组定义。');
                    setStage('设置大中小 ' + externalField.layer + ' / ' + job.sequence);
                    applyChildGroupChoice(targetLayer, selectedParent, externalValue, parentField.options, externalField.childOrder, externalField.key);
                } else if (externalField.type === 'dependentgroupchoice') {
                    if (!externalField.parentField || !externalField.childGroupSuffix) throw new Error('外部模板字段 [' + externalField.key + '] 缺少 parentField 或 childGroupSuffix。');
                    var dependentParentValue = job.values[externalField.parentField];
                    var dependentParentField = null;
                    for (var dependentParentIndex = 0; dependentParentIndex < externalFields.length; dependentParentIndex++) {
                        if (externalFields[dependentParentIndex].key === externalField.parentField) { dependentParentField = externalFields[dependentParentIndex]; break; }
                    }
                    if (dependentParentField === null || dependentParentField.type !== 'groupchoice' || !dependentParentField.options) throw new Error('外部模板字段 [' + externalField.key + '] 找不到对应的型号组定义。');
                    setStage('设置雨刮大中小 ' + externalField.layer + ' / ' + job.sequence);
                    applyDependentGroupChoice(targetLayer, dependentParentValue, externalValue, dependentParentField.options, externalField.childGroupSuffix, externalField.options, externalField.key);
                } else {
                    throw new Error('外部模板字段 [' + externalField.key + '] 的类型无效。');
                }
            }
            return;
        }
        if (payload.templateMode === 'twoImageVehicleTemplate') {
            var vehicleModel = findLayerByName(root, payload.layerMap.modelLayer);
            var vehicleYear = findLayerByName(root, payload.layerMap.yearLayer);
            var car1 = findLayerByName(root, payload.layerMap.car1Layer);
            var car2 = findLayerByName(root, payload.layerMap.car2Layer);
            if (vehicleModel === null || vehicleYear === null) throw new Error('找不到车型模板的型号或年份文字图层。');
            if (vehicleModel.kind !== LayerKind.TEXT || vehicleYear.kind !== LayerKind.TEXT) throw new Error('车型模板的型号或年份图层不是文字图层。');
            if (car1 === null || car2 === null) throw new Error('找不到车型模板的车1或车2智能对象图层。');
            if (car1.kind !== LayerKind.SMARTOBJECT || car2.kind !== LayerKind.SMARTOBJECT) throw new Error('车1或车2不是智能对象，已停止以避免改变图层性质。');
            vehicleModel.textItem.contents = job.model;
            vehicleYear.textItem.contents = job.year;
            setStage('替换车1智能对象 ' + job.sequence);
            replaceSmartObjectContents(document, car1, job.car1Image);
            setStage('替换车2智能对象 ' + job.sequence);
            replaceSmartObjectContents(document, car2, job.car2Image);
            return;
        }
        if (payload.templateMode === 'sizeTextTemplate') {
            var sizeTitle = findLayerByName(root, payload.layerMap.titleLayer);
            var rearWiper = findLayerByName(root, payload.layerMap.rearWiperLayer);
            var frontWiper1 = findLayerByName(root, payload.layerMap.frontWiper1Layer);
            var frontWiper2 = findLayerByName(root, payload.layerMap.frontWiper2Layer);
            if (sizeTitle === null || rearWiper === null || frontWiper1 === null || frontWiper2 === null) throw new Error('找不到尺寸图模板的标题、后刮1、前刮1或前刮2文字图层。');
            if (sizeTitle.kind !== LayerKind.TEXT || rearWiper.kind !== LayerKind.TEXT || frontWiper1.kind !== LayerKind.TEXT || frontWiper2.kind !== LayerKind.TEXT) throw new Error('尺寸图模板的目标图层必须全部为文字图层。');
            sizeTitle.textItem.contents = job.title;
            rearWiper.textItem.contents = job.rearWiper1;
            frontWiper1.textItem.contents = job.frontWiper1;
            frontWiper2.textItem.contents = job.frontWiper2;
            return;
        }
        var info = root.layerSets.getByName(payload.layerMap.infoGroup);
        var brand = info.artLayers.getByName(payload.layerMap.brandLayer);
        var model = info.artLayers.getByName(payload.layerMap.modelLayer);
        var year = info.artLayers.getByName(payload.layerMap.yearLayer);
        var additionalInfo = findLayerByName(info, payload.layerMap.additionalInfoLayer);
        if (additionalInfo === null) additionalInfo = findLayerByName(root, payload.layerMap.additionalInfoLayer);
        if (additionalInfo === null) throw new Error('找不到附加信息目标文字图层“' + payload.layerMap.additionalInfoLayer + '”。');
        if (brand.kind !== LayerKind.TEXT || model.kind !== LayerKind.TEXT || year.kind !== LayerKind.TEXT || additionalInfo.kind !== LayerKind.TEXT) throw new Error('品牌、型号、年份或附加信息图层不是文字图层。');
        brand.textItem.contents = job.brand;
        model.textItem.contents = job.model;
        year.textItem.contents = job.year;
        additionalInfo.textItem.contents = job.additionalInfo;
        var vehicleLayers = root.layerSets.getByName(payload.layerMap.vehicleGroup).artLayers;
        var vehicle = null;
        try { vehicle = vehicleLayers.getByName(payload.layerMap.vehicleLayer); }
        catch (renumberedVehicleLayer) {
            // Photoshop renumbers generic names such as “图层 2” when a group
            // is duplicated into a new document.  The source-layer index is
            // stable, so use it when the original display name no longer exists.
            if (vehicleLayerIndex >= 0 && vehicleLayerIndex < vehicleLayers.length) vehicle = vehicleLayers[vehicleLayerIndex];
        }
        if (vehicle === null) throw new Error('找不到指定车型图层，也无法按源模板层序号定位。');
        if (vehicle.kind === LayerKind.SMARTOBJECT) {
            // 新模板中的“车图”是智能对象：直接替换其内容，完整保留原图层的
            // 位置、缩放、蒙版、混合模式和其他非像素属性。
            setStage('替换车图智能对象 ' + job.sequence);
            replaceSmartObjectContents(document, vehicle, job.vehicleImage);
            return;
        }
        if (vehicle.kind !== LayerKind.NORMAL) throw new Error('指定车型图层必须是智能对象或普通像素图层。');
        setStage('定位指定车型层 ' + job.sequence);
        document.activeLayer = vehicle;
        replaceVehicleWithEmbeddedSmartObject(document, root, vehicle, job.vehicleImage, job.vehicleFit);
    }
    try {
        setStage('打开源模板');
        source = app.open(new File(payload.templatePath));
        setStage('定位模板组');
        var sourceRoot = resolveTemplateRoot(source);
        var vehicleLayerIndex = -1;
        if (payload.templateMode !== 'twoImageVehicleTemplate' && payload.templateMode !== 'sizeTextTemplate' && payload.templateMode !== 'externalTemplatePackage') {
            var sourceVehicleLayers = sourceRoot.layerSets.getByName(payload.layerMap.vehicleGroup).artLayers;
            var sourceVehicle = sourceVehicleLayers.getByName(payload.layerMap.vehicleLayer);
            vehicleLayerIndex = findLayerIndex(sourceVehicleLayers, sourceVehicle);
            if (vehicleLayerIndex < 0) throw new Error('无法记录源模板指定车型图层的层序号。');
        }
        var count = payload.jobs.length;
        progressTotal = count;
        var rows = Math.ceil(count / payload.columns);
        var canvasWidth = payload.columns * payload.width + (payload.columns - 1) * payload.gap;
        var canvasHeight = rows * payload.height + (rows - 1) * payload.gap;
        setStage('新建总画板文档');
        batch = app.documents.add(UnitValue(canvasWidth, 'px'), UnitValue(canvasHeight, 'px'), 72, payload.documentName, NewDocumentMode.RGB, DocumentFill.TRANSPARENT, 1, BitsPerChannelType.EIGHT);
        var initialLayer = batch.activeLayer;
        var names = [];
        for (var index = 0; index < count; index++) {
            var job = payload.jobs[index];
            var column = index % payload.columns, row = Math.floor(index / payload.columns);
            var left = column * (payload.width + payload.gap), top = row * (payload.height + payload.gap);
            var artboardName = (payload.templateMode === 'twoImageVehicleTemplate' || payload.templateMode === 'sizeTextTemplate' || payload.templateMode === 'externalTemplatePackage') ? job.artboardName : (pad(job.sequence) + '_' + safeName(job.brand) + '_' + safeName(job.model) + '_' + safeName(job.year));
            waitWhilePaused(index, count, artboardName);
            progressCurrent = index + 1; progressArtboardName = artboardName;
            writeProgress('正在生成画板');
            // Photoshop only permits duplication from the frontmost document.
            setStage('激活源模板 ' + artboardName);
            setStage('复制模板组至总画板文档 ' + artboardName);
            var templateCopy = null;
            if (sourceRoot !== null) {
                app.activeDocument = source;
                source.activeLayer = sourceRoot;
                templateCopy = sourceRoot.duplicate(batch, ElementPlacement.PLACEATBEGINNING);
            } else {
                templateCopy = copyDocumentRootAsGroup(source, batch, '__BATCH_TEMPLATE_COPY__');
            }
            setStage('激活总画板文档 ' + artboardName);
            app.activeDocument = batch;
            batch.activeLayer = templateCopy;
            if (index === 0 && initialLayer !== templateCopy) { try { initialLayer.remove(); } catch (ignore) {} }
            // Do not move the group with translate(): Photoshop 2025 can
            // reject it as an unavailable Transform command.  The native
            // artboard conversion below receives the final rectangle and
            // positions the converted artboard without a layer transform.
            var requiresPreArtboardChoice = false;
            if (payload.templateMode === 'externalTemplatePackage') {
                for (var fieldIndex = 0; fieldIndex < payload.layerMap.fields.length; fieldIndex++) {
                    var preArtboardType = payload.layerMap.fields[fieldIndex].type;
                    if (preArtboardType === 'smartobjectchoice' || preArtboardType === 'smartobjecttext' || preArtboardType === 'image') { requiresPreArtboardChoice = true; break; }
                }
            }
            if (requiresPreArtboardChoice) {
                setStage('预处理需变换素材 ' + artboardName);
                updateTemplateCopy(batch, templateCopy, job, vehicleLayerIndex);
            }
            setStage('转换为画板 ' + artboardName);
            templateCopy = convertLayerGroupToArtboard(batch, templateCopy, artboardName, left, top, payload.width, payload.height);
            if (!requiresPreArtboardChoice) {
                setStage('替换文字 ' + artboardName);
                updateTemplateCopy(batch, templateCopy, job, vehicleLayerIndex);
            }
            setStage('完成素材与文字替换 ' + artboardName);
            names.push(artboardName);
            writeProgress('已完成画板');
        }
        if (hasExportFormat('PSB')) {
            setStage('保存总 PSB');
            saveAsPsb(batch, payload.outputPath);
        }
        exportArtboards(batch, names);
        setStage('完成导出');
        // 当前分卷保存完成，不代表整个批量任务完成；父任务会继续下一份 PSB。
        writeProgress('分卷已保存');
        return 'SAVED|' + count + '|' + names.join(';');
    } catch (error) {
        stage = '失败：' + error.message + '；行号：' + error.line;
        writeProgress('失败');
        throw new Error('失败步骤：' + stage + '；详情：' + error.message + '；行号：' + error.line);
    } finally {
        if (source !== null) { try { source.close(SaveOptions.DONOTSAVECHANGES); } catch (sourceCloseError) {} }
        if (batch !== null) { try { batch.close(SaveOptions.DONOTSAVECHANGES); } catch (batchCloseError) {} }
    }
}())
"@

function Get-ProgressValueMap {
    $map = @{}
    try {
        foreach ($line in @(Get-Content -LiteralPath $progressPath -Encoding UTF8 -ErrorAction Stop)) {
            $separator = $line.IndexOf('=')
            if ($separator -gt 0) { $map[$line.Substring(0, $separator)] = $line.Substring($separator + 1) }
        }
    }
    catch { }
    return $map
}

function Invoke-PhotoshopJavaScriptWithProgress {
    param([string]$ProgId, [string]$JavaScript)
    $runspace = $null; $worker = $null
    try {
        $runspace = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
        $runspace.ApartmentState = [System.Threading.ApartmentState]::STA
        $runspace.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $runspace.Open()
        $worker = [PowerShell]::Create()
        $worker.Runspace = $runspace
        $workerScript = @'
param([string]$AutomationProgId, [string]$ScriptText)
$ErrorActionPreference = 'Stop'
$app = $null
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($AutomationProgId) } catch { }
if ($null -eq $app) { $app = New-Object -ComObject $AutomationProgId }
    # Never interrupt an operator's open Photoshop task.  When the existing
    # instance is busy, Photoshop rejects automation calls with RPC_E_CALL_REJECTED;
    # keep the submitted batch queued and retry for up to one hour.
    $busyDeadline = (Get-Date).AddMinutes(60)
do {
    try { return [pscustomobject]@{ Result = [string]$app.DoJavaScript($ScriptText) } }
    catch {
        if ($_.Exception.HResult -ne -2147417846 -or (Get-Date) -ge $busyDeadline) { throw }
        Start-Sleep -Seconds 1
    }
} while ($true)
'@
        [void]$worker.AddScript($workerScript)
        [void]$worker.AddArgument($ProgId)
        [void]$worker.AddArgument($JavaScript)
        $async = $worker.BeginInvoke()
        $lastConsoleKey = ''
        while (-not $async.IsCompleted) {
            $progress = Get-ProgressValueMap
            $status = [string]$progress['status']; $current = [string]$progress['current']; $total = [string]$progress['total']
            $fileName = [string]$progress['fileName']; $fileRange = [string]$progress['fileRange']; $artboardName = [string]$progress['artboardName']
            $consoleKey = $status + '|' + $current + '|' + $fileName + '|' + $fileRange
            if (-not [string]::IsNullOrWhiteSpace($status) -and $consoleKey -ne $lastConsoleKey) {
                $fileLabel = if ([string]::IsNullOrWhiteSpace($fileRange)) { $fileName } else { $fileRange }
                if ($status -eq '正在生成画板') {
                    Write-Host "分卷 $fileLabel：正在生成第 $current/$total 个画板：$artboardName" -ForegroundColor Cyan
                } elseif ($status -eq '已完成画板') {
                    Write-Host "分卷 $fileLabel：已完成第 $current/$total 个画板：$artboardName" -ForegroundColor Green
                } elseif ($status -eq '已暂停') {
                    Write-Host "分卷 $fileLabel：已暂停在第 $current/$total 个画板。点击“继续生成”后将处理该画板。" -ForegroundColor Yellow
                } elseif ($status -eq '继续生成') {
                    Write-Host "分卷 $fileLabel：已继续生成，第 $current/$total 个画板。" -ForegroundColor Cyan
                } elseif ($status -eq '已保存' -or $status -eq '全部完成') {
                    Write-Host "分卷 $fileLabel：$status。" -ForegroundColor Green
                }
                $lastConsoleKey = $consoleKey
            }
            Start-Sleep -Milliseconds 250
        }
        $output = $worker.EndInvoke($async)
        if ($null -eq $output -or $output.Count -lt 1) { throw 'Photoshop 未返回脚本执行结果。' }
        return [string]$output[$output.Count - 1].Result
    }
    finally {
        if ($null -ne $worker) { $worker.Dispose() }
        if ($null -ne $runspace) { $runspace.Close(); $runspace.Dispose() }
    }
}

$connection = Connect-Photoshop -ExecutablePath $photoshopExecutable -ProgId $photoshopProgId -ExpectedVersionPrefix $expectedVersion
$application = $connection.Application
$firstArtboardName = if ($preparedJobs.Count -gt 0) { [string]$preparedJobs[0].artboardName } else { '' }
Write-RunProgress -Status '等待 Photoshop 空闲' -Stage 'Photoshop 正在执行其它任务；本批处理会在其完成后自动开始，不会中断当前任务。' -Current 0 -Total $initialArtboardTotal -ArtboardName $firstArtboardName -FileRange $configuredRange -PsbIndex $configuredPsbIndex -PsbTotal $configuredPsbTotal -OverallCurrent 0 -OverallTotal $preparedJobs.Count
$result = Invoke-PhotoshopJavaScriptWithProgress -ProgId $connection.ProgId -JavaScript $javaScript
if ($result -notlike 'SAVED|*' -or (($exportFormats -contains 'PSB') -and -not (Test-Path -LiteralPath $outputPath -PathType Leaf))) {
    throw "未确认保存成功：$result"
}

if ($deleteTemporaryPsb -and (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
    Remove-Item -LiteralPath $outputPath -Force
}

$logPath = Join-Path $logDirectory ('artboards-' + $startedAt.ToString('yyyyMMdd-HHmmss') + '.json')
[pscustomobject]@{
    startedAt = $startedAt.ToString('o')
    completedAt = (Get-Date).ToString('o')
    expectedPhotoshopVersionPrefix = $expectedVersion
    photoshopProgId = $photoshopProgId
    templatePath = $templatePath
    outputPath = $outputPath
    artboardCount = $preparedJobs.Count
    result = $result
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $logPath -Encoding UTF8

Write-Host "已保存总画板 PSB：$outputPath" -ForegroundColor Green
Write-Host "运行日志：$logPath" -ForegroundColor Cyan
