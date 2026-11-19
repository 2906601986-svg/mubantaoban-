[CmdletBinding()]
param(
    [switch]$CheckOnly,
    [switch]$Reconfigure,
    [string]$PhotoshopPath,
    [switch]$StartupPreview
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$packageRoot = Split-Path -Parent $PSScriptRoot
$settingsFolder = Join-Path $PSScriptRoot '配置'
$timeGatePath = Join-Path $PSScriptRoot '使用期限检查.ps1'
$timeGateAlreadyChecked = ($env:REPLACE_TIME_GATE_PASSED -eq '1')
if (-not $timeGateAlreadyChecked) {
    if (-not (Test-Path -LiteralPath $timeGatePath -PathType Leaf)) {
        throw '缺少使用期限检查文件，脚本无法启动。'
    }
    & $timeGatePath
}
$settingsPath = Join-Path $settingsFolder 'photoshop-connection.json'
$accessStatePath = Join-Path $settingsFolder 'access-cycle.json'
$accessIntervalDays = 30
$accessTokenFragment = '031216'
$splashAssetPath = Join-Path $PSScriptRoot '启动资源\br-particle-logo.png'
$splashProgressAssetPath = Join-Path $PSScriptRoot '启动资源\replace-photonic-progress.png'

function Get-StringProperty {
    param([object]$Object, [string]$Name)

    if ($null -eq $Object) { return '' }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return [string]$property.Value
}

function Get-NormalizedPath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    return ([System.IO.Path]::GetFullPath($Path.Trim().Trim('"'))).TrimEnd('\\').ToLowerInvariant()
}

function Get-PhotoshopExecutableFromServerText {
    param([string]$ServerText)

    if ([string]::IsNullOrWhiteSpace($ServerText)) { return '' }
    $quoted = [regex]::Match($ServerText, '"(?<exe>[A-Za-z]:\\[^\"]*?Photoshop\.exe)"', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($quoted.Success) { return $quoted.Groups['exe'].Value }

    $plain = [regex]::Match($ServerText, '(?<exe>[A-Za-z]:\\.*?Photoshop\.exe)', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($plain.Success) { return $plain.Groups['exe'].Value }
    return ''
}

function Get-PhotoshopVersionPrefix {
    param([string]$Executable)

    try {
        $versionText = [string](Get-Item -LiteralPath $Executable -ErrorAction Stop).VersionInfo.ProductVersion
        $match = [regex]::Match($versionText, '(?<major>\d+)(?:\.|$)')
        if ($match.Success) { return $match.Groups['major'].Value + '.' }
    }
    catch { }
    return ''
}

function Get-PhotoshopComRegistrations {
    $progIds = [System.Collections.Generic.List[string]]::new()
    [void]$progIds.Add('Photoshop.Application')
    try {
        $keys = @(Get-ChildItem -LiteralPath 'Registry::HKEY_CLASSES_ROOT' -ErrorAction Stop |
            Where-Object { $_.PSChildName -match '^Photoshop\.Application\.\d+$' })
        foreach ($key in $keys) {
            if (-not $progIds.Contains($key.PSChildName)) {
                [void]$progIds.Add($key.PSChildName)
            }
        }
    }
    catch { }

    $registrations = @()
    foreach ($progId in $progIds) {
        try {
            $classKey = Get-Item -LiteralPath ('Registry::HKEY_CLASSES_ROOT\\' + $progId + '\\CLSID') -ErrorAction Stop
            $clsid = [string]$classKey.GetValue('')
            if ([string]::IsNullOrWhiteSpace($clsid)) { continue }
            $serverKey = Get-Item -LiteralPath ('Registry::HKEY_CLASSES_ROOT\\CLSID\\' + $clsid + '\\LocalServer32') -ErrorAction Stop
            $executable = Get-PhotoshopExecutableFromServerText -ServerText ([string]$serverKey.GetValue(''))
            if ([string]::IsNullOrWhiteSpace($executable) -or -not (Test-Path -LiteralPath $executable -PathType Leaf)) { continue }

            $registrations += [pscustomobject]@{
                ProgId = $progId
                Executable = [System.IO.Path]::GetFullPath($executable)
                VersionPrefix = Get-PhotoshopVersionPrefix -Executable $executable
            }
        }
        catch { }
    }
    return @($registrations)
}

function Get-PhotoshopRegistrationForExecutable {
    param([string]$Executable)

    $target = Get-NormalizedPath -Path $Executable
    if ([string]::IsNullOrWhiteSpace($target)) { return $null }
    $matches = @(Get-PhotoshopComRegistrations | Where-Object { (Get-NormalizedPath -Path $_.Executable) -eq $target })
    if ($matches.Count -eq 0) { return $null }

    $versionSpecific = @($matches |
        Where-Object { $_.ProgId -match '^Photoshop\.Application\.\d+$' } |
        Sort-Object { [int]($_.ProgId -replace '^Photoshop\.Application\.', '') } -Descending)
    if ($versionSpecific.Count -gt 0) { return $versionSpecific[0] }
    return $matches[0]
}

function Get-RegisteredPhotoshop {
    $registrations = @(Get-PhotoshopComRegistrations)
    if ($registrations.Count -eq 0) {
        throw '未找到已注册自动化接口的桌面版 Photoshop。'
    }
    return @($registrations | Sort-Object { [int](($_.VersionPrefix -replace '\.', '') -as [int]) } -Descending)[0]
}

function Test-PhotoshopAutomation {
    param([pscustomobject]$Connection)

    $application = $null
    $connectedProgId = ''
    $lastError = $null
    $candidateProgIds = @($Connection.ProgId)
    foreach ($registration in @(Get-PhotoshopComRegistrations | Where-Object { (Get-NormalizedPath -Path $_.Executable) -eq (Get-NormalizedPath -Path $Connection.Executable) })) {
        if ($candidateProgIds -notcontains $registration.ProgId) { $candidateProgIds += $registration.ProgId }
    }
    try {
        # First attach to a Photoshop instance that is already running.
        foreach ($progId in $candidateProgIds) {
            try {
                $application = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
                if ($null -ne $application) { $connectedProgId = $progId; break }
            }
            catch { $lastError = $_ }
        }

        # Next request the registered version-specific COM server. This keeps
        # the connection tied to the Photoshop.exe selected by the user.
        if ($null -eq $application) {
            foreach ($progId in $candidateProgIds) {
                try {
                    $application = New-Object -ComObject $progId -ErrorAction Stop
                    $connectedProgId = $progId
                    break
                }
                catch { $lastError = $_ }
            }
        }

        # Some Photoshop installs expose COM only after a normal process has
        # started. Launch the selected executable once, then poll the same
        # registered interfaces before declaring the connection unavailable.
        if ($null -eq $application) {
            try { Start-Process -FilePath $Connection.Executable | Out-Null } catch { $lastError = $_ }
            $deadline = (Get-Date).AddSeconds(12)
            do {
                foreach ($progId in $candidateProgIds) {
                    try {
                        $application = New-Object -ComObject $progId -ErrorAction Stop
                        $connectedProgId = $progId
                        break
                    }
                    catch { $lastError = $_ }
                }
                if ($null -ne $application) { break }
                Start-Sleep -Milliseconds 500
            } while ((Get-Date) -lt $deadline)
        }
        if ($null -eq $application) {
            $reason = if ($null -ne $lastError) { $lastError.Exception.Message } else { '未返回自动化对象。' }
            throw "无法建立 Photoshop 自动化接口。已尝试：$($candidateProgIds -join '、')；详情：$reason"
        }
        try { $application.Visible = $true } catch { }

        $reportedVersion = ''
        $deadline = (Get-Date).AddSeconds(8)
        do {
            try { $reportedVersion = [string]$application.Version } catch { $reportedVersion = '' }
            if (-not [string]::IsNullOrWhiteSpace($reportedVersion)) { break }
            Start-Sleep -Milliseconds 250
        } while ((Get-Date) -lt $deadline)

        return [pscustomobject]@{
            ReportedVersion = $reportedVersion
            ProgId = $connectedProgId
        }
    }
    catch {
        throw ('已找到 Photoshop，但无法通过自动化接口连接。ProgID: {0}；详情: {1}' -f ($candidateProgIds -join '、'), $_.Exception.Message)
    }
    finally {
        if ($null -ne $application) {
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) } catch { }
        }
    }
}

function New-ValidatedConnection {
    param([string]$Executable)

    $cleanPath = ([string]$Executable).Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($cleanPath)) {
        throw '请选择 Photoshop.exe，或选择包含 Photoshop.exe 的安装文件夹。'
    }
    if (Test-Path -LiteralPath $cleanPath -PathType Container) {
        $folderCandidate = Join-Path ([System.IO.Path]::GetFullPath($cleanPath)) 'Photoshop.exe'
        if (Test-Path -LiteralPath $folderCandidate -PathType Leaf) {
            $cleanPath = $folderCandidate
        }
    }
    if (-not (Test-Path -LiteralPath $cleanPath -PathType Leaf)) {
        throw '路径不存在，或文件夹中找不到 Photoshop.exe。'
    }
    $fullPath = [System.IO.Path]::GetFullPath($cleanPath)
    if ([System.IO.Path]::GetFileName($fullPath) -ine 'Photoshop.exe') {
        throw '请选择 Photoshop.exe 文件。'
    }

    $registration = Get-PhotoshopRegistrationForExecutable -Executable $fullPath
    if ($null -eq $registration) {
        throw ('此 Photoshop 路径尚未注册可用的自动化接口：{0}' -f $fullPath)
    }
    $test = Test-PhotoshopAutomation -Connection $registration
    return [pscustomobject]@{
        Executable = $registration.Executable
        ProgId = if ([string]::IsNullOrWhiteSpace($test.ProgId)) { $registration.ProgId } else { $test.ProgId }
        VersionPrefix = $registration.VersionPrefix
        ReportedVersion = $test.ReportedVersion
    }
}

function Read-SavedConnection {
    if (-not (Test-Path -LiteralPath $settingsPath -PathType Leaf)) { return $null }
    try {
        return (Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8 | ConvertFrom-Json)
    }
    catch {
        return $null
    }
}

function Save-Connection {
    param([pscustomobject]$Connection)

    New-Item -ItemType Directory -Path $settingsFolder -Force | Out-Null
    $data = [pscustomobject]@{
        SchemaVersion = 1
        Executable = $Connection.Executable
        ProgId = $Connection.ProgId
        VersionPrefix = $Connection.VersionPrefix
        ReportedVersion = $Connection.ReportedVersion
        VerifiedAt = (Get-Date).ToString('o')
    }
    [System.IO.File]::WriteAllText($settingsPath, ($data | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($true)))
}

function Get-SavedConnectionIfValid {
    $saved = Read-SavedConnection
    $savedExecutable = Get-StringProperty -Object $saved -Name 'Executable'
    if ([string]::IsNullOrWhiteSpace($savedExecutable) -or -not (Test-Path -LiteralPath $savedExecutable -PathType Leaf)) {
        return $null
    }
    return Get-PhotoshopRegistrationForExecutable -Executable $savedExecutable
}

function Test-AccessApprovalCurrent {
    if (-not (Test-Path -LiteralPath $accessStatePath -PathType Leaf)) {
        return $false
    }

    try {
        $saved = Get-Content -LiteralPath $accessStatePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $approvedText = Get-StringProperty -Object $saved -Name 'LastApprovedAtUtc'
        if ([string]::IsNullOrWhiteSpace($approvedText)) {
            return $false
        }

        $approvedAt = [DateTimeOffset]::Parse($approvedText, [Globalization.CultureInfo]::InvariantCulture)
        $elapsed = [DateTimeOffset]::UtcNow - $approvedAt.ToUniversalTime()
        return ($elapsed -ge [TimeSpan]::Zero -and $elapsed -lt [TimeSpan]::FromDays($accessIntervalDays))
    }
    catch {
        return $false
    }
}

function Save-AccessApproval {
    New-Item -ItemType Directory -Path $settingsFolder -Force | Out-Null
    $data = [pscustomobject]@{
        LastApprovedAtUtc = [DateTimeOffset]::UtcNow.ToString('o')
        IntervalDays = $accessIntervalDays
    }
    [System.IO.File]::WriteAllText($accessStatePath, ($data | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($true)))
}

function Show-AccessPrompt {
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase

    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        Title="Replace" Width="680" Height="430" WindowStartupLocation="CenterScreen"
        ResizeMode="CanResize" MinWidth="560" MinHeight="340" Background="#111520">
    <Grid Margin="24">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="14" />
            <RowDefinition Height="*" />
        </Grid.RowDefinitions>
        <TextBlock Text="// REPLACE :: runtime" FontSize="15" FontWeight="SemiBold" Foreground="#7FE6FF"
                   FontFamily="Consolas" />
        <Border Grid.Row="2" BorderBrush="#44577A" BorderThickness="1" Background="#0A0D14" CornerRadius="3">
            <Grid>
                <TextBox Name="EntryBox" Margin="1" FontFamily="Consolas" FontSize="16" Foreground="#D8F7FF"
                         Background="#0A0D14" CaretBrush="#44D8FF" BorderThickness="0" Padding="16,14,16,14"
                         AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
                         HorizontalScrollBarVisibility="Auto" />
                <TextBlock Name="EntryHint" IsHitTestVisible="False" Margin="17,15,17,15"
                           VerticalAlignment="Top" Foreground="#526278" FontFamily="Consolas"
                           FontSize="14" LineHeight="21" Text="[0x80131500] Replace.RuntimeException&#10;  bootstrap::dispatch @ frame[17]&#10;  at runtime.pipeline.resolve(local.cache)&#10;  at core.sync.invoke(0x7C_F2, null)&#10;  ---&gt; state: WAIT / trace: 6F-A91-CE4&#10;  source: memory.segment[04] / offset: 0x1B7&#10;  HRESULT: E_FAIL / route: pending&#10;  stack: core-&gt;runtime-&gt;dispatch-&gt;await&#10;  checksum: 8D-4A-7E-C1 / seed: 0xF09B&#10;  module: replace.engine / lane: primary&#10;  object: resolver[2] / handle: 0xA4C9&#10;  signal: 0x004E / mode: detached&#10;  at host.shell.startup() line 0&#10;  retry::frame = false; signal = unknown;&#10;  // core stream has not returned a value" />
            </Grid>
        </Border>
    </Grid>
</Window>
'@

    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)
    $entry = $window.FindName('EntryBox')
    $hint = $window.FindName('EntryHint')
    $state = [pscustomobject]@{ Approved = $false }

    $entry.Add_TextChanged({
        $hint.Visibility = if ([string]::IsNullOrEmpty($entry.Text)) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
        $entry.BorderBrush = [System.Windows.Media.Brushes]::Transparent
    })
    $entry.Add_PreviewKeyDown({
        param($sender, $eventArgs)
        if ($eventArgs.Key -ne [System.Windows.Input.Key]::Space) {
            return
        }

        $eventArgs.Handled = $true
        if ($sender.Text.Contains($accessTokenFragment)) {
            $state.Approved = $true
            $window.DialogResult = $true
            $window.Close()
            return
        }

        $sender.Clear()
        $sender.BorderBrush = [System.Windows.Media.Brushes]::DeepPink
    })
    $window.Add_Loaded({ [void]$entry.Focus() })
    [void]$window.ShowDialog()
    return $state.Approved
}

function New-SplashBrush {
    param([int]$Red, [int]$Green, [int]$Blue)

    $brush = New-Object System.Windows.Media.SolidColorBrush
    $brush.Color = [System.Windows.Media.Color]::FromRgb($Red, $Green, $Blue)
    $brush.Freeze()
    return $brush
}

function Show-StartupSplashLegacy {
    # This splash is intentionally drawn with standard WPF primitives.  It
    # contains no external image, no background panel and no GPU dependency.
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="PS Batch Replace" Width="680" Height="400" WindowStartupLocation="CenterScreen" WindowStyle="None" AllowsTransparency="True" Background="Transparent" ResizeMode="NoResize" ShowInTaskbar="False" Topmost="True">
  <Canvas Width="680" Height="400" Background="Transparent" SnapsToDevicePixels="True" UseLayoutRounding="True">
    <TextBlock Name="LogoGlyph" Canvas.Left="178" Canvas.Top="44" Text="BR" FontFamily="Segoe UI" FontWeight="Bold" FontSize="178">
      <TextBlock.Foreground>
        <LinearGradientBrush StartPoint="0,0.5" EndPoint="1,0.5">
          <GradientStop Color="#18DFFF" Offset="0" />
          <GradientStop Color="#126CF5" Offset="0.42" />
          <GradientStop Color="#7636F3" Offset="0.70" />
          <GradientStop Color="#F52ED8" Offset="1" />
        </LinearGradientBrush>
      </TextBlock.Foreground>
    </TextBlock>
    <Rectangle Name="ProgressGlow" Canvas.Left="130" Canvas.Top="300" Width="0" Height="12" RadiusX="6" RadiusY="6" Opacity="0.23">
      <Rectangle.Fill>
        <LinearGradientBrush StartPoint="0,0.5" EndPoint="1,0.5">
          <GradientStop Color="#14DFFF" Offset="0" />
          <GradientStop Color="#115FF4" Offset="0.48" />
          <GradientStop Color="#F42BD6" Offset="1" />
        </LinearGradientBrush>
      </Rectangle.Fill>
    </Rectangle>
    <Rectangle Name="ProgressLine" Canvas.Left="130" Canvas.Top="304" Width="0" Height="4" RadiusX="2" RadiusY="2">
      <Rectangle.Fill>
        <LinearGradientBrush StartPoint="0,0.5" EndPoint="1,0.5">
          <GradientStop Color="#20E8FF" Offset="0" />
          <GradientStop Color="#246EFF" Offset="0.47" />
          <GradientStop Color="#FC37DF" Offset="1" />
        </LinearGradientBrush>
      </Rectangle.Fill>
    </Rectangle>
    <Ellipse Name="ProgressHead" Canvas.Left="124" Canvas.Top="298" Width="16" Height="16" Fill="#F7FDFF" Opacity="0" />
    <Canvas Name="LogoParticles" Canvas.Left="0" Canvas.Top="0" />
    <Canvas Name="ProgressParticles" Canvas.Left="0" Canvas.Top="0" />
  </Canvas>
</Window>
'@
    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)
    $logoGlyph = $window.FindName('LogoGlyph')
    $progressGlow = $window.FindName('ProgressGlow')
    $progressLine = $window.FindName('ProgressLine')
    $progressHead = $window.FindName('ProgressHead')
    $logoCanvas = $window.FindName('LogoParticles')
    $progressCanvas = $window.FindName('ProgressParticles')
    $logoGlyph.Opacity = 0

    $cyanBrush = New-SplashBrush -Red 20 -Green 221 -Blue 255
    $blueBrush = New-SplashBrush -Red 37 -Green 106 -Blue 255
    $violetBrush = New-SplashBrush -Red 134 -Green 55 -Blue 246
    $pinkBrush = New-SplashBrush -Red 247 -Green 45 -Blue 216
    $logoParticles = @()
    for ($index = 0; $index -lt 46; $index++) {
        $column = [int]($index / 7)
        $row = $index % 7
        $size = 5 + (($index * 5) % 11)
        $particle = New-Object System.Windows.Shapes.Rectangle
        $particle.Width = $size
        $particle.Height = $size
        $particle.RadiusX = [Math]::Min(2, $size / 4)
        $particle.RadiusY = [Math]::Min(2, $size / 4)
        $particle.Fill = if (($index % 4) -eq 0) { $cyanBrush } else { $blueBrush }
        $particle.Opacity = 0
        [void]$logoCanvas.Children.Add($particle)
        $logoParticles += [pscustomobject]@{
            Shape = $particle
            BaseX = 144 - ($column * 15) + (($row % 2) * 4)
            BaseY = 74 + ($row * 25) + (($column % 2) * 7)
            Delay = 0.04 + (($index % 9) * 0.045)
            Phase = $index * 0.51
        }
    }

    $progressParticles = @()
    for ($index = 0; $index -lt 34; $index++) {
        $size = 3 + (($index * 3) % 6)
        $particle = New-Object System.Windows.Shapes.Rectangle
        $particle.Width = $size
        $particle.Height = $size
        $particle.RadiusX = 1
        $particle.RadiusY = 1
        if ($index -lt 12) { $particle.Fill = $cyanBrush }
        elseif ($index -lt 24) { $particle.Fill = $violetBrush }
        else { $particle.Fill = $pinkBrush }
        $particle.Opacity = 0
        [void]$progressCanvas.Children.Add($particle)
        $progressParticles += [pscustomobject]@{
            Shape = $particle
            BaseX = 138 + ($index * 12)
            BaseY = 294 + ((($index * 7) % 17) - 8)
            Delay = 0.14 + ($index * 0.018)
            Phase = $index * 0.37
        }
    }

    $durationMilliseconds = 1350.0
    $splashState = [pscustomobject]@{ StartedAt = [DateTime]::MinValue }
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(25)
    $timer.Add_Tick({
        $rawProgress = [Math]::Min(1.0, ((Get-Date) - $splashState.StartedAt).TotalMilliseconds / $durationMilliseconds)
        $progress = 1.0 - [Math]::Pow(1.0 - $rawProgress, 3)
        $logoGlyph.Opacity = [Math]::Min(1.0, $rawProgress * 2.3)
        $width = 420.0 * $progress
        $progressGlow.Width = $width
        $progressLine.Width = $width
        [System.Windows.Controls.Canvas]::SetLeft($progressHead, 122 + $width)
        $progressHead.Opacity = if ($rawProgress -gt 0.05) { 0.92 } else { 0 }

        foreach ($particle in $logoParticles) {
            $localProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - $particle.Delay) / 0.32))
            $particle.Shape.Opacity = 0.78 * $localProgress
            [System.Windows.Controls.Canvas]::SetLeft($particle.Shape, $particle.BaseX - ((1.0 - $progress) * 38.0))
            [System.Windows.Controls.Canvas]::SetTop($particle.Shape, $particle.BaseY + ([Math]::Sin(($rawProgress * 7.0) + $particle.Phase) * 3.0))
        }
        foreach ($particle in $progressParticles) {
            $limit = 130.0 + $width + 14.0
            $localProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - $particle.Delay) / 0.16))
            $particle.Shape.Opacity = if ($particle.BaseX -le $limit) { 0.76 * $localProgress } else { 0 }
            [System.Windows.Controls.Canvas]::SetLeft($particle.Shape, $particle.BaseX)
            [System.Windows.Controls.Canvas]::SetTop($particle.Shape, $particle.BaseY + ([Math]::Sin(($rawProgress * 8.0) + $particle.Phase) * 3.0))
        }

        if ($rawProgress -ge 1.0) {
            $timer.Stop()
            $window.Close()
        }
    })
    $window.Add_Loaded({
        $splashState.StartedAt = Get-Date
        $timer.Start()
    })
    [void]$window.ShowDialog()
}

function Show-StartupSplash {
    # Render the user-approved transparent artwork directly.  This preserves
    # its multi-stop gradient, ribbon texture, dense pixel particles and glow
    # on every PC instead of approximating them with a system font.
    if (-not (Test-Path -LiteralPath $splashAssetPath -PathType Leaf)) {
        throw ('启动 Replace 字标资源缺失：{0}' -f $splashAssetPath)
    }
    if (-not (Test-Path -LiteralPath $splashProgressAssetPath -PathType Leaf)) {
        throw ('启动光子进度条资源缺失：{0}' -f $splashProgressAssetPath)
    }

    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="PS Batch Replace" Width="768" Height="512" WindowStartupLocation="CenterScreen" WindowStyle="None" AllowsTransparency="True" Background="Transparent" ResizeMode="NoResize" ShowInTaskbar="False" Topmost="True">
  <Canvas Width="768" Height="512" Background="Transparent" SnapsToDevicePixels="True" UseLayoutRounding="True">
    <Rectangle Name="LogoVisual" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" Fill="#FF808080" IsHitTestVisible="False" />
    <Rectangle Name="WordmarkSweep" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" Fill="#FF808080" IsHitTestVisible="False" />
    <Canvas Name="ProgressSystem" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" IsHitTestVisible="False">
      <Canvas Name="ProgressDots" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" />
      <Rectangle Name="ProgressTrack" Canvas.Left="122" Canvas.Top="374" Width="544" Height="16" RadiusX="8" RadiusY="8" Fill="#FF808080" Opacity="0" />
      <Rectangle Name="ProgressFill" Canvas.Left="122" Canvas.Top="374" Width="0" Height="16" RadiusX="8" RadiusY="8" Fill="#FF808080" Opacity="0" />
      <Ellipse Name="ProgressHead" Canvas.Left="113" Canvas.Top="373" Width="18" Height="18" Fill="#FF808080" Opacity="0" />
    </Canvas>
    <Canvas Name="GatherParticles" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" IsHitTestVisible="False" />
    <Canvas Name="LiveParticles" Canvas.Left="0" Canvas.Top="0" Width="768" Height="512" IsHitTestVisible="False" />
  </Canvas>
</Window>
'@
    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)
    $logoVisual = $window.FindName('LogoVisual')
    $wordmarkSweep = $window.FindName('WordmarkSweep')
    $progressSystem = $window.FindName('ProgressSystem')
    $progressDotsCanvas = $window.FindName('ProgressDots')
    $progressTrack = $window.FindName('ProgressTrack')
    $progressFill = $window.FindName('ProgressFill')
    $progressHead = $window.FindName('ProgressHead')
    $gatherParticlesCanvas = $window.FindName('GatherParticles')
    $liveParticlesCanvas = $window.FindName('LiveParticles')
    $liveParticlesCanvas.Visibility = [System.Windows.Visibility]::Collapsed

    $logoBitmap = New-Object System.Windows.Media.Imaging.BitmapImage
    $logoBitmap.BeginInit()
    $logoBitmap.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    $logoBitmap.UriSource = New-Object System.Uri([System.IO.Path]::GetFullPath($splashAssetPath))
    $logoBitmap.EndInit()
    $logoBitmap.Freeze()
    # The artwork remains the alpha/texture mask, while the visible Replace
    # wordmark is neutral mid-grey. This keeps the existing particle
    # silhouette, cutout detail and sweep motion without the former colours.
    $logoMaterialBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromRgb(128, 128, 128))
    $logoMaterialBrush.Freeze()
    $logoMask = New-Object System.Windows.Media.ImageBrush
    $logoMask.ImageSource = $logoBitmap
    $logoMask.Stretch = [System.Windows.Media.Stretch]::Fill
    $logoMask.Freeze()
    $logoVisual.Fill = $logoMaterialBrush
    $logoVisual.OpacityMask = $logoMask
    $wordmarkSweep.Fill = $logoMaterialBrush
    $wordmarkSweep.OpacityMask = $logoMask

    # Scale the complete animated composition to two-thirds of its prior
    # on-screen size while preserving the already tuned word-to-particle map.
    $logoScale = 0.88
    $startupCompositionScale = 2.0 / 3.0
    $compositionCenterX = 384.0
    $compositionCenterY = 292.0
    $logoClip = New-Object System.Windows.Media.RectangleGeometry
    $wordmarkSweepClip = New-Object System.Windows.Media.RectangleGeometry

    $logoTransformGroup = New-Object System.Windows.Media.TransformGroup
    [void]$logoTransformGroup.Children.Add([System.Windows.Media.ScaleTransform]::new($logoScale, $logoScale, 384.0, 256.0))
    [void]$logoTransformGroup.Children.Add([System.Windows.Media.ScaleTransform]::new($startupCompositionScale, $startupCompositionScale, $compositionCenterX, $compositionCenterY))
    $sweepTransformGroup = New-Object System.Windows.Media.TransformGroup
    [void]$sweepTransformGroup.Children.Add([System.Windows.Media.ScaleTransform]::new($logoScale, $logoScale, 384.0, 256.0))
    [void]$sweepTransformGroup.Children.Add([System.Windows.Media.ScaleTransform]::new($startupCompositionScale, $startupCompositionScale, $compositionCenterX, $compositionCenterY))

    $logoVisual.RenderTransform = $logoTransformGroup
    $wordmarkSweep.RenderTransform = $sweepTransformGroup
    $progressSystem.RenderTransform = [System.Windows.Media.ScaleTransform]::new($startupCompositionScale, $startupCompositionScale, $compositionCenterX, $compositionCenterY)
    $gatherParticlesCanvas.RenderTransform = [System.Windows.Media.ScaleTransform]::new($startupCompositionScale, $startupCompositionScale, $compositionCenterX, $compositionCenterY)
    $logoVisual.Clip = $logoClip
    $wordmarkSweep.Clip = $wordmarkSweepClip
    $logoVisual.Opacity = 0
    $wordmarkSweep.Opacity = 0
    $progressSystem.Opacity = 0

    # Sample opaque colored pixels from the actual Replace artwork.  The
    # resulting targets sit inside real letter strokes, so the incoming cloud
    # genuinely gathers into the word instead of arranging itself as a grid.
    Add-Type -AssemblyName System.Drawing
    $targetPixels = @()
    $samplingImage = [System.Drawing.Bitmap]::FromFile($splashAssetPath)
    try {
        for ($sourceY = 310; $sourceY -le 690; $sourceY += 10) {
            for ($sourceX = 270; $sourceX -le 1420; $sourceX += 10) {
                $sample = $samplingImage.GetPixel($sourceX, $sourceY)
                $maximum = [Math]::Max($sample.R, [Math]::Max($sample.G, $sample.B))
                $minimum = [Math]::Min($sample.R, [Math]::Min($sample.G, $sample.B))
                if ($sample.A -ge 190 -and ($maximum - $minimum) -ge 26) {
                    $targetPixels += [pscustomobject]@{ X = $sourceX / 2.0; Y = $sourceY / 2.0; R = $sample.R; G = $sample.G; B = $sample.B }
                }
            }
        }
    }
    finally {
        $samplingImage.Dispose()
    }
    if ($targetPixels.Count -eq 0) {
        throw '无法从 Replace 字标读取粒子收拢目标。'
    }

    $gatherParticles = @()
    for ($index = 0; $index -lt 260; $index++) {
        $randomA = [Math]::Abs([Math]::Sin(($index + 17) * 12.9898) * 43758.5453) % 1.0
        $randomB = [Math]::Abs([Math]::Sin(($index + 53) * 78.233) * 12345.6789) % 1.0
        $randomC = [Math]::Abs([Math]::Sin(($index + 91) * 39.3467) * 24691.3578) % 1.0
        $target = $targetPixels[[int]([Math]::Floor($randomA * $targetPixels.Count))]
        $size = 1.4 + ($randomB * 4.6)
        $shape = if (($index % 9) -eq 0) { New-Object System.Windows.Shapes.Ellipse } else { New-Object System.Windows.Shapes.Rectangle }
        $shape.Width = $size
        $shape.Height = $size
        if ($shape -is [System.Windows.Shapes.Rectangle]) {
            $shape.RadiusX = [Math]::Min(1.5, $size / 4.0)
            $shape.RadiusY = [Math]::Min(1.5, $size / 4.0)
        }
        # The gathering cloud belongs to the logo, so it uses the same neutral
        # mid-grey treatment as the materialised Replace wordmark.
        $shape.Fill = $logoMaterialBrush
        $shape.Opacity = 0
        $shape.RenderTransform = [System.Windows.Media.RotateTransform]::new((($randomC * 110.0) - 55.0))
        [void]$gatherParticlesCanvas.Children.Add($shape)
        $gatherParticles += [pscustomobject]@{
            Shape = $shape
            StartX = 8.0 + ($randomA * 152.0)
            StartY = 112.0 + ($randomB * 234.0)
            TargetX = 384.0 + (($target.X - 384.0) * $logoScale)
            TargetY = 256.0 + (($target.Y - 256.0) * $logoScale)
            Delay = 0.02 + (($target.X / 768.0) * 0.34) + ($randomC * 0.08)
            Phase = (($index + 1) * 0.77)
            Drift = 9.0 + ($randomA * 25.0)
        }
    }

    # Moving overlay particles make the reference artwork feel alive while
    # the supplied image remains responsible for the detailed logo texture.
    $cyanParticleBrush = New-SplashBrush -Red 24 -Green 222 -Blue 255
    $blueParticleBrush = New-SplashBrush -Red 48 -Green 117 -Blue 255
    $violetParticleBrush = New-SplashBrush -Red 139 -Green 64 -Blue 247
    $pinkParticleBrush = New-SplashBrush -Red 248 -Green 54 -Blue 221
    $logoMotionParticles = @()
    for ($index = 0; $index -lt 62; $index++) {
        $column = [int]($index / 9)
        $row = $index % 9
        $size = 3 + (($index * 7) % 13)
        $shape = New-Object System.Windows.Shapes.Rectangle
        $shape.Width = $size
        $shape.Height = $size
        $shape.RadiusX = [Math]::Min(2, $size / 4)
        $shape.RadiusY = [Math]::Min(2, $size / 4)
        $shape.Fill = if (($index % 5) -eq 0) { $cyanParticleBrush } elseif (($index % 3) -eq 0) { $violetParticleBrush } else { $blueParticleBrush }
        $shape.Opacity = 0
        [void]$liveParticlesCanvas.Children.Add($shape)
        $logoMotionParticles += [pscustomobject]@{
            Shape = $shape
            BaseX = 78 + ($column * 27) + (($row % 2) * 5)
            BaseY = 164 + ($row * 20) + (($column % 3) * 5)
            Delay = 0.03 + (($index % 13) * 0.026)
            Phase = $index * 0.43
        }
    }

    # The mid-grey progress bar begins as an intentionally irregular cloud of
    # round dots.  The dots physically converge into the final pill before
    # the filled bar takes over, avoiding a conventional loading-line look.
    $progressDots = @()
    for ($index = 0; $index -lt 116; $index++) {
        $randomA = [Math]::Abs([Math]::Sin(($index + 37) * 15.317) * 23147.782) % 1.0
        $randomB = [Math]::Abs([Math]::Sin(($index + 71) * 37.719) * 17931.663) % 1.0
        $randomC = [Math]::Abs([Math]::Sin(($index + 13) * 71.517) * 31972.551) % 1.0
        $size = 2.0 + ($randomB * 4.8)
        $shape = New-Object System.Windows.Shapes.Ellipse
        $shape.Width = $size
        $shape.Height = $size
        $shape.Fill = $logoMaterialBrush
        $shape.Opacity = 0
        [void]$progressDotsCanvas.Children.Add($shape)
        $progressDots += [pscustomobject]@{
            Shape = $shape
            StartX = 78.0 + ($randomA * 626.0)
            StartY = 334.0 + ($randomB * 96.0)
            TargetX = 126.0 + ($randomA * 536.0)
            TargetY = 379.0 + (($randomC - 0.5) * 8.0)
            Delay = 0.06 + ($randomC * 0.22)
            Phase = $index * 0.63
            Drift = 5.0 + ($randomB * 13.0)
        }
    }

    # Keep the previous hidden overlay canvas unused: all visible progress
    # particles are now mid-grey circular dots inside ProgressSystem.
    $logoMotionParticles = @()

    $splashState = [pscustomobject]@{ StartedAt = [DateTime]::MinValue }
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(22)
    $timer.Add_Tick({
        # Keep the particle convergence legible instead of rushing through it.
        $rawProgress = [Math]::Min(1.0, ((Get-Date) - $splashState.StartedAt).TotalMilliseconds / 2400.0)
        $easeOut = 1.0 - [Math]::Pow(1.0 - $rawProgress, 3)
        # The word is not wiped on: the irregular pixels physically gather
        # into its coloured strokes first, and the high-detail wordmark only
        # materialises during their final convergence.
        $wordMaterialize = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - 0.38) / 0.54))
        $logoClip.Rect = [System.Windows.Rect]::new(0.0, 0.0, 768.0, 362.0)
        $logoVisual.Opacity = 1.0 - [Math]::Pow(1.0 - $wordMaterialize, 3)
        $sweepX = -70.0 + (850.0 * $wordMaterialize)
        $wordmarkSweepClip.Rect = [System.Windows.Rect]::new($sweepX, 145.0, 72.0, 205.0)
        $wordmarkSweep.Opacity = if ($rawProgress -gt 0.70 -and $rawProgress -lt 0.98) { 0.62 } else { 0 }
        $dotGather = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - 0.08) / 0.40))
        $fillProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - 0.37) / 0.63))
        $fillEase = 1.0 - [Math]::Pow(1.0 - $fillProgress, 3)
        $progressSystem.Opacity = if ($rawProgress -gt 0.08) { 1.0 } else { 0 }
        $progressTrack.Opacity = 0.08 + (0.20 * $fillEase)
        $progressFill.Width = 544.0 * $fillEase
        $progressFill.Opacity = if ($fillProgress -gt 0.01) { 1.0 } else { 0 }
        [System.Windows.Controls.Canvas]::SetLeft($progressHead, 113.0 + (544.0 * $fillEase))
        $progressHead.Opacity = if ($fillProgress -gt 0.015) { 0.82 + (0.18 * [Math]::Sin($rawProgress * 22.0)) } else { 0 }

        foreach ($particle in $gatherParticles) {
            $localProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - $particle.Delay) / 0.54))
            $travel = 1.0 - [Math]::Pow(1.0 - $localProgress, 3)
            $fadeIn = [Math]::Min(1.0, $localProgress * 5.0)
            $fadeOut = if ($localProgress -gt 0.74) { [Math]::Max(0.0, (1.0 - $localProgress) / 0.26) } else { 1.0 }
            $particle.Shape.Opacity = 0.88 * $fadeIn * $fadeOut
            $remainingDrift = [Math]::Pow(1.0 - $travel, 2)
            [System.Windows.Controls.Canvas]::SetLeft($particle.Shape, $particle.StartX + (($particle.TargetX - $particle.StartX) * $travel) + ([Math]::Sin(($rawProgress * 11.0) + $particle.Phase) * $particle.Drift * $remainingDrift))
            [System.Windows.Controls.Canvas]::SetTop($particle.Shape, $particle.StartY + (($particle.TargetY - $particle.StartY) * $travel) + ([Math]::Cos(($rawProgress * 9.0) + $particle.Phase) * $particle.Drift * $remainingDrift))
        }

        foreach ($particle in $logoMotionParticles) {
            $particleProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($rawProgress - $particle.Delay) / 0.46))
            $particle.Shape.Opacity = 0.86 * $particleProgress * (0.78 + (0.22 * [Math]::Sin(($rawProgress * 9.0) + $particle.Phase)))
            [System.Windows.Controls.Canvas]::SetLeft($particle.Shape, $particle.BaseX - ((1.0 - $particleProgress) * 74.0) + ([Math]::Sin(($rawProgress * 5.0) + $particle.Phase) * 4.0))
            [System.Windows.Controls.Canvas]::SetTop($particle.Shape, $particle.BaseY + ([Math]::Cos(($rawProgress * 6.0) + $particle.Phase) * 5.0))
        }
        foreach ($dot in $progressDots) {
            $localProgress = [Math]::Min(1.0, [Math]::Max(0.0, ($dotGather - $dot.Delay) / 0.72))
            $travel = 1.0 - [Math]::Pow(1.0 - $localProgress, 3)
            $fadeIn = [Math]::Min(1.0, $localProgress * 5.0)
            $fadeOut = if ($fillProgress -gt 0.12) { [Math]::Max(0.0, 1.0 - (($fillProgress - 0.12) / 0.55)) } else { 1.0 }
            $remainingDrift = [Math]::Pow(1.0 - $travel, 2)
            $dot.Shape.Opacity = 0.92 * $fadeIn * $fadeOut
            [System.Windows.Controls.Canvas]::SetLeft($dot.Shape, $dot.StartX + (($dot.TargetX - $dot.StartX) * $travel) + ([Math]::Sin(($rawProgress * 10.0) + $dot.Phase) * $dot.Drift * $remainingDrift))
            [System.Windows.Controls.Canvas]::SetTop($dot.Shape, $dot.StartY + (($dot.TargetY - $dot.StartY) * $travel) + ([Math]::Cos(($rawProgress * 8.0) + $dot.Phase) * $dot.Drift * $remainingDrift))
        }

        if ($rawProgress -ge 1.0) {
            $timer.Stop()
            $window.Close()
        }
    })
    $window.Add_Loaded({
        $splashState.StartedAt = Get-Date
        $timer.Start()
    })
    [void]$window.ShowDialog()
}

function Show-PhotoshopSetupDialog {
    param([string]$InitialPath, [string]$Hint)

    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="配置 Photoshop 连接" Width="700" Height="300" WindowStartupLocation="CenterScreen" ResizeMode="NoResize">
  <Grid Margin="24">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto" />
      <RowDefinition Height="Auto" />
      <RowDefinition Height="Auto" />
      <RowDefinition Height="*" />
      <RowDefinition Height="Auto" />
    </Grid.RowDefinitions>
    <TextBlock Grid.Row="0" FontSize="18" FontWeight="SemiBold" Text="首次启动：选择本机 Photoshop" />
    <TextBlock Grid.Row="1" Margin="0,10,0,14" TextWrapping="Wrap" Text="请粘贴或浏览选择 Photoshop.exe，也可以填写包含它的安装文件夹。程序会检查自动化接口，并把配置只保存到当前便携版文件夹。" />
    <Grid Grid.Row="2">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*" /><ColumnDefinition Width="96" /></Grid.ColumnDefinitions>
      <TextBox Name="PathBox" Height="30" VerticalContentAlignment="Center" />
      <Button Name="BrowseButton" Grid.Column="1" Margin="10,0,0,0" Content="浏览..." />
    </Grid>
    <TextBlock Name="HintText" Grid.Row="3" Margin="0,12,0,0" TextWrapping="Wrap" Foreground="#7A4A00" />
    <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right">
      <Button Name="CancelButton" Width="92" Height="30" Margin="0,0,10,0" Content="取消" IsCancel="True" />
      <Button Name="SaveButton" Width="126" Height="30" Content="验证并启动" IsDefault="True" />
    </StackPanel>
  </Grid>
</Window>
'@
    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)
    $pathBox = $window.FindName('PathBox')
    $hintText = $window.FindName('HintText')
    $browseButton = $window.FindName('BrowseButton')
    $saveButton = $window.FindName('SaveButton')
    $pathBox.Text = $InitialPath
    $hintText.Text = $Hint

    $browseButton.Add_Click({
        $dialog = New-Object Microsoft.Win32.OpenFileDialog
        $dialog.Title = '请选择 Photoshop.exe'
        $dialog.Filter = 'Photoshop.exe|Photoshop.exe|可执行文件 (*.exe)|*.exe'
        $dialog.CheckFileExists = $true
        $dialog.CheckPathExists = $true
        $dialog.ValidateNames = $true
        $dialog.DefaultExt = '.exe'

        # Only use the typed value as the initial folder when it is already
        # a real executable.  Passing a stale path into FileName can make
        # Windows open the current workbook folder and reject that folder.
        $typedPath = ([string]$pathBox.Text).Trim().Trim('"')
        if ((-not [string]::IsNullOrWhiteSpace($typedPath)) -and (Test-Path -LiteralPath $typedPath -PathType Leaf) -and ([System.IO.Path]::GetExtension($typedPath) -ieq '.exe')) {
            $dialog.InitialDirectory = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($typedPath))
            $dialog.FileName = [System.IO.Path]::GetFileName($typedPath)
        }
        else {
            $programFiles = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)
            if (Test-Path -LiteralPath $programFiles -PathType Container) {
                $dialog.InitialDirectory = $programFiles
            }
            $dialog.FileName = ''
        }
        if ($dialog.ShowDialog() -eq $true) {
            $pathBox.Text = $dialog.FileName
        }
    })
    $saveButton.Add_Click({
        if ([string]::IsNullOrWhiteSpace($pathBox.Text)) {
            [System.Windows.MessageBox]::Show('请粘贴或选择 Photoshop.exe，或填写包含 Photoshop.exe 的安装文件夹。', '需要 Photoshop 路径', 'OK', 'Warning') | Out-Null
            return
        }
        $window.Tag = $pathBox.Text.Trim()
        $window.DialogResult = $true
    })

    if ($window.ShowDialog() -eq $true) { return [string]$window.Tag }
    return $null
}

function Get-PackagedInterface {
    $interface = Join-Path $PSScriptRoot '启动画板批量替换.ps1'
    if (-not (Test-Path -LiteralPath $interface -PathType Leaf) -or (-not (Select-String -LiteralPath $interface -SimpleMatch -Quiet -Pattern 'function Read-XlsxInfoRows'))) {
        throw '便携版主界面脚本缺失：启动画板批量替换.ps1。'
    }
    return $interface
}

function Replace-InterfaceAssignment {
    param([string]$ScriptText, [string]$Variable, [AllowEmptyString()][string]$Value)

    $pattern = '(?m)^\$' + [regex]::Escape($Variable) + '\s*=\s*.*$'
    $match = [regex]::Match($ScriptText, $pattern)
    if (-not $match.Success) {
        throw ('便携版主界面缺少配置项：${0}' -f $Variable)
    }
    $safeValue = $Value.Replace("'", "''")
    $replacement = '$' + $Variable + " = '" + $safeValue + "'"
    return $ScriptText.Substring(0, $match.Index) + $replacement + $ScriptText.Substring($match.Index + $match.Length)
}

function Start-PackagedInterface {
    param([string]$InterfaceScript, [pscustomobject]$Connection)

    $scriptText = [System.IO.File]::ReadAllText($InterfaceScript, [System.Text.Encoding]::UTF8)
    $scriptText = Replace-InterfaceAssignment -ScriptText $scriptText -Variable 'root' -Value $packageRoot
    $scriptText = Replace-InterfaceAssignment -ScriptText $scriptText -Variable 'photoshopExecutable' -Value $Connection.Executable
    $scriptText = Replace-InterfaceAssignment -ScriptText $scriptText -Variable 'photoshopProgId' -Value $Connection.ProgId
    # Runner validates the connected local Photoshop; a fixed major-version
    # prefix would reject another device's otherwise valid installed version.
    $scriptText = Replace-InterfaceAssignment -ScriptText $scriptText -Variable 'expectedPhotoshopVersionPrefix' -Value ''
    & ([scriptblock]::Create($scriptText))
}

if ($StartupPreview) {
    Show-StartupSplash
    return
}

$connection = $null
if (-not $Reconfigure) {
    $connection = Get-SavedConnectionIfValid
}

if (-not [string]::IsNullOrWhiteSpace($PhotoshopPath)) {
    $connection = New-ValidatedConnection -Executable $PhotoshopPath
    Save-Connection -Connection $connection
}

if ($CheckOnly) {
    if ($null -eq $connection) {
        throw '尚未完成 Photoshop 配置。请先双击“启动便携版.cmd”，选择本机 Photoshop.exe。'
    }
    $test = Test-PhotoshopAutomation -Connection $connection
    Write-Output ('PHOTOSHOP_READY|VERSION_PREFIX={0}|REPORTED_VERSION={1}|PROGID={2}|EXE={3}' -f $connection.VersionPrefix, $test.ReportedVersion, $connection.ProgId, $connection.Executable)
    return
}

# Both routes show the same frameless animation first.  A saved connection
# continues directly into the batch UI; a missing one opens setup afterwards.
Show-StartupSplash

# Package availability is enforced by 使用期限检查.ps1 before this UI starts.
# The generic installer intentionally does not carry a previous package's
# unrelated 30-day prompt or its local approval state.

if ($null -eq $connection) {
    # Do not show a separate first-run dialog. The main launcher UI already
    # contains the Photoshop path, Browse, and Connect controls.
    $connection = [pscustomobject]@{
        Executable = ''
        ProgId = 'Photoshop.Application'
        VersionPrefix = ''
    }
}

$interface = Get-PackagedInterface
Start-PackagedInterface -InterfaceScript $interface -Connection $connection
