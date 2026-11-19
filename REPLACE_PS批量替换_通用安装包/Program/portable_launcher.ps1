[CmdletBinding()]
param(
    [switch]$CheckOnly,
    [switch]$Reconfigure
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$packageRoot = Split-Path -Parent $PSScriptRoot
$packageLogFolder = Join-Path $packageRoot '日志'
$packageLogPath = Join-Path $packageLogFolder 'portable_launch.log'
$fallbackLogFolder = Join-Path ([System.IO.Path]::GetTempPath()) 'Portable_PS_Artboard_Batch'
$fallbackLogPath = Join-Path $fallbackLogFolder 'portable_launch.log'
$script:activeLogPath = $fallbackLogPath

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Restart-ElevatedLauncher {
    $argumentList = @('-NoLogo','-NoProfile','-STA','-ExecutionPolicy','Bypass','-File',('"' + $PSCommandPath + '"'))
    if ($CheckOnly) { $argumentList += '-CheckOnly' }
    if ($Reconfigure) { $argumentList += '-Reconfigure' }
    $child = Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argumentList -Wait -PassThru
    exit $child.ExitCode
}

function Write-LaunchLog {
    param([string]$Text)

    $primaryWritten = $false
    try {
        New-Item -ItemType Directory -Path $packageLogFolder -Force | Out-Null
        [System.IO.File]::WriteAllText($packageLogPath, $Text, (New-Object System.Text.UTF8Encoding($true)))
        $primaryWritten = $true
    }
    catch { }

    New-Item -ItemType Directory -Path $fallbackLogFolder -Force | Out-Null
    [System.IO.File]::WriteAllText($fallbackLogPath, $Text, (New-Object System.Text.UTF8Encoding($true)))
    $script:activeLogPath = if ($primaryWritten) { $packageLogPath } else { $fallbackLogPath }
}

try {
    Write-LaunchLog ("STARTED|" + (Get-Date).ToString('o') + "|ROOT=" + $packageRoot)
    # The issued offline package can have a finite use window. This is checked
    # before Photoshop or the main UI are started.
    $timeGate = Join-Path $PSScriptRoot '使用期限检查.ps1'
    if (-not (Test-Path -LiteralPath $timeGate -PathType Leaf)) {
        throw 'The offline duration check is missing: 使用期限检查.ps1。'
    }
    & $timeGate
    $env:REPLACE_TIME_GATE_PASSED = '1'
    # Use the named bootstrap entrypoint. Scanning every PS1 file can include
    # the launcher itself because $PSCommandPath is not stable inside a
    # Where-Object script block on older Windows PowerShell builds.
    $bootstrap = Join-Path $PSScriptRoot '启动便携版.ps1'
    if ((-not (Test-Path -LiteralPath $bootstrap -PathType Leaf)) -or (-not (Select-String -LiteralPath $bootstrap -SimpleMatch -Quiet -Pattern 'function Get-RegisteredPhotoshop'))) {
        throw 'The Photoshop detection script is missing: 启动便携版.ps1。'
    }
    # Do not splat switch names as strings here: Windows PowerShell can pass
    # them positionally to the path parameter of the bootstrap script.
    if ($CheckOnly -and $Reconfigure) {
        & $bootstrap -CheckOnly -Reconfigure
    }
    elseif ($CheckOnly) {
        & $bootstrap -CheckOnly
    }
    elseif ($Reconfigure) {
        & $bootstrap -Reconfigure
    }
    else {
        & $bootstrap
    }
    Write-LaunchLog ("COMPLETED|" + (Get-Date).ToString('o') + "|BOOTSTRAP=" + $bootstrap)
}
catch {
    $failureMessage = $_.Exception.Message
    # 到期是正常的受限安装包状态，不向接收方暴露路径、日志或 PowerShell 堆栈。
    $isUsageLimit = $failureMessage -match '可用时间已结束|系统时间回退|使用期限状态文件|发行期限配置'
    if ($isUsageLimit) {
        try {
            Add-Type -AssemblyName PresentationFramework
            [System.Windows.MessageBox]::Show(
                "使用时间已限制。`n可用时间已结束。",
                'REPLACE PS Batch Tool',
                'OK',
                'Warning'
            ) | Out-Null
        }
        catch { }
        exit 2
    }
    # Photoshop's COM server may be configured to require an elevated client.
    # Retry the complete portable launcher once at the same integrity level as
    # Photoshop instead of showing a misleading template/data error.
    if ((-not (Test-IsAdministrator)) -and $failureMessage -match 'Access is denied|E_ACCESSDENIED|80070005') {
        try { Restart-ElevatedLauncher } catch { }
    }
    $details = "FAILED|" + (Get-Date).ToString('o') + [Environment]::NewLine +
        ('MESSAGE|' + $failureMessage) + [Environment]::NewLine +
        ('POSITION|' + $_.InvocationInfo.PositionMessage) + [Environment]::NewLine +
        ('STACK|' + $_.ScriptStackTrace) + [Environment]::NewLine +
        $_.Exception.ToString()
    try { Write-LaunchLog $details } catch { }
    try {
        Add-Type -AssemblyName PresentationFramework
        [System.Windows.MessageBox]::Show(
            'Launch failed: ' + $failureMessage + [Environment]::NewLine + [Environment]::NewLine +
            'Diagnostic log: ' + $script:activeLogPath,
            'Portable Photoshop Batch',
            'OK',
            'Error'
        ) | Out-Null
    }
    catch { }
    Write-Error $details
    exit 1
}
