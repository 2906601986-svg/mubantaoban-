[CmdletBinding()]
param(
    [string]$ScriptName = '',
    [switch]$NoPause
)

# Chinese-named convenience entrypoint. The core uses an ASCII filename so it
# can also be started reliably by cmd.exe on systems with different codepages.
& (Join-Path $PSScriptRoot 'new_standalone_script.ps1') @PSBoundParameters
exit $LASTEXITCODE
