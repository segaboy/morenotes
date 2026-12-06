# Restart the installed command worker through the same lifecycle controller as the tray.
[CmdletBinding(SupportsShouldProcess)]
param([string]$PackagePath)
$ErrorActionPreference = 'Stop'
if (-not $PackagePath) { $PackagePath = Join-Path $PSScriptRoot 'artifacts\package' }
if ($PSCmdlet.ShouldProcess('MoreMarkdown worker', 'Reload the installed module')) {
    & (Join-Path $PackagePath 'Install.ps1') -Mode Reload
}
