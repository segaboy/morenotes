[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('MoreTabs','MoreNotes.Tray')][string]$Module,
    [Parameter(Mandatory)][string]$Version,
    [string]$Python = 'python',
    [string]$PublicKey,
    [string]$OutputDirectory
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (!$OutputDirectory) { $OutputDirectory = Join-Path $root "artifacts\packages\$Module\$Version" }
$output = [IO.Directory]::CreateDirectory($OutputDirectory).FullName
$work = [IO.Directory]::CreateDirectory((Join-Path $output ([Guid]::NewGuid().ToString('N')))).FullName
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$icon = Join-Path $root 'assets\brand\morenotes-icon.ico'
try {
    $life = Join-Path $work 'Lifecycle.exe'
    $control = Join-Path $root 'distribution\ModuleControl.cs'
    & $csc /nologo /warnaserror+ /target:winexe /platform:x64 "/out:$life" (Join-Path $PSScriptRoot 'Lifecycle.cs') $control (Join-Path $root 'distribution\MenuPayload.cs')
    if ($LASTEXITCODE) { throw 'Could not compile installer lifecycle helper.' }
    if ($Module -eq 'MoreTabs') {
        & (Join-Path $root 'addins\page-tabs\tools\Start-MoreTabsPrototype.ps1') -Mode Build -DistributionDirectory $work
    } else {
        if (!$PublicKey -or !(Test-Path -LiteralPath $PublicKey)) { throw 'Supply the publisher public key to build the tray.' }
        $exe = Join-Path $work 'MoreNotes.Tray.exe'
        & $csc /nologo /warnaserror+ /target:winexe /platform:x64 "/out:$exe" "/win32icon:$icon" "/resource:$PublicKey,publisher.xml" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Xml.Linq.dll (Join-Path $root 'distribution\Tray.cs') (Join-Path $root 'distribution\Release.cs') $control
        if ($LASTEXITCODE) { throw 'Could not compile MoreNotes Tray.' }
    }
    Copy-Item -LiteralPath (Join-Path $root 'LICENSE') -Destination (Join-Path $work 'LICENSE.txt')
    $msi = Join-Path $output "$Module.msi"
    & $Python (Join-Path $PSScriptRoot 'msi.py') $Module $Version $work $msi $life $icon
    if ($LASTEXITCODE) { throw "Could not build $Module MSI." }
    Write-Output $msi
} finally {
    if ((Split-Path $work) -eq $output) { Remove-Item -LiteralPath $work -Recurse -Force }
}

