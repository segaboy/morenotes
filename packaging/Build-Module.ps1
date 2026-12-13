[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('MoreTabs','MoreNotes.Tray')][string]$Module,
    [Parameter(Mandatory)][string]$Version,
    [string]$Python = 'python',
    [string]$PublicKey,
    [string]$OutputDirectory,
    [switch]$PrivateBeta1,
    [scriptblock]$SignFile
)
$ErrorActionPreference = 'Stop'
if ($PrivateBeta1 -and $Module -ne 'MoreTabs') { throw 'Private Beta 1 packages the standalone MoreTabs module.' }
if (([version]$Version).ToString(3) -cne $Version) { throw 'Use a three-part MSI version.' }
$root = Split-Path $PSScriptRoot
if (!$OutputDirectory) { $OutputDirectory = Join-Path $root "artifacts\packages\$Module\$Version" }
$output = [IO.Directory]::CreateDirectory($OutputDirectory).FullName
$work = [IO.Directory]::CreateDirectory((Join-Path $output ([Guid]::NewGuid().ToString('N')))).FullName
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$icon = Join-Path $root 'assets\brand\morenotes-icon.ico'
$fileName = if ($PrivateBeta1) { "MoreNotes-MoreTabs-Private-Beta-1-$Version-x64.msi" } else { "$Module.msi" }
$msi = Join-Path $output $fileName
$stagedMsi = Join-Path $work $fileName
$cacheLock = $null
function Confirm-PackageSignature([string]$Path) {
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ($signature.SignatureType -ne 'Authenticode' -or $signature.Status -ne 'Valid' -or !$signature.TimeStamperCertificate) {
        throw "Expected a trusted, timestamped Authenticode signature on $([IO.Path]::GetFileName($Path)) (status: $($signature.Status))."
    }
}
function Invoke-PackageSignature([string]$Path) {
    & $SignFile $Path | Out-Host
    Confirm-PackageSignature $Path
}
try {
    if ($PrivateBeta1) {
        # Share the suite builder's version lock and immutable component. A future suite
        # that introduces the tray can reuse these exact bytes for an unchanged module.
        $cache = [IO.Directory]::CreateDirectory((Join-Path $root "artifacts\distribution\components\$Module\$Version")).FullName
        $cacheLock = [IO.File]::Open((Join-Path $cache 'build.lock'), 'OpenOrCreate', 'Write', 'None')
        $cached = Join-Path $cache "$Module.msi"
        if (Test-Path -LiteralPath $cached) {
            $installer = New-Object -ComObject WindowsInstaller.Installer
            $summary = $installer.SummaryInformation($cached, 0)
            if ($summary.Property(3) -ne 'MoreTabs - Private Beta 1') { throw "Version $Version already belongs to another package." }
            if ($SignFile) { Confirm-PackageSignature $cached }
            [IO.File]::Copy($cached, $msi, $true)
            Write-Output $msi
            return
        }
    }
    $life = Join-Path $work 'Lifecycle.exe'
    $control = Join-Path $root 'distribution\ModuleControl.cs'
    & $csc /nologo /warnaserror+ /target:winexe /platform:x64 "/out:$life" (Join-Path $PSScriptRoot 'Lifecycle.cs') $control (Join-Path $root 'distribution\MenuPayload.cs')
    if ($LASTEXITCODE) { throw 'Could not compile installer lifecycle helper.' }
    if ($Module -eq 'MoreTabs') {
        & (Join-Path $root 'addins\page-tabs\tools\Start-MoreTabsPrototype.ps1') -Mode Build -DistributionDirectory $work -DefaultThemesOnly:$PrivateBeta1
        if ($PrivateBeta1) {
            $uninstaller = Join-Path $work 'Uninstall MoreTabs Beta.exe'
            & $csc /nologo /warnaserror+ /target:winexe /platform:x64 "/out:$uninstaller" "/win32icon:$icon" /r:System.Windows.Forms.dll /r:System.Drawing.dll (Join-Path $PSScriptRoot 'BetaUninstaller.cs')
            if ($LASTEXITCODE) { throw 'Could not compile the private beta uninstaller.' }
        }
    } else {
        if (!$PublicKey -or !(Test-Path -LiteralPath $PublicKey)) { throw 'Supply the publisher public key to build the tray.' }
        $exe = Join-Path $work 'MoreNotes.Tray.exe'
        & $csc /nologo /warnaserror+ /target:winexe /platform:x64 "/out:$exe" "/win32icon:$icon" "/resource:$PublicKey,publisher.xml" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Xml.Linq.dll (Join-Path $root 'distribution\Tray.cs') (Join-Path $root 'distribution\Release.cs') $control
        if ($LASTEXITCODE) { throw 'Could not compile MoreNotes Tray.' }
    }
    if ($SignFile) {
        Invoke-PackageSignature $life
        if ($Module -eq 'MoreTabs') {
            Invoke-PackageSignature (Join-Path $work 'MoreTabs.exe')
            if ($PrivateBeta1) { Invoke-PackageSignature $uninstaller }
            $menu = @(Get-ChildItem -LiteralPath $work -File -Filter 'MoreTabs.PageMenu.*.dll')
            if ($menu.Count -ne 1) { throw 'Expected one MoreTabs page-menu DLL.' }
            Invoke-PackageSignature $menu[0].FullName
        } else {
            Invoke-PackageSignature $exe
        }
    }
    Copy-Item -LiteralPath (Join-Path $root 'LICENSE') -Destination (Join-Path $work 'LICENSE.txt')
    $msiArgs = @($Module, $Version, $work, $stagedMsi, $life, $icon)
    if ($PrivateBeta1) { $msiArgs += '--private-beta-1' }
    & $Python (Join-Path $PSScriptRoot 'msi.py') @msiArgs
    if ($LASTEXITCODE) { throw "Could not build $Module MSI." }
    if ($SignFile) { Invoke-PackageSignature $stagedMsi }
    if ($PrivateBeta1) {
        $pending = Join-Path $cache ([guid]::NewGuid().ToString('N') + '.msi')
        try {
            [IO.File]::Copy($stagedMsi, $pending)
            [IO.File]::Move($pending, $cached)
        } finally { if (Test-Path -LiteralPath $pending) { Remove-Item -LiteralPath $pending } }
    }
    [IO.File]::Copy($stagedMsi, $msi, $true)
    Write-Output $msi
} finally {
    if ($cacheLock) { $cacheLock.Dispose() }
    if ((Split-Path $work) -eq $output) { Remove-Item -LiteralPath $work -Recurse -Force }
}

