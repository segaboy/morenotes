[CmdletBinding()]
param([string]$MoreTabsVersion = '0.2.69', [string]$TrayVersion = '0.2.4')
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot
$cache = Join-Path $repo 'artifacts\distribution\components'
$installer = New-Object -ComObject WindowsInstaller.Installer
function Get-BetaComponent([string]$Id, [string]$Version, [string]$ExpectedName) {
    if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw "Use a three-part version for $Id." }
    $path = (Get-Item -LiteralPath (Join-Path $cache "$Id\$Version\$Id.msi")).FullName
    $db = $installer.OpenDatabase($path, 0)
    foreach ($pair in @{ ProductName = $ExpectedName; ProductVersion = $Version }.GetEnumerator()) {
        $view = $db.OpenView("SELECT Value FROM Property WHERE Property='$($pair.Key)'")
        [void]$view.Execute()
        if ($view.Fetch().StringData(1) -cne $pair.Value) { throw "Unexpected $($pair.Key) in $path." }
        [void]$view.Close()
    }
    if ($Id -eq 'MoreTabs') {
        $view = $db.OpenView("SELECT Target FROM Shortcut WHERE Shortcut='UninstallBeta'")
        [void]$view.Execute()
        $row = $view.Fetch()
        if (!$row -or $row.StringData(1) -ne '[#BetaUninstaller]') { throw 'The beta MSI must include the graphical uninstaller.' }
        [void]$view.Close()
    }
    return $path
}
$tabs = Get-BetaComponent 'MoreTabs' $MoreTabsVersion 'MoreTabs - Private Beta 1'
$tray = Get-BetaComponent 'MoreNotes.Tray' $TrayVersion 'MoreNotes Tray'
$dest = [IO.Directory]::CreateDirectory((Join-Path $repo "artifacts\packages\MoreTabs\$MoreTabsVersion\Installer")).FullName
$work = [IO.Directory]::CreateDirectory((Join-Path $dest ([guid]::NewGuid().ToString('N')))).FullName
$name = "MoreTabs-Private-Beta-1-$MoreTabsVersion-Setup.exe"
try {
    $metadata = [xml]'<build privateBeta="true"/>'
    $metadata.DocumentElement.SetAttribute('tabs', $MoreTabsVersion)
    $metadata.DocumentElement.SetAttribute('tray', $TrayVersion)
    $metadata.Save((Join-Path $work 'build.xml'))
    $info = @"
using System.Reflection;
[assembly: AssemblyTitle("MoreTabs Private Beta 1 Setup")]
[assembly: AssemblyProduct("MoreTabs Private Beta 1")]
[assembly: AssemblyCompany("MoreNotes")]
[assembly: AssemblyFileVersion("$MoreTabsVersion.0")]
"@
    [IO.File]::WriteAllText((Join-Path $work 'Version.cs'), $info)
    $collector = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'usb\Collect MoreTabs diagnostics.cmd'))
    [IO.File]::WriteAllText((Join-Path $work 'Collect.cmd'), ($collector -replace '\r?\n', [Environment]::NewLine), [Text.Encoding]::ASCII)
    $icon = Join-Path $repo 'assets\brand\morenotes-icon.ico'
    $source = 'Setup.cs','Release.cs','MenuPayload.cs','ModuleControl.cs' | ForEach-Object { Join-Path $repo "distribution\$_" }
    $exe = Join-Path $work $name
    & (Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe') /nologo /target:winexe /platform:x64 /warnaserror+ "/out:$exe" "/win32icon:$icon" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Xml.Linq.dll "/resource:$tabs,MoreTabs.msi" "/resource:$tray,MoreNotes.Tray.msi" "/resource:$work\build.xml,build.xml" "/resource:$work\Collect.cmd,diagnostics.cmd" (Join-Path $work 'Version.cs') @source
    if ($LASTEXITCODE) { throw 'Could not compile the private beta installer.' }
    $output = Join-Path $dest $name
    if ([IO.File]::Exists($output)) { [IO.File]::Replace($exe, $output, (Join-Path $work 'previous.exe')) }
    else { [IO.File]::Move($exe, $output) }
    Write-Output $output
} finally {
    if ([IO.Path]::GetDirectoryName($work) -eq $dest -and [IO.Path]::GetFileName($work) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
