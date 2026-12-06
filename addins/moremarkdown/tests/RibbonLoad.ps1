[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$gac = Join-Path $env:WINDIR 'assembly'
$refs = @(
    (Join-Path $gac 'GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll')
    (Join-Path $gac 'GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll')
    'System.Core.dll', 'System.Drawing.dll', 'System.Windows.Forms.dll', 'System.Xml.dll', 'System.Xml.Linq.dll'
) | ForEach-Object { "/r:$_" }
$testDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N')))).FullName
$stamp = Join-Path $testDir 'TestVersion.cs'
$bridge = Join-Path $testDir 'MoreMarkdown.Bridge.dll'
$program = Join-Path $testDir 'MoreMarkdown.Bridge.Tests.exe'
$tabs = Join-Path (Split-Path -Parent $project) 'page-tabs'
$tabsStamp = Join-Path $testDir 'PageMenuBuild.cs'
$tabsDll = Join-Path $testDir 'MoreTabs.TestMenu.dll'
try {
    # Both build and compatible-protocol receipts are private to this fixture.
    $protocol = '1.' + [Guid]::NewGuid().ToString('N')
    [IO.File]::WriteAllText($stamp, '[assembly: System.Reflection.AssemblyInformationalVersion("' + $protocol + '")]')
    & $compiler /nologo /codepage:65001 /target:library /platform:anycpu /warnaserror+ "/out:$bridge" @refs $stamp (Join-Path $project 'bridge\NativeBridge.cs') (Join-Path $project 'bridge\CommandChannel.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Test bridge did not compile.' }
    $tabId = [guid]::NewGuid().ToString('D')
    [IO.File]::WriteAllText($tabsStamp, ('[assembly:System.Runtime.CompilerServices.InternalsVisibleTo("MoreMarkdown.Bridge.Tests")] internal static class PageMenuBuild {{ internal const string ClassId = "{0}"; }}' -f $tabId))
    $one = Join-Path $gac 'GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
    & $compiler /nologo /codepage:65001 /target:library /platform:anycpu /warnaserror+ "/out:$tabsDll" "/r:$one" @refs $tabsStamp (Join-Path $tabs 'prototype\PageMenuCommand.cs') (Join-Path $tabs 'prototype\OfficeReference.cs') (Join-Path $tabs 'page-menu\NativePageMenu.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Test MoreTabs page menu did not compile.' }
    & $compiler /nologo /codepage:65001 /target:exe /platform:anycpu /warnaserror+ "/out:$program" "/r:$bridge" "/r:$tabsDll" "/r:$one" @refs (Join-Path $PSScriptRoot 'BridgeRibbon.cs') (Join-Path $PSScriptRoot 'RibbonCoexistence.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Ribbon test did not compile.' }
    & $program $protocol
    if ($LASTEXITCODE -ne 0) { throw 'Ribbon handshake test failed.' }
} finally {
    [IO.File]::Delete($program)
    [IO.File]::Delete($bridge)
    [IO.File]::Delete($tabsDll)
    [IO.File]::Delete($tabsStamp)
    [IO.File]::Delete($stamp)
    [IO.Directory]::Delete($testDir)
}
