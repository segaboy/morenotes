[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TrayVersion,
    [Parameter(Mandatory)][string]$MoreTabsVersion,
    [string]$Python = 'python',
    [string]$DefaultFeed = "\\$env:COMPUTERNAME\MoreNotesBuilds",
    [ValidateSet('Dev','Stable')][string]$DefaultChannel = 'Stable',
    [string]$PublisherKey
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$art = Join-Path $root 'artifacts\distribution'
if (!$PublisherKey) { $PublisherKey = Join-Path $art 'publisher\signing.dpapi' }
$dest = [IO.Directory]::CreateDirectory((Join-Path $art ("tray-{0}_tabs-{1}" -f $TrayVersion,$MoreTabsVersion))).FullName
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$pub = Join-Path $dest 'Publisher.exe'
$common = Join-Path $root 'distribution\Release.cs'
$public = Join-Path $dest 'publisher.xml'
& $csc /nologo /target:exe /platform:x64 /warnaserror+ "/out:$pub" /r:System.Security.dll /r:System.Xml.Linq.dll (Join-Path $root 'distribution\Publisher.cs') $common
if ($LASTEXITCODE) { throw 'Publisher build failed.' }
& $pub key $PublisherKey $public
if ($LASTEXITCODE) { throw 'Could not open the local signing identity.' }
$buildModule = Join-Path $PSScriptRoot 'Build-Module.ps1'
# Keep an unchanged module byte-identical across suite releases and channel promotions.
foreach ($id in 'MoreTabs','MoreNotes.Tray') {
    $version = if ($id -eq 'MoreTabs') { $MoreTabsVersion } else { $TrayVersion }
    $component = [IO.Directory]::CreateDirectory((Join-Path $art "components\$id\$version")).FullName
    $package = Join-Path $component "$id.msi"
    $lock = [IO.File]::Open((Join-Path $component 'build.lock'), 'OpenOrCreate', 'Write', 'None')
    try {
        $identity = Join-Path $component 'publisher.xml'
        if ($id -eq 'MoreNotes.Tray') {
            if ((Test-Path $identity) -and (Get-FileHash $identity).Hash -ne (Get-FileHash $public).Hash) {
                throw 'This tray version is already associated with another publisher key.'
            }
            Copy-Item -LiteralPath $public -Destination $identity -Force
        }
        if (!(Test-Path -LiteralPath $package)) {
            & $buildModule -Module $id -Version $version -Python $Python -PublicKey $public -OutputDirectory $component
        }
        Copy-Item -LiteralPath $package -Destination $dest -Force
    } finally { $lock.Dispose() }
}
$meta = [xml]'<build/>'
foreach ($pair in ([ordered]@{tray=$TrayVersion; tabs=$MoreTabsVersion; feed=$DefaultFeed; channel=$DefaultChannel}).GetEnumerator()) {
    $meta.DocumentElement.SetAttribute($pair.Key, $pair.Value)
}
$meta.Save((Join-Path $dest 'build.xml'))
$setup = Join-Path $dest 'MoreNotesSetup.exe'
$icon = Join-Path $root 'assets\brand\morenotes-icon.ico'
$menuPayload = Join-Path $root 'distribution\MenuPayload.cs'
$moduleControl = Join-Path $root 'distribution\ModuleControl.cs'
$inputs = @($common, (Join-Path $root 'distribution\Setup.cs'), $menuPayload, $moduleControl, $icon, $public,
    (Join-Path $dest 'build.xml'), (Join-Path $dest 'MoreTabs.msi'), (Join-Path $dest 'MoreNotes.Tray.msi'))
$fingerprint = ($inputs | ForEach-Object { (Get-FileHash -LiteralPath $_).Hash }) -join ' '
$stamp = Join-Path $dest 'setup.inputs'
if ((Test-Path $setup) -and (Test-Path $stamp) -and
    ([IO.File]::ReadAllText($stamp) -eq ($fingerprint + ' ' + (Get-FileHash $setup).Hash))) {
    Write-Output $setup
    return
}
& $csc /nologo /target:winexe /platform:x64 /warnaserror+ "/out:$setup" "/win32icon:$icon" /r:System.Windows.Forms.dll /r:System.Xml.Linq.dll /r:System.Drawing.dll "/resource:$dest\build.xml,build.xml" "/resource:$public,publisher.xml" "/resource:$dest\MoreTabs.msi,MoreTabs.msi" "/resource:$dest\MoreNotes.Tray.msi,MoreNotes.Tray.msi" (Join-Path $root 'distribution\Setup.cs') $common $menuPayload $moduleControl
if ($LASTEXITCODE) { throw 'Suite installer build failed.' }
[IO.File]::WriteAllText($stamp, ($fingerprint + ' ' + (Get-FileHash $setup).Hash))
Write-Output $setup

