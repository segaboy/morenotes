# Restore the SDK at build time. Installed MoreTabs uses the Evergreen runtime.
param([Parameter(Mandatory)][string]$Destination)
$ErrorActionPreference = 'Stop'
$version = '1.0.2365.46'
$hash = '1B0146D842344B8462520FB38AD8EFF46E52031C19B955376C227BEC619FAEFD'
$cache = [IO.Directory]::CreateDirectory((Join-Path (Split-Path $PSScriptRoot) 'artifacts\dependencies'))
$package = Join-Path $cache.FullName "Microsoft.Web.WebView2.$version.nupkg"
if (!(Test-Path -LiteralPath $package)) {
    $download = Join-Path $cache.FullName ([guid]::NewGuid().ToString('N') + '.tmp')
    try {
        Invoke-WebRequest -UseBasicParsing -Uri "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$version/microsoft.web.webview2.$version.nupkg" -OutFile $download
        if ((Get-FileHash -LiteralPath $download).Hash -ne $hash) { throw 'WebView2 package hash mismatch.' }
        try { [IO.File]::Move($download, $package) } catch [IO.IOException] { if (!(Test-Path -LiteralPath $package)) { throw } }
    } finally { if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download } }
}
if ((Get-FileHash -LiteralPath $package).Hash -ne $hash) { throw 'Cached WebView2 package hash mismatch.' }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($package)
try {
    foreach ($entry in 'lib/net45/Microsoft.Web.WebView2.Core.dll','lib/net45/Microsoft.Web.WebView2.Wpf.dll','build/native/x64/WebView2Loader.dll','LICENSE.txt') {
        $name = if ($entry -eq 'LICENSE.txt') { 'WebView2-LICENSE.txt' } else { [IO.Path]::GetFileName($entry) }
        $path = Join-Path $Destination $name
        [IO.Compression.ZipFileExtensions]::ExtractToFile($zip.GetEntry($entry), $path, $true)
        $path
    }
} finally { $zip.Dispose() }
