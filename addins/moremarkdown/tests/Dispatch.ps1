[CmdletBinding()]
param([string]$PackagePath)
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
if (-not $PackagePath) {
    $PackagePath = Join-Path $project 'artifacts\package'
    if (-not (Test-Path -LiteralPath (Join-Path $PackagePath 'MoreMarkdown.dll'))) { & (Join-Path $project 'Build.ps1') | Out-Host }
}
$dll = (Get-Item -LiteralPath (Join-Path $PackagePath 'MoreMarkdown.dll')).FullName
$testDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('MoreMarkdownDispatch-' + [Guid]::NewGuid().ToString('N')))).FullName
$localDll = Join-Path $testDir 'MoreMarkdown.dll'
$exe = Join-Path $testDir 'MoreMarkdown.DispatchTests.exe'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$office = Join-Path $env:WINDIR 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll'
$extensibility = Join-Path $env:WINDIR 'assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll'
try {
    Copy-Item -LiteralPath $dll -Destination $localDll
    & $compiler /nologo /warnaserror+ "/out:$exe" "/r:$localDll" "/r:$office" "/r:$extensibility" /r:System.Windows.Forms.dll /r:System.Xml.Linq.dll (Join-Path $PSScriptRoot 'Dispatch.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Dispatcher test compilation failed.' }
    & $exe
    if ($LASTEXITCODE -ne 0) { throw 'Dispatcher regression failed.' }
} finally {
    [IO.File]::Delete($exe)
    [IO.File]::Delete($localDll)
    [IO.Directory]::Delete($testDir)
}
