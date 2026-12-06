[CmdletBinding()]
param([string]$PackageDirectory = (Join-Path (Split-Path -Parent $PSScriptRoot) 'artifacts\package'))
$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) {
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
$assembly = Get-Item -LiteralPath (Join-Path $PackageDirectory 'MoreMarkdown.dll')
$directory = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('MoreMarkdownClipboard-' + [guid]::NewGuid().ToString('N')))).FullName
$runner = Join-Path $directory 'ClipboardDesktop.exe'
try {
    & $compiler /nologo /platform:anycpu /warnaserror+ "/out:$runner" /reference:System.Xml.Linq.dll (Join-Path $PSScriptRoot 'ClipboardDesktop.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Could not compile the private clipboard test.' }
    & $runner $assembly.FullName
    $result = $LASTEXITCODE
    if ($result -ne 0 -and $result -ne 77) { throw "The private clipboard test failed (exit $result)." }
    if ($result -eq 77) { exit 77 }
} finally {
    if ([IO.File]::Exists($runner)) { [IO.File]::Delete($runner) }
    [IO.Directory]::Delete($directory)
}
