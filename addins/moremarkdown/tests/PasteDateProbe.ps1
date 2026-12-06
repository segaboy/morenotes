[CmdletBinding()]
param([switch]$CompileOnly)

$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$tests = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\tests\paste-date')).FullName
$runner = Join-Path $tests 'PasteDateProbe.exe'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
& $compiler /nologo /warnaserror+ /platform:anycpu "/out:$runner" "/r:$pia" /r:System.Xml.Linq.dll (Join-Path $PSScriptRoot 'PasteDateProbe.cs')
if ($LASTEXITCODE -ne 0) { throw 'Could not compile the OneNote date probe.' }
if ($CompileOnly) { return }
$evidence = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\evidence')).FullName
& $runner $evidence
if ($LASTEXITCODE -ne 0) { throw 'The probe did not complete its controls. See artifacts\evidence\Paste-Date-Probe.txt.' }
