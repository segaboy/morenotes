[CmdletBinding()]
param([switch]$CompileOnly)
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$output = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\tests\native-caret')).FullName
$runner = Join-Path $output 'NativeCaretProbe.exe'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
& $compiler /nologo /warnaserror+ /platform:anycpu "/out:$runner" "/r:$pia" /r:System.Xml.Linq.dll /r:System.Web.dll (Join-Path $PSScriptRoot 'NativeCaretProbe.cs')
if ($LASTEXITCODE -ne 0) { throw 'Could not compile native caret probe.' }
if ($CompileOnly) { return }
& $runner
if ($LASTEXITCODE -ne 0) { throw 'Native caret probe did not complete. See artifacts\evidence\Native-Caret-Probe.txt.' }
