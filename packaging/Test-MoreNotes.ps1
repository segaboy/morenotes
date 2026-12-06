[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$PublicKey,
    [string]$FeedDirectory = 'C:\Repos\MoreNotesBuilds',
    [string]$Python = 'python',
    [switch]$LiveMsi,
    [switch]$ModuleSelfTest,
    [switch]$TrayControlTest
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$scratch = [IO.Directory]::CreateDirectory((Join-Path $root 'artifacts\installation-tests')).FullName
$test = [IO.Directory]::CreateDirectory((Join-Path $scratch ([Guid]::NewGuid().ToString('N')))).FullName
try {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    $exe = Join-Path $test 'FeedTests.exe'
    & $csc /nologo /target:exe /platform:x64 /warnaserror+ "/out:$exe" /r:System.Xml.Linq.dll /r:System.Windows.Forms.dll (Join-Path $root 'distribution\Release.cs') (Join-Path $PSScriptRoot 'tests\FeedTests.cs')
    if ($LASTEXITCODE) { throw 'Could not compile feed checks.' }
    & $exe ([IO.Path]::GetFullPath($FeedDirectory)) (Resolve-Path $PublicKey).Path $test
    if ($LASTEXITCODE) { throw 'Feed verification failed.' }
    & $Python -B (Join-Path $PSScriptRoot 'tests\inspect_msi.py') $test
    if ($LASTEXITCODE) { throw 'MSI verification failed.' }
    if ($TrayControlTest) {
        $controls = Join-Path $test 'TrayControlTests.exe'
        & $csc /nologo /target:exe /platform:x64 /warnaserror+ "/out:$controls" (Join-Path $PSScriptRoot 'tests\TrayControlTests.cs')
        if ($LASTEXITCODE) { throw 'Could not compile tray control checks.' }
        & $controls (Join-Path $test 'Dev\MoreNotes.Tray\MoreNotes.Tray.exe') $test
        if ($LASTEXITCODE) { throw 'Packaged tray control checks failed.' }
    }
    if ($ModuleSelfTest) {
        $module = Join-Path $test 'Dev\MoreTabs'
        $native = Get-ChildItem -LiteralPath $module -Filter 'MoreTabs.PageMenu.*.dll'
        $output = Join-Path $scratch 'packaged-selftest.log'
        $errors = Join-Path $scratch 'packaged-selftest-errors.log'
        $p = Start-Process -FilePath (Join-Path $module 'MoreTabs.exe') -ArgumentList ('SelfTest "{0}"' -f $native.FullName) -WindowStyle Hidden -Wait -PassThru -RedirectStandardOutput $output -RedirectStandardError $errors
        if ($p.ExitCode -ne 0) { throw ("Packaged MoreTabs self-test failed. See $errors. " + (Get-Content $errors -TotalCount 5 | Out-String)) }
        Write-Output ("PASS packaged MoreTabs self-test with {0} passing checks." -f @(Select-String -LiteralPath $output -Pattern '^PASS').Count)
    }
    if ($LiveMsi) { & (Join-Path $PSScriptRoot 'tests\Test-InstalledModules.ps1') -ExtractedPackages $test }
} finally {
    if ((Split-Path $test) -eq $scratch -and (Split-Path $test -Leaf) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $test -Recurse -Force
    }
}

