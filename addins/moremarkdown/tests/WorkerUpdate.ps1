[CmdletBinding()]
param(
    [string]$PackagePath,
    [string]$ReplacementPackage
)
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$repository = Split-Path -Parent (Split-Path -Parent $project)
if (-not $PackagePath) {
    $PackagePath = Join-Path $project 'artifacts\package'
    if (-not (Test-Path -LiteralPath (Join-Path $PackagePath 'MoreMarkdown.Worker.exe'))) {
        & (Join-Path $project 'Build.ps1') | Out-Host
    }
}
$packageA = (Resolve-Path -LiteralPath $PackagePath).ProviderPath
$packageB = if ($ReplacementPackage) { (Resolve-Path -LiteralPath $ReplacementPackage).ProviderPath } else { $packageA }
$root = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\tests\worker-update')).FullName
$run = [IO.Directory]::CreateDirectory((Join-Path $root ([Guid]::NewGuid().ToString('N')))).FullName
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$gac = Join-Path $env:WINDIR 'assembly'
$office = Join-Path $gac 'GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll'
$interop = Join-Path $gac 'GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
$extensibility = Join-Path $gac 'GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll'
try {
    # Copy both snapshots before starting the first worker. Nothing in a live Office
    # registration, user module directory, real clipboard, or package feed is read or changed.
    $stageA = Join-Path $run 'A'
    $stageB = Join-Path $run 'B'
    Copy-Item -LiteralPath $packageA -Destination $stageA -Recurse
    Copy-Item -LiteralPath $packageB -Destination $stageB -Recurse
    $engineB = Join-Path $stageB 'MoreMarkdown.dll'
    if (-not $ReplacementPackage) {
        # Build the real engine again in isolation. Framework CSC assigns each build a
        # new MVID, without replacing an executable or DLL loaded by another process.
        $sources = @(Get-ChildItem -LiteralPath $project -Filter '*.cs' -File | Sort-Object Name | ForEach-Object FullName)
        $channel = Join-Path $project 'bridge\CommandChannel.cs'
        & $compiler /nologo /codepage:65001 /target:library /platform:anycpu /optimize+ /warnaserror+ "/out:$engineB" "/r:$office" "/r:$interop" "/r:$extensibility" /r:System.Core.dll /r:System.Drawing.dll /r:System.Web.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll @sources $channel
        if ($LASTEXITCODE) { throw 'Could not compile the replacement engine.' }
        $manifest = Join-Path $stageB 'manifest.json'
        $rows = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $manifest -Raw)
        $entry = @($rows | Where-Object { $_.name -ceq 'MoreMarkdown.dll' })
        if ($entry.Count -ne 1) { throw 'Expected one engine entry in the package manifest.' }
        $entry[0].sha256 = (Get-FileHash -LiteralPath $engineB).Hash
        ConvertTo-Json -InputObject $rows | Set-Content -LiteralPath $manifest -Encoding UTF8
    }

    $bridgeA = Join-Path $stageA 'MoreMarkdown.Bridge.dll'
    $bridgeB = Join-Path $stageB 'MoreMarkdown.Bridge.dll'
    if ((Get-FileHash -LiteralPath $bridgeA).Hash -ne (Get-FileHash -LiteralPath $bridgeB).Hash) {
        throw 'The replacement changes the Office shim. This test covers an engine-only upgrade.'
    }
    $bridge = Join-Path $run 'MoreMarkdown.Bridge.dll'
    Copy-Item -LiteralPath $bridgeA -Destination $bridge
    $hostExe = Join-Path $run 'MoreMarkdown.WorkerUpdateTests.exe'
    & $compiler /nologo /target:exe /warnaserror+ "/out:$hostExe" "/r:$bridge" "/r:$office" "/r:$extensibility" (Join-Path $repository 'distribution\ModuleControl.cs') (Join-Path $PSScriptRoot 'WorkerUpdate.cs')
    if ($LASTEXITCODE) { throw 'Could not compile the worker update test.' }

    $engineA = Join-Path $stageA 'MoreMarkdown.dll'
    $buildA = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($engineA)).ManifestModule.ModuleVersionId
    $buildB = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($engineB)).ManifestModule.ModuleVersionId
    & $hostExe (Join-Path $stageA 'MoreMarkdown.Worker.exe') (Join-Path $stageB 'MoreMarkdown.Worker.exe') $buildA.ToString() $buildB.ToString()
    if ($LASTEXITCODE) { throw 'Worker update test failed.' }
} finally {
    if ((Split-Path -Parent $run) -eq $root -and (Split-Path -Leaf $run) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $run -Recurse -Force
    }
}
