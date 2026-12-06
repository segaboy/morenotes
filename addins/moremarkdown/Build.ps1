[CmdletBinding()]
param([string]$OutputDirectory)
$ErrorActionPreference = 'Stop'

$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$gac = Join-Path $env:WINDIR 'assembly'
$compiler = Join-Path $framework 'csc.exe'
$references = @(
    (Join-Path $gac 'GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll')
    (Join-Path $gac 'GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll')
    (Join-Path $gac 'GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll')
    'System.Core.dll'
    'System.Drawing.dll'
    'System.Web.dll'
    'System.Windows.Forms.dll'
    'System.Xml.dll'
    'System.Xml.Linq.dll'
)
foreach ($path in @($compiler) + $references[0..2]) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "Required build component was not found: $path"
    }
}

$artifacts = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot 'artifacts')).FullName
$package = if ($OutputDirectory) { [IO.Path]::GetFullPath($OutputDirectory) } else { Join-Path $artifacts 'package' }
$stage = [IO.Directory]::CreateDirectory((Join-Path $artifacts ([Guid]::NewGuid().ToString('N')))).FullName
$buildGate = [Threading.Mutex]::new($false, 'Local\MoreNotes.MoreMarkdown.Build')
$locked = $false
try {
    try { $locked = $buildGate.WaitOne(60000) } catch [Threading.AbandonedMutexException] { $locked = $true }
    if (-not $locked) { throw 'Another MoreMarkdown build is in progress.' }
    $sources = @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.cs' -File | Sort-Object Name | ForEach-Object FullName)
    $refArgs = @($references | ForEach-Object { "/reference:$_" })
    $channel = Join-Path $PSScriptRoot 'bridge\CommandChannel.cs'
    $bridgeSources = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'bridge') -Filter '*.cs' -File | Sort-Object Name | ForEach-Object FullName)
    # Like MoreTabs' page menu, the Office-side assembly depends only on the
    # ribbon and wire contract. Changes to the converter don't rebuild it.
    $hashes = @($bridgeSources | ForEach-Object { (Get-FileHash -LiteralPath $_).Hash })
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $digest = $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes(($hashes -join ''))) }
    finally { $sha.Dispose() }
    $protocol = '1.' + [BitConverter]::ToString($digest, 0, 16).Replace('-', '').ToLowerInvariant()
    $bridgeCache = [IO.Directory]::CreateDirectory((Join-Path (Join-Path $artifacts 'bridge-cache') $protocol)).FullName
    $cachedBridge = Join-Path $bridgeCache 'MoreMarkdown.Bridge.dll'
    $bridge = Join-Path $stage 'MoreMarkdown.Bridge.dll'
    if (Test-Path -LiteralPath $cachedBridge -PathType Leaf) {
        Copy-Item -LiteralPath $cachedBridge -Destination $bridge
    } else {
        $info = Join-Path $stage 'BridgeInfo.cs'
        [IO.File]::WriteAllText($info, ('[assembly: System.Reflection.AssemblyInformationalVersion("{0}")]' -f $protocol))
        & $compiler /nologo /codepage:65001 /target:library /platform:anycpu /optimize+ /warnaserror+ "/out:$bridge" @refArgs $info @bridgeSources
        if ($LASTEXITCODE -ne 0) { throw 'MoreMarkdown ribbon bridge compilation failed.' }
        [IO.File]::Delete($info)
        $tempBridge = Join-Path $bridgeCache ([Guid]::NewGuid().ToString('N') + '.tmp')
        try { [IO.File]::Copy($bridge, $tempBridge); [IO.File]::Move($tempBridge, $cachedBridge) }
        finally { [IO.File]::Delete($tempBridge) }
    }
    $dll = Join-Path $stage 'MoreMarkdown.dll'
    & $compiler /nologo /utf8output /codepage:65001 /target:library /platform:anycpu /optimize+ /warnaserror+ "/out:$dll" @refArgs @sources $channel
    if ($LASTEXITCODE -ne 0) { throw 'MoreMarkdown compilation failed.' }
    $worker = Join-Path $stage 'MoreMarkdown.Worker.exe'
    & $compiler /nologo /codepage:65001 /target:winexe /platform:anycpu /optimize+ /warnaserror+ "/out:$worker" @refArgs "/reference:$dll" (Join-Path $PSScriptRoot 'worker\Worker.cs')
    if ($LASTEXITCODE -ne 0) { throw 'MoreMarkdown worker compilation failed.' }
    $connector = Join-Path $stage 'MoreMarkdown.Connect.exe'
    $moduleControl = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'distribution\ModuleControl.cs'
    & $compiler /nologo /codepage:65001 /target:exe /platform:anycpu /optimize+ /warnaserror+ "/out:$connector" @refArgs (Join-Path $PSScriptRoot 'tools\Connect.cs') (Join-Path $PSScriptRoot 'PasteProgress.cs') $moduleControl
    if ($LASTEXITCODE -ne 0) { throw 'MoreMarkdown connection helper compilation failed.' }

    & (Join-Path $PSScriptRoot 'Prepare-DiagramRenderer.ps1') -Destination $stage | Out-Host
    foreach ($scriptName in @('Install.ps1', 'WorkerInstall.ps1')) {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $scriptName) -Destination $stage
    }
    $contents = @(Get-ChildItem -LiteralPath $stage -File -Recurse | Sort-Object FullName | ForEach-Object {
        $relative = $_.FullName.Substring($stage.Length + 1).Replace('\', '/')
        [pscustomobject]@{ name = $relative; sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash }
    })
    ConvertTo-Json -InputObject $contents | Set-Content -LiteralPath (Join-Path $stage 'manifest.json') -Encoding UTF8
    [void][IO.Directory]::CreateDirectory($package)
    # The manifest is published last. An installer verifies every payload hash
    # before registering a build, including if a rebuild was interrupted.
    foreach ($entry in $contents) {
        $target = Join-Path $package $entry.name
        [void][IO.Directory]::CreateDirectory((Split-Path -Parent $target))
        Copy-Item -LiteralPath (Join-Path $stage $entry.name) -Destination $target -Force
    }
    Copy-Item -LiteralPath (Join-Path $stage 'manifest.json') -Destination $package -Force
    Write-Output $package
} finally {
    if ($locked) { $buildGate.ReleaseMutex() }
    $buildGate.Dispose()
    if ((Split-Path -Parent $stage) -eq $artifacts -and (Split-Path -Leaf $stage) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $stage -Recurse -Force
    }
}
