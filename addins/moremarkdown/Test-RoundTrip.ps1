[CmdletBinding()]
param(
    [switch]$Live,
    [switch]$ReopenOnly,
    [switch]$MathOnly,
    [switch]$Sampler,
    [switch]$ResumeSampler,
    [string]$ReplaySamplerXml,
    [switch]$InstallOnPass,
    [string]$SchemaPath,
    [string]$EvidenceDirectory,
    [switch]$SelfTest,
    [string]$PackagePath,
    [string]$TestDirectory
)
$ErrorActionPreference = 'Stop'
if ($SelfTest -and ($Live -or $ReopenOnly -or $MathOnly -or $Sampler -or $ResumeSampler -or $ReplaySamplerXml -or $InstallOnPass)) {
    throw '-SelfTest runs both offline fixtures. Use the live, single-fixture and installer switches separately.'
}
if ($ReopenOnly -and $MathOnly) { throw 'ReopenOnly verifies the edited full fixture.' }
if ($ResumeSampler) {
    if ($ReopenOnly -or $MathOnly -or $ReplaySamplerXml) { throw 'Use -ResumeSampler separately from -ReopenOnly, -MathOnly and -ReplaySamplerXml.' }
    $Sampler = $true
    $Live = $true
}
if ($Sampler -and $MathOnly) { throw 'Use -Sampler and -MathOnly separately.' }
if ($ReplaySamplerXml -and (-not $Sampler -or $Live -or $ReopenOnly)) { throw 'Use -ReplaySamplerXml with -Sampler for an offline replay.' }
if ($InstallOnPass -and (-not $Sampler -or -not $Live -or $ReopenOnly -or $ReplaySamplerXml)) { throw 'Use -InstallOnPass with a fresh -Sampler -Live test.' }
if (-not $EvidenceDirectory) { $EvidenceDirectory = Join-Path $PSScriptRoot 'artifacts\evidence' }
$EvidenceDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($EvidenceDirectory)
if (-not $PackagePath) {
    $PackagePath = Join-Path $PSScriptRoot 'artifacts\package'
    if (-not (Test-Path -LiteralPath (Join-Path $PackagePath 'MoreMarkdown.dll'))) { & (Join-Path $PSScriptRoot 'Build.ps1') | Out-Host }
}
$package = (Resolve-Path -LiteralPath $PackagePath).ProviderPath
$assemblyPath = Join-Path $package 'MoreMarkdown.dll'
if (-not (Test-Path -LiteralPath $assemblyPath -PathType Leaf)) { throw "Missing MoreMarkdown.dll in $package" }
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
if (-not $TestDirectory) { $TestDirectory = Join-Path $PSScriptRoot 'artifacts\tests' }
$testDir = [IO.Directory]::CreateDirectory($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($TestDirectory)).FullName
$runner = Join-Path $testDir 'MoreMarkdown.RoundTrip.exe'
$testSource = Join-Path $PSScriptRoot 'tests\RoundTrip.cs'
$clipboardTests = Join-Path $PSScriptRoot 'tests\ClipboardInputTests.cs'
$samplerTests = Join-Path $PSScriptRoot 'tests\SamplerTests.cs'
$markdownCases = Join-Path $PSScriptRoot 'tests\MarkdownCases.cs'
& $compiler /nologo /codepage:65001 /platform:anycpu /warnaserror+ "/out:$runner" "/r:$pia" "/r:$assemblyPath" /r:System.Xml.Linq.dll $testSource $clipboardTests $samplerTests $markdownCases
if ($LASTEXITCODE -ne 0) { throw 'Could not compile round-trip test.' }
foreach ($item in (Get-ChildItem -LiteralPath $package -File)) {
    if ($item.Extension -notin '.ps1', '.json') { Copy-Item -LiteralPath $item.FullName -Destination $testDir -Force }
}
$renderer = Join-Path $package 'renderer'
if (Test-Path -LiteralPath $renderer -PathType Container) {
    Copy-Item -LiteralPath $renderer -Destination $testDir -Recurse -Force
}
$fixture = if ($Sampler) { 'tests\Unclaimed-Tuesdays.md' } else { 'tests\Till-and-routing.md' }
$testArgs = @((Join-Path $PSScriptRoot $fixture), $EvidenceDirectory)
if ($SelfTest) { $testArgs += '--self-test' }
if ($Sampler) { $testArgs += '--sampler' }
if ($ResumeSampler) { $testArgs += '--resume-sampler' }
if ($ReplaySamplerXml) { $testArgs += ('--replay=' + (Resolve-Path -LiteralPath $ReplaySamplerXml).Path) }
if ($SchemaPath) { $testArgs += (Resolve-Path -LiteralPath $SchemaPath).Path }
if ($Live -or $ReopenOnly) { $testArgs += '--live' }
if ($ReopenOnly) { $testArgs += '--reopen-only' }
if ($MathOnly) { $testArgs += '--math-only' }
& $runner @testArgs
if ($LASTEXITCODE -ne 0) { throw 'Round-trip test failed. See the diagnostic above.' }
if ($InstallOnPass) {
    $testedEngine = Get-FileHash -LiteralPath (Join-Path $testDir 'MoreMarkdown.dll')
    if ($testedEngine.Hash -ne (Get-FileHash -LiteralPath $assemblyPath).Hash) {
        throw 'The packaged MoreMarkdown engine changed during the live test. Run it again to install the tested version.'
    }
    & (Join-Path $package 'Install.ps1') -Mode Install
}

