# Offline checks. No OneNote automation object or real ribbon event is opened.
[CmdletBinding(DefaultParameterSetName='Package')]
param([Parameter(ParameterSetName='Helper')][string]$HelperPath,
      [Parameter(ParameterSetName='Package')][string]$PackagePath)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -eq 'Core') {
    # Exercise the Framework 4.x event APIs used by the shipped executable.
    $testArgs = @()
    if ($HelperPath) { $testArgs = @('-HelperPath', $HelperPath) }
    if ($PackagePath) { $testArgs = @('-PackagePath', $PackagePath) }
    & (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath @testArgs
    if ($LASTEXITCODE -ne 0) { throw 'Connection diagnostics checks failed.' }
    return
}
if (-not $PackagePath) { $PackagePath = Join-Path (Split-Path -Parent $PSScriptRoot) 'artifacts\package' }
if (-not $HelperPath) { $HelperPath = Join-Path $PackagePath 'MoreMarkdown.Connect.exe' }
$helper = (Get-Item -LiteralPath $HelperPath).FullName
$type = [Reflection.Assembly]::LoadFrom($helper).GetType('Connect', $true)
$flags = [Reflection.BindingFlags]'NonPublic,Static'
$failure = $type.GetMethod('FailureCode', $flags)
$report = $type.GetMethod('ReportRibbon', $flags)
$paste = $type.GetMethod('ReportPaste', $flags)
$owns = $type.GetMethod('OwnsClass', $flags)
$retire = $type.GetMethod('VerifyThenRetire', $flags)
$manage = $type.GetMethod('ManageWorker', $flags)
$route = $type.GetMethod('ConnectWhenNeeded', $flags)
$parseTargets = $type.GetMethod('RetirementTargets', $flags)
$target = 'MoreNotes.MoreMarkdown.Bridge'
$class = 'A94B2DB8-A833-4050-9EFB-FF336A6FE8BC'
$oldIds = @('MoreNotes.MoreMarkdown.2', 'MoreNotes.MoreMarkdown')
$oldClasses = @('6BD4AE32-0883-4DE4-9D73-A74656A05179', '07D17A25-40F7-40B8-AF63-22C5F1AEB7BD')
if ($type.GetField('Target', $flags).GetRawConstantValue() -cne $target -or
    $type.GetField('TargetClass', $flags).GetRawConstantValue() -cne $class) { throw 'Wrong bridge identity.' }
if (!$owns.Invoke($null, @($target, "{$class}", $target, $class)) -or
    $owns.Invoke($null, @('MoreNotes.MoreTabs.PageMenu', $class, $target, $class)) -or
    $owns.Invoke($null, @($target, [Guid]::Empty.ToString(), $target, $class))) { throw 'Identity check failed.' }

# A fresh fixture DLL gives these signals MVIDs/protocols that cannot identify an installed module.
$protocol = '1.' + [Guid]::NewGuid().ToString('N')
$fixtureDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('MoreMarkdownDiag-' + [Guid]::NewGuid().ToString('N')))).FullName
$fixture = Join-Path $fixtureDir 'Fixture.dll'
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$cs = Join-Path $fixtureDir 'Fixture.cs'
$source = '[assembly: System.Reflection.AssemblyInformationalVersion("' + $protocol + '")] internal class Fixture { }'
try {
    [IO.File]::WriteAllText($cs, $source)
    & $csc /nologo /target:library "/out:$fixture" $cs
    if ($LASTEXITCODE -ne 0) {throw 'Could not create the diagnostic fixture.'}
    $fixtureBuild = [Reflection.Assembly]::ReflectionOnlyLoad([IO.File]::ReadAllBytes($fixture)).ManifestModule.ModuleVersionId.ToString('N')
    $ribbon = [Threading.EventWaitHandle]::new($false, 'ManualReset', "Local\MoreNotes.MoreMarkdown.Bridge.Ribbon.$fixtureBuild")
    $legacyRibbon = [Threading.EventWaitHandle]::new($true, 'ManualReset', "Local\MoreNotes.MoreMarkdown.Ribbon.$fixtureBuild")
    $protocolEvent = [Threading.EventWaitHandle]::new($false, 'ManualReset', "Local\MoreNotes.MoreMarkdown.Bridge.Protocol.$protocol")
    $otherProtocol = [Threading.EventWaitHandle]::new($true, 'ManualReset', ('Local\MoreNotes.MoreMarkdown.Bridge.Protocol.1.' + [Guid]::NewGuid().ToString('N')))
    $pasteEvent = [Threading.EventWaitHandle]::new($false, 'ManualReset', "Local\MoreNotes.MoreMarkdown.Paste.$fixtureBuild")
    try {
        $rargs = @($fixture.PSObject.BaseObject, $false)
        $pargs = @($fixture.PSObject.BaseObject)
        if ($report.Invoke($null, $rargs) -ne 8) { throw 'A legacy ribbon or foreign protocol matched.' }
        [void]$ribbon.Set()
        if ($report.Invoke($null, $rargs) -ne 0) { throw 'Exact ribbon callback missing.' }
        if ($paste.Invoke($null, $pargs) -ne 9) { throw 'Ribbon falsely reported as paste.' }
        [void]$ribbon.Reset()
        [void]$pasteEvent.Set()
        if ($report.Invoke($null, $rargs) -ne 8) { throw 'Paste falsely reported as ribbon.' }
        if ($paste.Invoke($null, $pargs) -ne 0) { throw 'Engine paste receipt missing.' }
        [void]$protocolEvent.Set()
        if ($report.Invoke($null, $rargs) -ne 0) { throw 'Equivalent bridge protocol did not match.' }
        $missing = Join-Path $fixtureDir 'absent.dll'
        if ($report.Invoke($null, @($missing.PSObject.BaseObject, $false)) -ne 8 -or
            $paste.Invoke($null, @($missing.PSObject.BaseObject)) -ne 9) { throw 'Missing assembly returned success.' }
    } finally {
        $ribbon.Dispose(); $legacyRibbon.Dispose(); $protocolEvent.Dispose(); $otherProtocol.Dispose(); $pasteEvent.Dispose()
    }
} finally {
    [IO.File]::Delete($cs); [IO.File]::Delete($fixture); [IO.Directory]::Delete($fixtureDir)
}

function Test-Retirement([string[]]$cli, [int]$before, [int]$verifyCode, [int]$retireCode,
    [int]$expectedCode, [string[]]$expectedCalls) {
    $inputArgs = [object[]]::new(1)
    $inputArgs[0] = $cli
    $owned = $parseTargets.Invoke($null, $inputArgs)
    if ($null -eq $owned) {throw "Unexpected invalid command: $cli"}
    $calls = [Collections.Generic.List[string]]::new()
    [Func[int]]$verifyState = { $calls.Add('verify'); return $verifyCode }
    [Func[string,string,int]]$retireClass = {
        param($id, $guid)
        $calls.Add("$id/$guid")
        return $retireCode
    }
    [Func[int]]$preflight = { $calls.Add('receipt'); return $before }
    $office = [Management.Automation.LanguagePrimitives]::ConvertTo({
        param([string[]]$targets)
        $calls.Add('office')
        return $retire.Invoke($null, @($targets, $verifyState, $retireClass))
    }, $route.GetParameters()[3].ParameterType)
    $code = $route.Invoke($null, @(($cli[0] -ne '--status'), $owned, $preflight, $office))
    if ($code -ne $expectedCode -or ($calls -join ',') -cne ($expectedCalls -join ',')) {
        throw "Retirement ordering failed. code=$code operations=$calls"
    }
}
$older = "$($oldIds[0])/$($oldClasses[0])"
$oldest = "$($oldIds[1])/$($oldClasses[1])"
$bridgePath = 'C:\test\MoreMarkdown.Bridge.dll'
$both = @('--connect-and-retire', $bridgePath, $oldIds[0], $oldIds[1])
Test-Retirement @('--connect') 0 0 0 0 @('receipt')
Test-Retirement @('--connect') 8 0 0 0 @('receipt','office','verify')
Test-Retirement @('--status') 0 0 0 0 @('office','verify')
Test-Retirement $both 0 8 0 8 @('office','verify')
Test-Retirement $both 0 0 4 4 @('office','verify',$older)
Test-Retirement $both 0 0 0 0 @('office','verify',$older,$oldest)
Test-Retirement @('--connect-and-retire',$bridgePath,$oldIds[0]) 0 0 0 0 @('office','verify',$older)
Test-Retirement @('--connect-and-retire',$bridgePath,$oldIds[1]) 0 0 0 0 @('office','verify',$oldest)
foreach ($cli in @(
    @('--connect-and-retire',$bridgePath),
    @('--connect-and-retire',$bridgePath,'MoreNotes.MoreTabs.PageMenu'),
    @('--connect-and-retire',$bridgePath,$oldIds[0],$oldIds[0])
)) {
    $inputArgs = [object[]]::new(1)
    $inputArgs[0] = [string[]]$cli
    if ($null -ne $parseTargets.Invoke($null, $inputArgs)) {throw "Invalid retirement accepted: $cli"}
}

# Call the actual lifecycle logic with isolated callbacks. Never create or open
# the worker's production owner, stop, build receipt, control mutex or install path.
$actionType = $manage.GetParameters()[3].ParameterType
function Test-Worker([string]$mode, [bool]$running, [string]$before, [string]$after,
    [string]$expectedCommand, [int]$expectedCode) {
    $state = @{ Running = $running; Applied = ''; Waits = @() }
    [Func[bool]]$isRunning = { return $state.Running }
    [Func[int,string]]$receipt = {
        param($timeout)
        $state.Waits += $timeout
        if ($state.Applied) { return $after }
        return $before
    }
    $apply = [Management.Automation.LanguagePrimitives]::ConvertTo({
        param($command)
        if ($state.Applied) { throw 'Lifecycle command issued twice.' }
        $state.Applied = $command.ToString()
        $state.Running = $state.Applied -ne 'Exit'
    }, $actionType)
    $code = $manage.Invoke($null, @($mode, $isRunning, $receipt, $apply))
    if ($code -ne $expectedCode -or $state.Applied -cne $expectedCommand) {
        throw "$mode failed: expected $expectedCommand/$expectedCode, got $($state.Applied)/$code"
    }
    if ($expectedCommand -in 'Start','Reload' -and $state.Waits[-1] -le 0) {throw 'Worker readiness omitted after launch.'}
}
Test-Worker '--worker-status' $true 'confirmed' '' '' 0
Test-Worker '--worker-status' $false 'confirmed' '' '' 10
Test-Worker '--worker-status' $true 'unobserved' '' '' 10
Test-Worker '--apply-worker' $true 'confirmed' '' '' 0
Test-Worker '--apply-worker' $false '' 'confirmed' 'Start' 0
Test-Worker '--apply-worker' $true 'unobserved' 'confirmed' 'Reload' 0
Test-Worker '--apply-worker' $true 'access-denied' '' '' 10
Test-Worker '--apply-worker' $true 'unobserved' 'unobserved' 'Reload' 10
Test-Worker '--reload-worker' $true 'confirmed' 'confirmed' 'Reload' 0
Test-Worker '--reload-worker' $false '' 'confirmed' 'Start' 0
Test-Worker '--stop-worker' $true '' '' 'Exit' 0

foreach ($case in @(
    @('connect', '80010001', 5), @('refresh', '8001010A', 5),
    @('connect', '80040154', 6), @('connect', '80004005', 4), @('discover', '80004005', 6)
)) {
    $hr = [Convert]::ToInt32($case[1], 16)
    if ($failure.Invoke($null, @($case[0], $hr)) -ne $case[2]) { throw "Wrong diagnosis for $($case[0]) HRESULT $($case[1])." }
}
# The obsolete generic --reload flag must never reach Office automation.
$launch = New-Object Diagnostics.ProcessStartInfo($helper, '--reload')
$launch.UseShellExecute = $false
$launch.RedirectStandardError = $true
$launch.CreateNoWindow = $true
$invalid = [Diagnostics.Process]::Start($launch)
try {
    $null = $invalid.StandardError.ReadToEnd()
    $invalid.WaitForExit()
    if ($invalid.ExitCode -ne 64) { throw 'Obsolete --reload was accepted.' }
} finally { $invalid.Dispose() }
Write-Output 'PASS independent exact/protocol/engine receipts, ordered owned retirement, worker start/reload/stop decisions and COM diagnostics.'
