[CmdletBinding()]
param([string]$Case, [ValidateSet('Legacy','WorkerFix','HelperFix','Production')][string]$Style)

$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
if ($Case) {
    $helper = Join-Path $Case 'connector.exe'
    if ($Style -in 'Legacy','WorkerFix') {
        & $helper --apply-worker | Out-Host
        $result = $LASTEXITCODE
    } else {
        . (Join-Path $project 'WorkerInstall.ps1')
        $result = Invoke-WorkerHelper $helper @('--apply-worker')
    }
    [IO.File]::WriteAllText((Join-Path $Case 'shell-result'), [string]$result)
    exit 0
}

function Run-Case([string]$shell, [string]$style, [string]$folder) {
    $destination = [IO.Directory]::CreateDirectory((Join-Path $folder ([Guid]::NewGuid().ToString('N')))).FullName
    foreach ($name in 'connector.exe','MoreMarkdown.Worker.exe') {
        Copy-Item -LiteralPath (Join-Path $folder $name) -Destination $destination
    }
    if ($style -in 'Legacy','HelperFix') { [IO.File]::WriteAllText((Join-Path $destination 'legacy-launch'), '') }
    $arguments = @('-NoLogo','-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass',
        '-File',('"' + $PSCommandPath + '"'),'-Case',('"' + $destination + '"'),'-Style',$style)
    $proc = Start-Process -FilePath $shell -ArgumentList $arguments -PassThru -WindowStyle Hidden
    try {
        $timer = [Diagnostics.Stopwatch]::StartNew()
        while (!(Test-Path -LiteralPath (Join-Path $destination 'connector.pid'))) {
            if ($proc.HasExited -or $timer.Elapsed.TotalSeconds -gt 10) { throw "$style did not start its fixture worker." }
            Start-Sleep -Milliseconds 50
        }
        $connectorPid = [int][IO.File]::ReadAllText((Join-Path $destination 'connector.pid'))
        $workerPid = [int][IO.File]::ReadAllText((Join-Path $destination 'worker.pid'))
        $connector = Get-Process -Id $connectorPid -ErrorAction SilentlyContinue
        if ($connector -and !$connector.WaitForExit(2000)) { throw "$style connector itself did not exit." }
        if (!(Get-Process -Id $workerPid -ErrorAction SilentlyContinue)) { throw "$style worker exited too soon." }

        $returnedWhileWorkerLives = $proc.WaitForExit(2500)
        if ($style -eq 'Legacy' -and $returnedWhileWorkerLives) {
            throw 'The baseline did not reproduce the inherited-output-handle hang.'
        }
        if ($style -ne 'Legacy' -and !$returnedWhileWorkerLives) {
            throw "$style waited for the worker after the connector had exited."
        }
        [IO.File]::WriteAllText((Join-Path $destination 'release'), '')
        if (!$proc.WaitForExit(6000)) { throw "$style PowerShell never returned after the worker stopped." }
        $code = [IO.File]::ReadAllText((Join-Path $destination 'shell-result'))
        if ($code -ne '17') { throw "$style returned '$code' instead of the connector's exit code 17." }
        Write-Output "$(Split-Path -Leaf $shell) $style returned-before-worker-exited=$returnedWhileWorkerLives exit-code=$code"
    } finally {
        [IO.File]::WriteAllText((Join-Path $destination 'release'), '')
        [void]$proc.WaitForExit(6000)
        $proc.Dispose()
        $workerPidFile = Join-Path $destination 'worker.pid'
        if (Test-Path -LiteralPath $workerPidFile) {
            $child = Get-Process -Id ([int][IO.File]::ReadAllText($workerPidFile)) -ErrorAction SilentlyContinue
            if ($child) { [void]$child.WaitForExit(3000); $child.Dispose() }
        }
    }
}

$root = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\tests\helper-exit')).FullName
$run = [IO.Directory]::CreateDirectory((Join-Path $root ([Guid]::NewGuid().ToString('N')))).FullName
try {
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
    $fixture = Join-Path $PSScriptRoot 'WorkerHelperExit.cs'
    $control = Join-Path (Split-Path -Parent (Split-Path -Parent $project)) 'distribution\ModuleControl.cs'
    $sources = @($fixture, $control, (Join-Path $project 'tools\Connect.cs'), (Join-Path $project 'PasteProgress.cs'))
    $gac = Join-Path $env:WINDIR 'assembly\GAC_MSIL'
    $refs = @(
        '/r:'+(Join-Path $gac 'office\15.0.0.0__71e9bce111e9429c\office.dll')
        '/r:'+(Join-Path $gac 'Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll')
    )
    & $compiler /nologo /warnaserror+ /main:ConnectorFixture /target:exe ("/out:"+(Join-Path $run 'connector.exe')) @refs @sources
    if ($LASTEXITCODE) { throw 'Could not compile the fixture connector.' }
    & $compiler /nologo /warnaserror+ /main:ConnectorFixture /target:winexe ("/out:"+(Join-Path $run 'MoreMarkdown.Worker.exe')) @refs @sources
    if ($LASTEXITCODE) { throw 'Could not compile the fixture worker.' }
    $shells = @((Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'))
    $modern = Get-Command pwsh.exe -ErrorAction SilentlyContinue
    if ($modern) { $shells += $modern.Source }
    foreach ($shell in $shells) {
        foreach ($style in 'Legacy','WorkerFix','HelperFix','Production') { Run-Case $shell $style $run }
    }
} finally {
    if ((Split-Path -Parent $run) -eq $root -and (Split-Path -Leaf $run) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $run -Recurse -Force
    }
}
