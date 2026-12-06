[CmdletBinding()]
param(
    [string]$SchemaPath,
    [string]$ObsidianArchive
)
$ErrorActionPreference = 'Stop'
$project = $PSScriptRoot
$tests = Join-Path $project 'tests'
$root = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\self-test')).FullName
$run = [IO.Directory]::CreateDirectory((Join-Path $root ([guid]::NewGuid().ToString('N')))).FullName
$work = [IO.Directory]::CreateDirectory((Join-Path $run 'work')).FullName
$logs = [IO.Directory]::CreateDirectory((Join-Path $run 'logs')).FullName
$evidence = Join-Path $run 'evidence'
$package = Join-Path $work 'package'
$bin = Join-Path $work 'tests'
$report = Join-Path $run 'report.json'
$shell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$results = [Collections.Generic.List[object]]::new()

function Add-Result([string]$name, [string]$status, [string]$detail, $exitCode) {
    $results.Add([pscustomobject]@{ name = $name; status = $status; detail = $detail; exitCode = $exitCode })
    Write-Host "[$status] $name $detail"
}

function Invoke-Suite([string]$name, [string]$exe, [string[]]$cli, [switch]$PrivateClipboard) {
    $stdout = Join-Path $logs "$name.log"
    $stderr = Join-Path $logs "$name.stderr.log"
    # Arguments are switches, file paths and fixed test names. Quote each token for paths with spaces.
    $quoted = foreach ($arg in $cli) { '"' + $arg + '"' }
    try {
        $startInfo = [Diagnostics.ProcessStartInfo]::new($exe, ($quoted -join ' '))
        $startInfo.WorkingDirectory = $work
        $startInfo.UseShellExecute = $false
        $startInfo.CreateNoWindow = $true
        $startInfo.RedirectStandardOutput = $true
        $startInfo.RedirectStandardError = $true
        # Let each PowerShell edition locate its own built-in modules.
        $startInfo.EnvironmentVariables.Remove('PSModulePath')
        $p = [Diagnostics.Process]::Start($startInfo)
        try {
            $outText = $p.StandardOutput.ReadToEndAsync()
            $errText = $p.StandardError.ReadToEndAsync()
            $p.WaitForExit()
            [IO.File]::WriteAllText($stdout, $outText.GetAwaiter().GetResult())
            [IO.File]::WriteAllText($stderr, $errText.GetAwaiter().GetResult())
            $code = $p.ExitCode
        } finally { $p.Dispose() }
        $skips = @(Select-String -LiteralPath $stdout,$stderr -Pattern '^SKIP\b' | ForEach-Object { $_.Line })
        if ($PrivateClipboard -and $code -eq 77 -and $skips.Count) { Add-Result $name 'SKIP' ($skips -join ' ') $code }
        elseif ($code -ne 0) {
            $reason = @(Get-Content -LiteralPath $stderr -TotalCount 2) -join ' '
            if (!$reason) { $reason = "See logs\$name.log" }
            Add-Result $name 'FAIL' $reason $code
        } elseif ($skips.Count) { Add-Result $name 'PARTIAL' ($skips -join ' ') $code }
        else { Add-Result $name 'PASS' '' 0 }
    } catch { Add-Result $name 'FAIL' $_.Exception.Message $null }
}

function Invoke-ScriptSuite([string]$name, [string]$script, [string[]]$parameters, [string]$hostExe = $shell) {
    Invoke-Suite $name $hostExe (@('-NoLogo','-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',$script) + $parameters) -PrivateClipboard:($name -eq 'private-clipboard')
}

$start = [DateTime]::UtcNow
$assertions = $null
Write-Host "MoreMarkdown self-test report: $report"
try {
    Invoke-ScriptSuite 'build' (Join-Path $project 'Build.ps1') @('-OutputDirectory',$package)
    if ($results[0].status -eq 'PASS') {
        $extras = @()
        if ($SchemaPath) { $extras += @('-SchemaPath',[IO.Path]::GetFullPath($SchemaPath)) }
        Invoke-ScriptSuite 'round-trip' (Join-Path $project 'Test-RoundTrip.ps1') (@('-SelfTest','-PackagePath',$package,'-TestDirectory',$bin,'-EvidenceDirectory',$evidence) + $extras)
        $total = Select-String -LiteralPath (Join-Path $logs 'round-trip.log') -Pattern '^roundtrip_assertions=(\d+)$'
        if ($total) { $assertions = [int]$total.Matches[0].Groups[1].Value }
        $capture = Join-Path $tests 'fixtures\Unclaimed-Tuesdays.OneNote.xml'
        if (Test-Path -LiteralPath (Join-Path $bin 'MoreMarkdown.RoundTrip.exe')) {
            Invoke-Suite 'desktop-capture' (Join-Path $bin 'MoreMarkdown.RoundTrip.exe') @((Join-Path $tests 'Unclaimed-Tuesdays.md'),(Join-Path $evidence 'replay'),'--sampler',("--replay=" + $capture))
        } else { Add-Result 'desktop-capture' 'BLOCKED' 'The round-trip runner did not build.' $null }
        Invoke-ScriptSuite 'ribbon' (Join-Path $tests 'RibbonLoad.ps1') @()
        Invoke-ScriptSuite 'dispatch' (Join-Path $tests 'Dispatch.ps1') @('-PackagePath',$package)
        Invoke-ScriptSuite 'private-clipboard' (Join-Path $tests 'ClipboardDesktop.ps1') @('-PackageDirectory',$package)
        Invoke-ScriptSuite 'connection' (Join-Path $tests 'ConnectDiagnostics.ps1') @('-PackagePath',$package)
        Invoke-ScriptSuite 'installer-windows-powershell' (Join-Path $tests 'InstallerManifest.ps1') @('-PackagePath',$package)
        $modern = Get-Command pwsh.exe -ErrorAction SilentlyContinue
        if ($modern) { Invoke-ScriptSuite 'installer-pwsh' (Join-Path $tests 'InstallerManifest.ps1') @('-PackagePath',$package) $modern.Source }
        else { Add-Result 'installer-pwsh' 'SKIP' 'PowerShell 7 is unavailable.' $null }
        Invoke-ScriptSuite 'worker-reload' (Join-Path $tests 'WorkerUpdate.ps1') @('-PackagePath',$package)
        Invoke-ScriptSuite 'helper-exit' (Join-Path $tests 'WorkerHelperExit.ps1') @()

        $note = Join-Path $evidence 'Roundtrip.md'
        if (!$ObsidianArchive) {
            $ObsidianArchive = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'obsidian\obsidian-1.15.1.asar'
        } else { $ObsidianArchive = (Resolve-Path -LiteralPath $ObsidianArchive).ProviderPath }
        if (!(Test-Path -LiteralPath $ObsidianArchive -PathType Leaf)) {
            Add-Result 'obsidian' 'SKIP' 'The supported Obsidian engine archive is unavailable.' $null
        } elseif (!(Test-Path -LiteralPath $note -PathType Leaf)) {
            Add-Result 'obsidian' 'BLOCKED' 'The round-trip suite did not produce an exported note.' $null
        } else {
            $node = (Get-Command node.exe -ErrorAction Stop).Source
            Invoke-Suite 'obsidian' $node @((Join-Path $tests 'ObsidianEngines.cjs'),$ObsidianArchive,$note)
        }
    }
} catch { Add-Result 'runner' 'FAIL' $_.Exception.Message $null }
finally {
    $failed = @($results | Where-Object { $_.status -in 'FAIL','BLOCKED' }).Count
    [pscustomobject]@{
        startedUtc = $start.ToString('o')
        finishedUtc = [DateTime]::UtcNow.ToString('o')
        roundTripAssertions = $assertions
        suites = $results.ToArray()
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $report -Encoding UTF8
    if ((Split-Path -Parent $work) -eq $run -and (Split-Path -Leaf $work) -eq 'work' -and (Split-Path -Parent $run) -eq $root) {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
if ($failed) { throw "MoreMarkdown self-test failed. See $report" }
Write-Output "MoreMarkdown self-test finished. Report: $report"
