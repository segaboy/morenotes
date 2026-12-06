# Worker lifecycle helpers. Dot-source from Install.ps1 with the selected Office registry view.
function Test-ManagedWorkerPath([string]$location) {
    if (-not $location -or -not [IO.Path]::IsPathRooted($location)) { return $false }
    try { $full = [IO.Path]::GetFullPath($location) } catch { return $false }
    $parent = Split-Path -Parent $full
    return $full -eq $location -and (Split-Path -Leaf $full) -eq 'MoreMarkdown.Worker.exe' -and
        (Split-Path -Parent $parent) -eq $installRoot -and (Split-Path -Leaf $parent) -match '^[a-fA-F0-9]{64}$'
}

function Get-ModuleState($registry) {
    $entry = $registry.OpenSubKey($moduleKey)
    $startup = Read-RegistryValue $registry $runKey 'MoreNotes.MoreMarkdown'
    if ($startup -and ($startup -notmatch '^"([^"]+)"$' -or -not (Test-ManagedWorkerPath $Matches[1]))) {
        if ($entry) { $entry.Dispose() }
        return 'Foreign'
    }
    if ($null -eq $entry) { if ($startup) { return 'Foreign' }; return 'Absent' }
    try {
        $owner = $entry.GetValue('MoreMarkdownOwner')
        $worker = $entry.GetValue('Executable')
        if ($owner -ne '{A94B2DB8-A833-4050-9EFB-FF336A6FE8BC}' -or -not (Test-ManagedWorkerPath $worker)) { return 'Foreign' }
        return 'Owned'
    } finally { $entry.Dispose() }
}

function Get-WorkerConnector($registry) {
    if ((Get-ModuleState $registry) -ne 'Owned') { throw 'MoreMarkdown has no owned worker registration.' }
    $worker = Read-RegistryValue $registry $moduleKey 'Executable'
    $directory = Split-Path -Parent $worker
    $manifest = Join-Path $directory 'manifest.json'
    if ((Get-FileHash -LiteralPath $manifest -Algorithm SHA256).Hash -ne (Split-Path -Leaf $directory)) {
        throw 'The registered MoreMarkdown worker manifest has changed.'
    }
    [void](Get-Payload $directory)
    $helper = Join-Path $directory 'MoreMarkdown.Connect.exe'
    if (-not [IO.File]::Exists($worker) -or -not [IO.File]::Exists($helper)) { throw 'The registered worker or its connection helper is missing.' }
    return $helper
}

function Test-WorkerRunning {
    $name = 'Local\MoreNotes.MoreMarkdown.Running'
    try {
        if ('System.Threading.MutexAcl' -as [type]) {
            $signal = [System.Threading.MutexAcl]::OpenExisting($name, [Security.AccessControl.MutexRights]::Synchronize)
        } else {
            $signal = [Threading.Mutex]::OpenExisting($name, [Security.AccessControl.MutexRights]::Synchronize)
        }
    } catch [Threading.WaitHandleCannotBeOpenedException] { return $false }
    $signal.Dispose()
    return $true
}

function Remove-WorkerStartup($registry) {
    $startup = Read-RegistryValue $registry $runKey 'MoreNotes.MoreMarkdown'
    if ($null -eq $startup) { return }
    if ((Get-ModuleState $registry) -ne 'Owned') { throw 'Preserved an unrecognized MoreMarkdown startup registration.' }
    $key = $registry.OpenSubKey($runKey, $true)
    try { $key.DeleteValue('MoreNotes.MoreMarkdown', $false) } finally { $key.Dispose() }
}

function Set-WorkerRegistration($registry, [string]$destination, [Nullable[bool]]$enableStartup = $null) {
    $state = Get-ModuleState $registry
    if ($state -eq 'Foreign') { throw 'The MoreMarkdown module or startup registration belongs to an unrecognized installation.' }
    $worker = Join-Path $destination 'MoreMarkdown.Worker.exe'
    if (-not (Test-ManagedWorkerPath $worker) -or -not [IO.File]::Exists($worker)) { throw 'The staged worker is missing or outside the MoreMarkdown installation.' }
    if ($null -eq $enableStartup) {
        $enableStartup = $state -eq 'Absent' -or $null -ne (Read-RegistryValue $registry $runKey 'MoreNotes.MoreMarkdown')
    }
    Set-RegistryValues $registry $moduleKey @{
        MoreMarkdownOwner = '{A94B2DB8-A833-4050-9EFB-FF336A6FE8BC}'; Version = '0.3.0'; Executable = $worker
    }
    if ($enableStartup) {
        Set-RegistryValues $registry $runKey @{ 'MoreNotes.MoreMarkdown' = '"' + $worker + '"' }
    } else { Remove-WorkerStartup $registry }
}

function Remove-WorkerRegistration($registry) {
    $state = Get-ModuleState $registry
    if ($state -eq 'Absent') { return }
    if ($state -ne 'Owned') { throw 'Preserved an unrecognized MoreMarkdown module registration.' }
    Remove-WorkerStartup $registry
    $registry.DeleteSubKeyTree($moduleKey, $false)
}

function Invoke-WorkerHelper([string]$connector, [string[]]$arguments) {
    # Only the connector belongs to setup. The worker can outlive the installer.
    # These arguments are switches, ProgIDs and a fully qualified DLL filename.
    $quoted = foreach ($argument in $arguments) {
        if ($argument.Contains('"') -or $argument.EndsWith('\')) { throw 'Invalid MoreMarkdown helper argument.' }
        '"' + $argument + '"'
    }
    $launch = [Diagnostics.ProcessStartInfo]::new($connector, ($quoted -join ' '))
    $launch.UseShellExecute = $false
    $launch.WorkingDirectory = Split-Path -Parent $connector
    $process = [Diagnostics.Process]::Start($launch)
    try {
        $process.WaitForExit()
        return [int]$process.ExitCode
    } finally { $process.Dispose() }
}

function Connect-Bridge($registry, [string]$connector, [string]$bridgePath) {
    $owned = @($retired | Where-Object {
        (Get-RegistrationState $registry $_.Id $_.ClassId $_.Label) -eq 'Owned'
    })
    $arguments = @('--connect', $bridgePath)
    if ($owned.Count -gt 0) {
        $arguments = @('--connect-and-retire', $bridgePath) + @($owned | ForEach-Object { $_.Id })
    }
    $result = Invoke-WorkerHelper $connector $arguments
    if ($result -eq 2) {
        # With Office closed there is no active legacy control to disconnect. Keep its
        # registration for the verified migration and prevent it loading on next startup.
        foreach ($identity in $owned) {
            if ((Get-RegistrationState $registry $identity.Id $identity.ClassId $identity.Label) -ne 'Owned') { continue }
            $office = "Software\Microsoft\Office\OneNote\AddIns\$($identity.Id)"
            if ($null -ne (Read-RegistryValue $registry $office 'LoadBehavior')) {
                Set-RegistryValues $registry $office @{ LoadBehavior = 0 }
            }
        }
        Write-Host 'Open OneNote, then run the packaged Install.ps1 -Mode Connect to confirm the MoreMarkdown ribbon.'
        return
    }
    if ($result -eq 8) { throw 'OneNote has not confirmed the new MoreMarkdown ribbon. Existing add-in registrations were retained. Review the stage lines above.' }
    if ($result -ne 0) { throw "MoreMarkdown bridge connection returned $result. Existing registrations were retained. Review the stage lines above." }
    foreach ($identity in $owned) { Remove-Registration $registry $identity.Id $identity.ClassId $identity.Label }
}
