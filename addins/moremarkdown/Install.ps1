[CmdletBinding()]
param(
    [ValidateSet('Install', 'Uninstall', 'Status', 'Connect', 'Reload', 'Disable')][string]$Mode = 'Install',
    [ValidateSet('Auto', 'x64', 'x86')][string]$Platform = 'Auto',
    [string]$PackageDirectory
)
$ErrorActionPreference = 'Stop'

$progId = 'MoreNotes.MoreMarkdown.Bridge'
$classId = '{A94B2DB8-A833-4050-9EFB-FF336A6FE8BC}'
$className = 'MoreMarkdown.Bridge.NativeBridge'
$label = 'MoreMarkdown'
$retired = @(
    [pscustomobject]@{ Id = 'MoreNotes.MoreMarkdown.2'; ClassId = '{6BD4AE32-0883-4DE4-9D73-A74656A05179}'; Label = 'MoreMarkdown 0.2' }
    [pscustomobject]@{ Id = 'MoreNotes.MoreMarkdown'; ClassId = '{07D17A25-40F7-40B8-AF63-22C5F1AEB7BD}'; Label = 'MoreMarkdown' }
)
$legacyProgId = $retired[1].Id
$legacyClassId = $retired[1].ClassId
$progKey = "Software\Classes\$progId"
$classKey = "Software\Classes\CLSID\$classId"
$appKey = "Software\Classes\AppID\$classId"
$officeKey = "Software\Microsoft\Office\OneNote\AddIns\$progId"
$moduleKey = 'Software\MoreNotes\Modules\MoreMarkdown'
$runKey = 'Software\Microsoft\Windows\CurrentVersion\Run'
$installBase = [IO.Path]::GetFullPath((Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MoreNotes\MoreMarkdown'))
$installRoot = Join-Path $installBase 'versions'
$payloadName = '^(?:renderer/)?[a-zA-Z0-9_-][a-zA-Z0-9_.-]*$'

function Get-OfficePlatform {
    if (-not [Environment]::Is64BitOperatingSystem) { return 'x86' }
    foreach ($registryView in @('Registry64', 'Registry32')) {
        $machine = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $registryView)
        try {
            $cfg = $machine.OpenSubKey('Software\Microsoft\Office\ClickToRun\Configuration')
            if ($cfg) {
                try { $value = $cfg.GetValue('Platform') } finally { $cfg.Dispose() }
                if ($value -in @('x64', 'x86')) { return $value }
            }
            $app = $machine.OpenSubKey('Software\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE')
            if ($app) {
                try { $path = [string]$app.GetValue('') } finally { $app.Dispose() }
                if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) {
                    $reader = [IO.BinaryReader]::new([IO.File]::OpenRead($path))
                    try {
                        $reader.BaseStream.Position = 0x3c
                        $peOffset = $reader.ReadInt32()
                        $reader.BaseStream.Position = $peOffset + 4
                        switch ($reader.ReadUInt16()) {
                            0x8664 { return 'x64' }
                            0x014c { return 'x86' }
                        }
                    } finally { $reader.Dispose() }
                }
            }
        } finally { $machine.Dispose() }
    }
    throw 'Could not identify OneNote desktop bitness. Specify -Platform x86 or -Platform x64 to match Office.'
}

function Set-RegistryValues($registry, [string]$path, [hashtable]$values) {
    $key = $registry.CreateSubKey($path)
    try {
        foreach ($name in $values.Keys) { $key.SetValue($name, $values[$name]) }
    } finally { $key.Dispose() }
}

function Read-RegistryValue($registry, [string]$path, [string]$name) {
    $key = $registry.OpenSubKey($path)
    if ($key) {
        try { $key.GetValue($name) } finally { $key.Dispose() }
    }
}

function Get-RegistrationState($registry, [string]$id, [string]$clsid, [string]$label) {
    if ($id -eq $progId -and $clsid -eq $classId) {
        $expectedClass = $className
        $expectedDll = 'MoreMarkdown.Bridge.dll'
    } elseif ($retired | Where-Object { $_.Id -eq $id -and $_.ClassId -eq $clsid }) {
        $expectedClass = 'MoreMarkdown.NativeAddin'
        $expectedDll = 'MoreMarkdown.dll'
    } else { return 'Foreign' }
    $cls = "Software\Classes\CLSID\$clsid"
    $prog = "Software\Classes\$id"
    $app = "Software\Classes\AppID\$clsid"
    $office = "Software\Microsoft\Office\OneNote\AddIns\$id"
    $existing = $false
    $allMarked = $true
    foreach ($path in @($office, $cls, $prog, $app)) {
        $key = $registry.OpenSubKey($path)
        if ($key) {
            $existing = $true
            try { $marker = $key.GetValue('MoreMarkdownOwner') } finally { $key.Dispose() }
            if ($marker -and $marker -ne $clsid) { return 'Foreign' }
            if ($marker -ne $clsid) { $allMarked = $false }
        }
    }
    $forward = Read-RegistryValue $registry "$prog\CLSID" ''
    $reverse = Read-RegistryValue $registry "$cls\ProgID" ''
    $server = "$cls\InprocServer32"
    $codeBase = Read-RegistryValue $registry $server 'CodeBase'
    if (-not $existing -and -not $forward -and -not $reverse -and -not $codeBase) { return 'Absent' }
    $localServer = $registry.OpenSubKey("$cls\LocalServer32")
    if ($localServer) { $localServer.Dispose(); return 'Foreign' }
    $checks = @(
        @($forward, $clsid), @($reverse, $id),
        @((Read-RegistryValue $registry $cls 'AppID'), $clsid),
        @((Read-RegistryValue $registry $cls ''), $expectedClass),
        @((Read-RegistryValue $registry $office 'FriendlyName'), $label),
        @((Read-RegistryValue $registry $server 'Class'), $expectedClass),
        @((Read-RegistryValue $registry $server ''), 'mscoree.dll'),
        @((Read-RegistryValue $registry $app 'DllSurrogate'), '')
    )
    foreach ($check in $checks) {
        if ($null -ne $check[0] -and $check[0] -ne $check[1]) { return 'Foreign' }
    }
    if ($codeBase) {
        $uri = $null
        if (-not [Uri]::TryCreate($codeBase, [UriKind]::Absolute, [ref]$uri) -or -not $uri.IsFile -or $uri.IsUnc) { return 'Foreign' }
        $folder = Split-Path -Parent $uri.LocalPath
        if ((Split-Path -Leaf $uri.LocalPath) -ne $expectedDll -or
            (Split-Path -Leaf $folder) -notmatch '^[a-fA-F0-9]{64}$' -or (Split-Path -Parent $folder) -ne $installRoot) { return 'Foreign' }
    }
    if (($allMarked -and $existing) -or ($forward -eq $clsid -and $reverse -eq $id -and $codeBase -and
        (Read-RegistryValue $registry $server 'Class') -eq $expectedClass)) { return 'Owned' }
    return 'Foreign'
}

function Remove-Registration($registry, [string]$id, [string]$clsid, [string]$label) {
    $state = Get-RegistrationState $registry $id $clsid $label
    if ($state -eq 'Foreign') { Write-Warning "Preserved $id because its registration does not match MoreMarkdown."; return }
    if ($state -eq 'Absent') { return }
    $keys = @("Software\Microsoft\Office\OneNote\AddIns\$id", "Software\Classes\$id", "Software\Classes\CLSID\$clsid", "Software\Classes\AppID\$clsid")
    # Stamping a fully verified legacy registration lets a retry identify each remaining
    # owned key if removing it stops partway through. Only OneNote's own registry view is used.
    foreach ($path in $keys) {
        $key = $registry.OpenSubKey($path)
        if ($key) { $key.Dispose(); Set-RegistryValues $registry $path @{ MoreMarkdownOwner = $clsid } }
    }
    foreach ($path in $keys) { $registry.DeleteSubKeyTree($path, $false) }
}

function Disable-Startup($registry) {
    $bridgeIdentity = [pscustomobject]@{ Id = $progId; ClassId = $classId; Label = $label }
    foreach ($identity in @($bridgeIdentity) + $retired) {
        $state = Get-RegistrationState $registry $identity.Id $identity.ClassId $identity.Label
        if ($state -eq 'Foreign') { Write-Warning "Preserved unrecognized registration $($identity.Id)." }
        $key = "Software\Microsoft\Office\OneNote\AddIns\$($identity.Id)"
        if ($state -eq 'Owned' -and $null -ne (Read-RegistryValue $registry $key 'LoadBehavior')) {
            Set-RegistryValues $registry $key @{ LoadBehavior = 0 }
        }
    }
    $moduleState = Get-ModuleState $registry
    if ($moduleState -eq 'Owned') {
        Remove-WorkerStartup $registry
        $connector = Get-WorkerConnector $registry
        $exitCode = Invoke-WorkerHelper $connector @('--stop-worker')
        if ($exitCode -ne 0) { throw "MoreMarkdown startup is disabled. Stopping its worker returned exit code $exitCode." }
    } elseif ($moduleState -eq 'Foreign') {
        Write-Warning 'Preserved the unrecognized MoreMarkdown worker registration.'
    }
    Write-Output 'Disabled owned MoreMarkdown startup entries. Reopening OneNote unloads any ribbon already in this session.'
}

. (Join-Path $PSScriptRoot 'WorkerInstall.ps1')

function Get-Payload([string]$directory) {
    $manifest = Join-Path $directory 'manifest.json'
    # Windows PowerShell 5.1 emits the JSON array as one pipeline object.
    $entries = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $manifest -Raw)
    $seen = @{}
    foreach ($entry in $entries) {
        $name = [string]$entry.name
        if ($name -notmatch $payloadName -or $seen.ContainsKey($name) -or
            $entry.sha256 -notmatch '^[a-fA-F0-9]{64}$' -or $name -eq 'manifest.json') {
            throw 'Invalid or duplicate file in MoreMarkdown package manifest.'
        }
        $seen[$name] = $true
        if ((Get-FileHash -LiteralPath (Join-Path $directory $name) -Algorithm SHA256).Hash -ne $entry.sha256) {
            throw "MoreMarkdown package file differs from the manifest: $name"
        }
    }
    foreach ($required in @('MoreMarkdown.dll', 'MoreMarkdown.Bridge.dll', 'MoreMarkdown.Worker.exe', 'MoreMarkdown.Connect.exe',
                            'Install.ps1', 'WorkerInstall.ps1', 'renderer/render.cjs', 'renderer/pele.js',
                            'renderer/resvg.cjs', 'renderer/resvg.wasm')) {
        if (-not $seen.ContainsKey($required)) { throw "Missing MoreMarkdown package file: $required" }
    }
    return $entries
}

function Install-Package($registry, [string]$source) {
    $source = (Resolve-Path -LiteralPath $source).ProviderPath
    $entries = @(Get-Payload $source)
    if ((Get-RegistrationState $registry $progId $classId $label) -eq 'Foreign') {
        throw "The target registration for $progId belongs to an unrecognized COM class. Nothing was registered."
    }
    $moduleState = Get-ModuleState $registry
    if ($moduleState -eq 'Foreign') { throw 'The MoreMarkdown module registration belongs to an unrecognized application.' }
    $engine = [Reflection.AssemblyName]::GetAssemblyName((Join-Path $source 'MoreMarkdown.dll'))
    $worker = [Reflection.AssemblyName]::GetAssemblyName((Join-Path $source 'MoreMarkdown.Worker.exe'))
    $packageDll = Join-Path $source 'MoreMarkdown.Bridge.dll'
    $assembly = [Reflection.AssemblyName]::GetAssemblyName($packageDll)
    if ($engine.Name -cne 'MoreMarkdown' -or $engine.Version -ne [Version]'0.3.0.0' -or
        $worker.Name -cne 'MoreMarkdown.Worker' -or $assembly.Name -cne 'MoreMarkdown.Bridge' -or $assembly.Version -ne [Version]'1.0.0.0') {
        throw 'The package does not contain the expected MoreMarkdown 0.3 engine, worker, and ribbon bridge.'
    }
    # PowerShell 7 does not probe the .NET Framework GAC. Load Office's installed
    # interfaces so we can examine the type metadata without activating COM.
    $gac = Join-Path $env:WINDIR 'assembly'
    foreach ($reference in @('GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll', 'GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll')) {
        [void][Reflection.Assembly]::LoadFrom((Join-Path $gac $reference))
    }
    $type = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($packageDll)).GetType($className, $true)
    $attrs = $type.CustomAttributes
    $guid = @($attrs | Where-Object { $_.AttributeType -eq [Runtime.InteropServices.GuidAttribute] })
    $program = @($attrs | Where-Object { $_.AttributeType -eq [Runtime.InteropServices.ProgIdAttribute] })
    if ($guid.Count -ne 1 -or $program.Count -ne 1 -or [guid]$guid[0].ConstructorArguments[0].Value -ne [guid]$classId -or
        $program[0].ConstructorArguments[0].Value -cne $progId) { throw 'The packaged MoreMarkdown COM identity does not match this installer.' }
    $manifest = Join-Path $source 'manifest.json'
    $buildId = (Get-FileHash -LiteralPath $manifest -Algorithm SHA256).Hash
    $destination = Join-Path $installRoot $buildId
    if (-not [IO.Directory]::Exists($destination)) {
        [void][IO.Directory]::CreateDirectory($installRoot)
        $stage = [IO.Directory]::CreateDirectory((Join-Path $installRoot ([Guid]::NewGuid().ToString('N')))).FullName
        try {
            foreach ($entry in $entries) {
                $target = Join-Path $stage $entry.name
                [void][IO.Directory]::CreateDirectory((Split-Path -Parent $target))
                Copy-Item -LiteralPath (Join-Path $source $entry.name) -Destination $target
            }
            Copy-Item -LiteralPath $manifest -Destination $stage
            [void](Get-Payload $stage)
            if ((Split-Path -Parent $stage) -ne $installRoot -or (Split-Path -Parent $destination) -ne $installRoot) {
                throw 'Invalid installation staging directory.'
            }
            [IO.Directory]::Move($stage, $destination)
        } finally {
            if ([IO.Directory]::Exists($stage) -and (Split-Path -Parent $stage) -eq $installRoot -and
                (Split-Path -Leaf $stage) -match '^[0-9a-f]{32}$') {
                Remove-Item -LiteralPath $stage -Recurse -Force
            }
        }
    } else {
        if ((Get-FileHash -LiteralPath (Join-Path $destination 'manifest.json') -Algorithm SHA256).Hash -ne $buildId) {
            throw 'The installed package manifest has changed.'
        }
        [void](Get-Payload $destination)
    }
    $dll = Join-Path $destination 'MoreMarkdown.Bridge.dll'
    $previousCodeBase = Read-RegistryValue $registry "$classKey\InprocServer32" 'CodeBase'
    if ($previousCodeBase) {
        $previousBridge = ([Uri]::new($previousCodeBase)).LocalPath
        if ([IO.File]::Exists($previousBridge) -and (Get-FileHash -LiteralPath $previousBridge).Hash -eq (Get-FileHash -LiteralPath $dll).Hash) {
            $dll = $previousBridge
        }
    }
    # A staged worker starts independently of Office. Publish its launcher only
    # after readiness so a failed update keeps the previous tray target usable.
    $connector = Join-Path $destination 'MoreMarkdown.Connect.exe'
    $wasRunning = Test-WorkerRunning
    $loadBehavior = Read-RegistryValue $registry $officeKey 'LoadBehavior'
    $wasDisabled = $moduleState -eq 'Owned' -and $null -ne $loadBehavior -and $loadBehavior -eq 0
    if ($moduleState -eq 'Absent' -or $wasRunning -or $wasDisabled) {
        if ((Invoke-WorkerHelper $connector @('--apply-worker')) -ne 0) {
            if ($moduleState -eq 'Owned' -and $wasRunning -and -not (Test-WorkerRunning)) {
                $oldConnector = Get-WorkerConnector $registry
                [void](Invoke-WorkerHelper $oldConnector @('--apply-worker'))
            }
            throw 'The new MoreMarkdown worker did not confirm startup. See the worker status above.'
        }
    } else { Write-Host 'MoreMarkdown was stopped. Its updated worker is ready for Start MoreMarkdown.' }
    if ($wasDisabled) { Set-WorkerRegistration $registry $destination $true }
    else { Set-WorkerRegistration $registry $destination }
    Set-RegistryValues $registry $appKey @{ DllSurrogate = ''; MoreMarkdownOwner = $classId }
    Set-RegistryValues $registry $classKey @{ '' = $className; AppID = $classId; MoreMarkdownOwner = $classId }
    Set-RegistryValues $registry "$classKey\ProgID" @{ '' = $progId }
    Set-RegistryValues $registry "$classKey\InprocServer32" @{
        '' = 'mscoree.dll'; ThreadingModel = 'Apartment'; Class = $className
        Assembly = $assembly.FullName; RuntimeVersion = 'v4.0.30319'; CodeBase = ([Uri]::new($dll)).AbsoluteUri
    }
    Set-RegistryValues $registry $progKey @{ MoreMarkdownOwner = $classId }
    Set-RegistryValues $registry "$progKey\CLSID" @{ '' = $classId }
    Set-RegistryValues $registry $officeKey @{
        FriendlyName = $label; Description = 'Paste, copy and export Markdown in OneNote.'; MoreMarkdownOwner = $classId
        LoadBehavior = 3; CommandLineSafe = 0
    }
    Write-Output "Installed MoreMarkdown 0.3.0 for $Platform OneNote."
    Connect-Bridge $registry $connector $dll
}

function Get-InstalledConnector($registry, [string]$expectedPackage) {
    $connector = Get-WorkerConnector $registry
    $buildId = Split-Path -Leaf (Split-Path -Parent $connector)
    if ($expectedPackage) {
        $requestedManifest = Join-Path $expectedPackage 'manifest.json'
        if ((Get-FileHash -LiteralPath $requestedManifest).Hash -ne $buildId) {
            throw "The registered MoreMarkdown build differs from the package at '$expectedPackage'. Run this installer with -Mode Install."
        }
    }
    return $connector
}

function Remove-Package($registry) {
    if ((Get-RegistrationState $registry $progId $classId $label) -eq 'Foreign') {
        throw 'The current COM registration belongs to an unrecognized class. Uninstall left it and its files in place.'
    }
    $moduleState = Get-ModuleState $registry
    if ($moduleState -eq 'Foreign') { throw 'The worker module registration belongs to an unrecognized product. Uninstall made no changes.' }

    $protectedVersions = @{}
    $prefix = $installRoot.TrimEnd('\') + '\'
    foreach ($old in $retired) {
        if ((Get-RegistrationState $registry $old.Id $old.ClassId $old.Label) -ne 'Foreign') { continue }
        # A foreign ProgID can point at a different CLSID. Preserve both its
        # effective CodeBase and any files still referenced by the old CLSID.
        $classes = @($old.ClassId)
        $forward = Read-RegistryValue $registry "Software\Classes\$($old.Id)\CLSID" ''
        $parsed = [Guid]::Empty
        if ([Guid]::TryParse([string]$forward, [ref]$parsed) -and $parsed.ToString('B') -ne $old.ClassId) {
            $classes += $parsed.ToString('B')
        }
        foreach ($id in $classes) {
            $location = Read-RegistryValue $registry "Software\Classes\CLSID\$id\InprocServer32" 'CodeBase'
            $uri = $null
            if ($location -and [Uri]::TryCreate($location, [UriKind]::Absolute, [ref]$uri) -and $uri.IsFile -and
                $uri.LocalPath.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
                $version = $uri.LocalPath.Substring($prefix.Length).Split('\')[0]
                $protectedVersions[$version] = $true
            }
        }
    }
    if ($moduleState -eq 'Owned' -and (Test-WorkerRunning)) {
        $stop = Get-WorkerConnector $registry
        $result = Invoke-WorkerHelper $stop @('--stop-worker')
        if ($result -ne 0) { throw "Could not stop the installed MoreMarkdown worker (exit $result). Uninstall made no registration changes." }
    }
    if ($moduleState -eq 'Owned') { Remove-WorkerRegistration $registry }
    Remove-Registration $registry $progId $classId $label
    foreach ($old in $retired) { Remove-Registration $registry $old.Id $old.ClassId $old.Label }

    if ((Split-Path -Parent $installRoot) -ne $installBase -or -not [IO.Directory]::Exists($installRoot)) { return }
    if ((Get-Item -LiteralPath $installRoot).Attributes -band [IO.FileAttributes]::ReparsePoint) { return }
    # Remove only files listed in each immutable installed package. Leave
    # unrelated files untouched and allow cleanup to be retried after exit.
    foreach ($dir in Get-ChildItem -LiteralPath $installRoot -Directory) {
        if ($dir.Name -notmatch '^[0-9a-f]{64}$' -or ($dir.Attributes -band [IO.FileAttributes]::ReparsePoint)) { continue }
        if ($protectedVersions.ContainsKey($dir.Name)) { continue }
        $manifest = Join-Path $dir.FullName 'manifest.json'
        $renderer = Join-Path $dir.FullName 'renderer'
        try {
            if ([IO.Directory]::Exists($renderer) -and ((Get-Item -LiteralPath $renderer).Attributes -band [IO.FileAttributes]::ReparsePoint)) { continue }
            if (-not (Test-Path -LiteralPath $manifest -PathType Leaf) -or
                (Get-FileHash -LiteralPath $manifest -Algorithm SHA256).Hash -ne $dir.Name) { continue }
            $entries = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $manifest -Raw)
            foreach ($entry in $entries) {
                if ($entry.name -eq 'manifest.json' -or $entry.name -notmatch $payloadName) { throw 'Invalid installed file name.' }
            }
            # A mapped bridge can outlive its registration. Try removing the
            # binaries first, preserving the manifest until cleanup succeeds.
            foreach ($entry in ($entries | Sort-Object { if ($_.name -match '\.(dll|exe)$') { 0 } else { 1 } })) {
                $file = Join-Path $dir.FullName $entry.name
                if ([IO.File]::Exists($file)) { Remove-Item -LiteralPath $file -Force -ErrorAction Stop }
            }
            if ([IO.Directory]::Exists($renderer) -and -not @(Get-ChildItem -LiteralPath $renderer -Force).Count) {
                [IO.Directory]::Delete($renderer)
            }
            Remove-Item -LiteralPath $manifest -Force -ErrorAction Stop
            if (-not @(Get-ChildItem -LiteralPath $dir.FullName -Force).Count) { [IO.Directory]::Delete($dir.FullName) }
        } catch [IO.IOException], [UnauthorizedAccessException] {
            Write-Warning "MoreMarkdown registration was removed. Run Uninstall again after OneNote closes to clean up '$($dir.FullName)'."
        }
    }
}

# A dot-source with no options imports the functions without changing the user's setup.
if ($MyInvocation.InvocationName -eq '.' -and $PSBoundParameters.Count -eq 0) { return }
if ($Platform -eq 'Auto') { $Platform = Get-OfficePlatform }
$view = if ($Platform -eq 'x64') { 'Registry64' } else { 'Registry32' }
$registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
$gate = [Threading.Mutex]::new($false, 'Local\MoreNotes.MoreMarkdown.Setup')
$connector = $null
try {
    try { $locked = $gate.WaitOne(15000) } catch [Threading.AbandonedMutexException] { $locked = $true }
    if (-not $locked) { throw 'Another MoreMarkdown setup is running.' }
    switch ($Mode) {
        Status {
            $codeBase = Read-RegistryValue $registry "$classKey\InprocServer32" 'CodeBase'
            [pscustomobject]@{
                Platform = $Platform
                Registered = ((Read-RegistryValue $registry "$progKey\CLSID" '') -eq $classId -and
                    $null -ne (Read-RegistryValue $registry $officeKey 'LoadBehavior') -and [bool]$codeBase -and
                    [IO.File]::Exists(([Uri]::new($codeBase)).LocalPath))
                LoadBehavior = Read-RegistryValue $registry $officeKey 'LoadBehavior'
                Assembly = $codeBase
            }
        }
        Uninstall {
            Remove-Package $registry
            Write-Output 'Removed the MoreMarkdown worker and owned startup registrations.'
        }
        Disable { Disable-Startup $registry }
        Connect {
            if (-not $PackageDirectory) {
                if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'manifest.json')) {
                    $PackageDirectory = $PSScriptRoot
                } elseif (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'artifacts\package\manifest.json')) {
                    $PackageDirectory = Join-Path $PSScriptRoot 'artifacts\package'
                }
            }
            $connector = Get-InstalledConnector $registry $PackageDirectory
            if ((Get-RegistrationState $registry $progId $classId $label) -ne 'Owned') {
                throw 'Install MoreMarkdown to register its ribbon bridge.'
            }
            $registered = Read-RegistryValue $registry "$classKey\InprocServer32" 'CodeBase'
            Connect-Bridge $registry $connector ([Uri]::new($registered)).LocalPath
        }
        Reload {
            $connector = Get-InstalledConnector $registry $PackageDirectory
            if ((Invoke-WorkerHelper $connector @('--reload-worker')) -ne 0) {
                throw 'The MoreMarkdown worker did not confirm the reload. See the worker status above.'
            }
        }
        Install {
            if (-not $PackageDirectory) {
                if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'manifest.json')) { $PackageDirectory = $PSScriptRoot }
                else {
                    & (Join-Path $PSScriptRoot 'Build.ps1') | Out-Host
                    $PackageDirectory = Join-Path $PSScriptRoot 'artifacts\package'
                }
            }
            Install-Package $registry $PackageDirectory
        }
    }
} finally {
    if ($locked) { $gate.ReleaseMutex() }
    $gate.Dispose()
    $registry.Dispose()
}

