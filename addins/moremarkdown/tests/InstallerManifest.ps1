[CmdletBinding()]
param([string]$PackagePath)
$ErrorActionPreference = 'Stop'

# Run this file once in each shell (powershell.exe and pwsh.exe).
# All calls that install or remove a package use these in-memory keys.
class TestRegistryKey {
    [hashtable]$Values = @{}
    [void]SetValue([string]$name, [object]$value) { $this.Values[$name] = $value }
    [object]GetValue([string]$name) { return $this.Values[$name] }
    [void]DeleteValue([string]$name, [bool]$throwOnMissing) {
        if ($throwOnMissing -and -not $this.Values.ContainsKey($name)) { throw "Missing test value $name" }
        $this.Values.Remove($name)
    }
    [void]Dispose() {}
}

class TestRegistry {
    [hashtable]$Keys = @{}
    [Collections.Generic.List[string]]$Calls = [Collections.Generic.List[string]]::new()
    [TestRegistryKey]CreateSubKey([string]$path) {
        $this.Calls.Add("set $path")
        if (-not $this.Keys.ContainsKey($path)) { $this.Keys[$path] = [TestRegistryKey]::new() }
        return $this.Keys[$path]
    }
    [TestRegistryKey]OpenSubKey([string]$path) { return $this.Keys[$path] }
    [TestRegistryKey]OpenSubKey([string]$path, [bool]$writable) { return $this.Keys[$path] }
    [void]DeleteSubKeyTree([string]$path, [bool]$throwOnMissing) {
        $this.Calls.Add("remove $path")
        foreach ($key in @($this.Keys.Keys)) {
            if ($key -eq $path -or $key.StartsWith($path + '\', [StringComparison]::OrdinalIgnoreCase)) {
                $this.Keys.Remove($key)
            }
        }
    }
}

function Add-RetiredFixture($registryDouble, [string]$dll, [string]$id, [string]$clsid, [string]$label) {
    $cls = "Software\Classes\CLSID\$clsid"
    Set-RegistryValues $registryDouble "Software\Classes\$id\CLSID" @{ '' = $clsid }
    Set-RegistryValues $registryDouble $cls @{ '' = 'MoreMarkdown.NativeAddin'; AppID = $clsid }
    Set-RegistryValues $registryDouble "$cls\ProgID" @{ '' = $id }
    Set-RegistryValues $registryDouble "$cls\InprocServer32" @{
        '' = 'mscoree.dll'; Class = 'MoreMarkdown.NativeAddin'; CodeBase = ([Uri]::new($dll)).AbsoluteUri
    }
    Set-RegistryValues $registryDouble "Software\Classes\AppID\$clsid" @{ DllSurrogate = '' }
    Set-RegistryValues $registryDouble "Software\Microsoft\Office\OneNote\AddIns\$id" @{ FriendlyName = $label; LoadBehavior = 3 }
}
function Assert-Result([bool]$passed, [string]$message) {
    if (-not $passed) { throw $message }
}

function Test-Rejection([string]$package, $registryDouble, [string]$expectedError) {
    $failure = $null
    try { Install-Package $registryDouble $package | Out-Null } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like $expectedError) "Expected '$expectedError'. Actual error: '$failure'"
    Assert-Result ($registryDouble.Keys.Count -eq 0) 'Invalid input changed registration.'
    Assert-Result (-not [IO.Directory]::Exists($installRoot)) 'Invalid input deployed files.'
}

function Test-Installer([string]$entryPoint, [string]$inputPackage, [string]$sandbox) {
    . $entryPoint
    $life = @{ Running = $false; BridgeResult = 0; WorkerResult = 0; FailingConnector = ''; Calls = [Collections.ArrayList]::new() }
    function Test-WorkerRunning { return [bool]$life.Running }
    function Invoke-WorkerHelper([string]$connector, [string[]]$arguments) {
        [void]$life.Calls.Add([pscustomobject]@{ Connector = $connector; Arguments = $arguments; Mode = $arguments[0] })
        switch ($arguments[0]) {
            '--apply-worker' {
                if ($life.FailingConnector -eq $connector) { $life.Running = $false; return 1 }
                if ($life.WorkerResult -eq 0) { $life.Running = $true }; return $life.WorkerResult
            }
            '--reload-worker' { if ($life.WorkerResult -eq 0) { $life.Running = $true }; return $life.WorkerResult }
            '--stop-worker' { if ($life.WorkerResult -eq 0) { $life.Running = $false }; return $life.WorkerResult }
            '--worker-status' { return $(if ($life.Running) { 0 } else { 9 }) }
            '--connect' { return $life.BridgeResult }
            '--connect-and-retire' { return $life.BridgeResult }
            default { throw "Unexpected helper operation $($arguments[0])" }
        }
    }
    $Platform = 'x64'
    $legacyProgId = 'MoreNotes.MoreMarkdown'
    $legacyClassId = '{07D17A25-40F7-40B8-AF63-22C5F1AEB7BD}'
    $installBase = [IO.Directory]::CreateDirectory((Join-Path $sandbox 'profile\MoreNotes\MoreMarkdown')).FullName
    $installRoot = Join-Path $installBase 'versions'
    $registryDouble = [TestRegistry]::new()
    $originalManifest = (Get-Content -LiteralPath (Join-Path $inputPackage 'manifest.json') -Raw)
    $expected = ConvertFrom-Json -InputObject $originalManifest
    $actual = @(Get-Payload $inputPackage)
    Assert-Result ($actual.Count -eq $expected.Count -and $actual.Count -gt 1) 'Manifest rows were wrapped or dropped.'
    for ($index = 0; $index -lt $actual.Count; $index++) {
        Assert-Result ($actual[$index] -isnot [array] -and $actual[$index].name -ceq $expected[$index].name) 'Expected a single file per entry.'
    }

    $invalid = Join-Path $sandbox 'invalid-package'
    Copy-Item -LiteralPath $inputPackage -Destination $invalid -Recurse
    $badManifest = Join-Path $invalid 'manifest.json'
    foreach ($required in @('MoreMarkdown.Bridge.dll', 'MoreMarkdown.Worker.exe')) {
        $remaining = @($actual | Where-Object { $_.name -cne $required })
        Assert-Result ($remaining.Count -eq $actual.Count - 1) "Missing $required in the built payload."
        [IO.File]::WriteAllText($badManifest, (ConvertTo-Json -InputObject $remaining))
        Test-Rejection $invalid $registryDouble "*Missing*package*file*$required*"
    }
    $arrayText = $originalManifest.TrimEnd()
    $duplicate = ConvertTo-Json -Compress -InputObject @{ name = $actual[0].name; sha256 = $actual[0].sha256 }
    [IO.File]::WriteAllText($badManifest, ($arrayText.Substring(0, $arrayText.Length - 1) + ',' + $duplicate + ']'))
    Test-Rejection $invalid $registryDouble '*duplicate*'
    Copy-Item -LiteralPath (Join-Path $inputPackage 'manifest.json') -Destination $badManifest -Force
    [IO.File]::AppendAllText((Join-Path $invalid 'Install.ps1'), '# drift')
    Test-Rejection $invalid $registryDouble '*differs from the manifest*'

    $actualIdentity = $classId
    try {
        $classId = $legacyClassId
        Test-Rejection $inputPackage $registryDouble '*packaged MoreMarkdown COM identity does not match*'
    } finally { $classId = $actualIdentity }

    $tabsKey = 'Software\Microsoft\Office\OneNote\AddIns\MoreNotes.MoreTabs.PageMenu'
    $otherProduct = $registryDouble.CreateSubKey($tabsKey)
    $otherProduct.SetValue('LoadBehavior', 3)
    $tabsModule = 'Software\MoreNotes\Modules\MoreTabs'
    Set-RegistryValues $registryDouble $tabsModule @{ Version = '0.2.17'; Executable = 'fixture-MoreTabs.exe' }
    $runKey = 'Software\Microsoft\Windows\CurrentVersion\Run'
    Set-RegistryValues $registryDouble $runKey @{ MoreTabs = 'fixture-tabs-startup'; 'MoreNotes.Tray' = 'fixture-tray-startup' }
    Install-Package $registryDouble $inputPackage | Out-Null
    Assert-Result ($life.Running -and @($life.Calls | Where-Object { $_.Mode -eq '--apply-worker' }).Count -eq 1) 'First installation did not start the verified worker.'
    $codeBase = Read-RegistryValue $registryDouble "$classKey\InprocServer32" 'CodeBase'
    $assemblyPath = ([Uri]::new($codeBase)).LocalPath
    $buildId = (Get-FileHash -LiteralPath (Join-Path $inputPackage 'manifest.json') -Algorithm SHA256).Hash
    $installedDir = Join-Path $installRoot $buildId
    Assert-Result ([IO.File]::Exists($assemblyPath) -and
        (Get-FileHash -LiteralPath $assemblyPath).Hash -eq (Get-FileHash -LiteralPath (Join-Path $inputPackage 'MoreMarkdown.Bridge.dll')).Hash) 'Office did not receive the packaged bridge.'
    Assert-Result ((Get-InstalledConnector $registryDouble $inputPackage) -eq (Join-Path $installedDir 'MoreMarkdown.Connect.exe')) 'Connection helper does not match the requested build.'
    # The installer in this second package was changed by the drift test above.
    # Give it a valid manifest and ensure Connect cannot accept the older registration.
    $oldInstallerHash = (Get-FileHash -LiteralPath (Join-Path $inputPackage 'Install.ps1')).Hash
    $newInstallerHash = (Get-FileHash -LiteralPath (Join-Path $invalid 'Install.ps1')).Hash
    [IO.File]::WriteAllText($badManifest, $originalManifest.Replace($oldInstallerHash, $newInstallerHash))
    [void](Get-Payload $invalid)
    $failure = $null
    try { Get-InstalledConnector $registryDouble $invalid | Out-Null } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like '*registered MoreMarkdown build differs*') 'Connect accepted a different installed package.'
    Assert-Result ((Read-RegistryValue $registryDouble "$classKey\InprocServer32" 'CodeBase') -eq $codeBase) 'A connection check changed registration.'
    Assert-Result ((Read-RegistryValue $registryDouble "$progKey\CLSID" '') -eq $classId) 'Wrong COM class ID.'
    Assert-Result ($progId -ceq 'MoreNotes.MoreMarkdown.Bridge' -and $classId -eq '{A94B2DB8-A833-4050-9EFB-FF336A6FE8BC}') 'Wrong stable bridge identity.'
    Assert-Result ((Split-Path -Leaf $assemblyPath) -ceq 'MoreMarkdown.Bridge.dll') 'Office was pointed at the worker or engine.'
    Assert-Result ((Read-RegistryValue $registryDouble $officeKey 'LoadBehavior') -eq 3) 'OneNote startup registration missing.'
    Assert-Result ((Read-RegistryValue $registryDouble $appKey 'DllSurrogate') -ceq '') 'COM surrogate registration missing.'
    Assert-Result ((Read-RegistryValue $registryDouble $officeKey 'FriendlyName') -ceq 'MoreMarkdown') 'The bridge registered an unexpected name in OneNote.'
    $modulePath = 'Software\MoreNotes\Modules\MoreMarkdown'
    $workerPath = Read-RegistryValue $registryDouble $modulePath 'Executable'
    Assert-Result ($workerPath -and [IO.File]::Exists($workerPath) -and (Split-Path -Leaf $workerPath) -ceq 'MoreMarkdown.Worker.exe') 'The tray cannot launch the installed worker.'
    Assert-Result ((Split-Path -Parent $workerPath) -eq $installedDir) 'The tray was pointed outside the immutable installed build.'
    Assert-Result ((Read-RegistryValue $registryDouble $modulePath 'Version') -ceq '0.3.0') 'The tray cannot discover the installed module version.'
    Assert-Result ((Read-RegistryValue $registryDouble $runKey 'MoreNotes.MoreMarkdown') -like ('*' + $workerPath + '*')) 'The worker has no sign-in startup registration.'
    foreach ($item in $actual) {
        $filePath = Join-Path $installedDir $item.name
        Assert-Result ((Get-FileHash -LiteralPath $filePath -Algorithm SHA256).Hash -eq $item.sha256) "Invalid installed bytes for $($item.name)"
    }
    Disable-Startup $registryDouble | Out-Null
    Assert-Result ((Read-RegistryValue $registryDouble $officeKey 'LoadBehavior') -eq 0) 'MoreMarkdown startup remained enabled.'
    Assert-Result (-not $life.Running -and $null -eq (Read-RegistryValue $registryDouble $runKey 'MoreNotes.MoreMarkdown')) 'Disable left the worker active or scheduled at sign-in.'
    Assert-Result ((Read-RegistryValue $registryDouble $tabsKey 'LoadBehavior') -eq 3) 'Disabling MoreMarkdown changed MoreTabs.'
    Install-Package $registryDouble $inputPackage | Out-Null
    Assert-Result ((Read-RegistryValue $registryDouble $officeKey 'LoadBehavior') -eq 3) 'Reinstall did not re-enable MoreMarkdown.'
    Assert-Result ($life.Running -and [bool](Read-RegistryValue $registryDouble $runKey 'MoreNotes.MoreMarkdown')) 'Reinstall after Disable did not resume the worker and its sign-in registration.'
    Assert-Result (@(Get-ChildItem -LiteralPath $installRoot -Directory).Count -eq 1) 'Repeat install duplicated the package.'
    Assert-Result ((Read-RegistryValue $registryDouble "$classKey\InprocServer32" 'CodeBase') -eq $codeBase) 'Repeat install changed the COM target.'

    $life.Running = $false  # The user previously chose Exit MoreMarkdown.
    $life.Calls.Clear()
    Install-Package $registryDouble $invalid | Out-Null  # Valid second manifest, unchanged Office bridge.
    $replacementId = (Get-FileHash -LiteralPath $badManifest).Hash
    $replacementDir = Join-Path $installRoot $replacementId
    Assert-Result ((Read-RegistryValue $registryDouble $modulePath 'Executable') -eq (Join-Path $replacementDir 'MoreMarkdown.Worker.exe') -and
        (Get-InstalledConnector $registryDouble $invalid) -eq (Join-Path $replacementDir 'MoreMarkdown.Connect.exe')) 'Update did not select the replacement worker and its connector.'
    Assert-Result ((Read-RegistryValue $registryDouble "$classKey\InprocServer32" 'CodeBase') -eq $codeBase -and
        (Get-FileHash -LiteralPath (Join-Path $installedDir 'Install.ps1')).Hash -eq $oldInstallerHash) 'The update rewrote the loaded bridge or previous immutable build.'
    Assert-Result (-not $life.Running -and @($life.Calls | Where-Object { $_.Mode -in '--apply-worker', '--reload-worker' }).Count -eq 0) 'An update started a module the user had stopped.'
    $life.Running = $true
    $life.Calls.Clear()
    Install-Package $registryDouble $inputPackage | Out-Null
    $updates = @($life.Calls | Where-Object { $_.Mode -in '--apply-worker', '--reload-worker' })
    Assert-Result ($updates.Count -eq 1 -and $updates[0].Connector -eq (Join-Path $installedDir 'MoreMarkdown.Connect.exe')) 'Updating a running module used the wrong worker generation.'
    $life.FailingConnector = Join-Path $replacementDir 'MoreMarkdown.Connect.exe'
    $applyError = $null
    try { Install-Package $registryDouble $invalid | Out-Null } catch { $applyError = $_.Exception.Message }
    $life.FailingConnector = ''
    Assert-Result ($applyError -and $life.Running -and
        (Read-RegistryValue $registryDouble $modulePath 'Executable') -eq $workerPath) 'A failed replacement displaced the previous usable worker.'

    $legacyOffice = "Software\Microsoft\Office\OneNote\AddIns\$legacyProgId"
    $legacyClass = "Software\Classes\CLSID\$legacyClassId"
    $legacyApp = "Software\Classes\AppID\$legacyClassId"
    $legacyProg = "Software\Classes\$legacyProgId"
    $legacyBinary = Join-Path $installRoot (('A' * 64) + '\MoreMarkdown.dll')
    $v2Prog = 'MoreNotes.MoreMarkdown.2'
    $v2Class = '{6BD4AE32-0883-4DE4-9D73-A74656A05179}'
    $v2Office = "Software\Microsoft\Office\OneNote\AddIns\$v2Prog"
    $legacyOnly = [TestRegistry]::new()
    Add-RetiredFixture $legacyOnly $legacyBinary $legacyProgId $legacyClassId 'MoreMarkdown'
    Add-RetiredFixture $legacyOnly $legacyBinary $v2Prog $v2Class 'MoreMarkdown 0.2'
    $life.BridgeResult = 8  # OneNote has not confirmed the replacement.
    $bridgeError = $null
    try { Install-Package $legacyOnly $inputPackage | Out-Null } catch { $bridgeError = $_.Exception.Message }
    Assert-Result ($bridgeError -like '*not confirmed*' -and (Read-RegistryValue $legacyOnly "$legacyClass\ProgID" '') -ceq $legacyProgId -and
        (Read-RegistryValue $legacyOnly "Software\Classes\CLSID\$v2Class\ProgID" '') -ceq $v2Prog) 'An unconfirmed bridge removed a retired registration.'
    $life.BridgeResult = 2  # No editor is open.
    Install-Package $legacyOnly $inputPackage | Out-Null
    Assert-Result ((Read-RegistryValue $legacyOnly $v2Office 'LoadBehavior') -eq 0 -and
        (Read-RegistryValue $legacyOnly $officeKey 'LoadBehavior') -eq 3) 'Deferred migration would load the old 0.2 ribbon at next startup.'
    $life.BridgeResult = 0
    $life.Calls.Clear()
    Install-Package $legacyOnly $inputPackage | Out-Null
    Assert-Result ((Read-RegistryValue $legacyOnly $officeKey 'LoadBehavior') -eq 3 -and
        $null -eq $legacyOnly.OpenSubKey($legacyOffice) -and $null -eq $legacyOnly.OpenSubKey($v2Office)) 'The confirmed bridge did not replace both retired registrations.'
    $retiredCalls = @($life.Calls | Where-Object { $_.Mode -eq '--connect-and-retire' })
    Assert-Result ($retiredCalls.Count -eq 1 -and $retiredCalls[0].Arguments -contains $v2Prog -and
        $retiredCalls[0].Arguments -contains $legacyProgId) 'Migration did not verify both owned legacy IDs through the connector.'
    Add-RetiredFixture $registryDouble $legacyBinary $legacyProgId $legacyClassId 'MoreMarkdown'
    Disable-Startup $registryDouble | Out-Null
    Assert-Result ((Read-RegistryValue $registryDouble $officeKey 'LoadBehavior') -eq 0 -and
        (Read-RegistryValue $registryDouble $legacyOffice 'LoadBehavior') -eq 0) 'Disable did not recognize both owned generations.'
    $registryDouble.Calls.Clear()
    Install-Package $registryDouble $inputPackage | Out-Null
    $newOfficeAt = $registryDouble.Calls.IndexOf("set $officeKey")
    $oldOfficeRemovedAt = $registryDouble.Calls.IndexOf("remove $legacyOffice")
    Assert-Result ($newOfficeAt -ge 0 -and $oldOfficeRemovedAt -gt $newOfficeAt) 'Legacy registration was removed before the replacement was registered.'
    foreach ($old in @($legacyOffice, $legacyClass, $legacyApp, "$legacyProg\CLSID", "$legacyClass\InprocServer32")) {
        Assert-Result ($null -eq $registryDouble.OpenSubKey($old)) "Migration left the legacy key '$old'."
    }
    Install-Package $registryDouble $inputPackage | Out-Null
    Assert-Result ((Read-RegistryValue $registryDouble $tabsKey 'LoadBehavior') -eq 3) 'Migration changed MoreTabs.'

    $foreign = [TestRegistry]::new()
    Add-RetiredFixture $foreign $legacyBinary $legacyProgId $legacyClassId 'MoreMarkdown'
    Set-RegistryValues $foreign "$legacyClass\ProgID" @{ '' = 'OtherProduct.Example' }
    Install-Package $foreign $inputPackage | Out-Null
    Disable-Startup $foreign | Out-Null
    Assert-Result ((Read-RegistryValue $foreign $legacyOffice 'LoadBehavior') -eq 3 -and
        (Read-RegistryValue $foreign "$legacyClass\ProgID" '') -eq 'OtherProduct.Example') 'Migration or disable modified the foreign class.'
    Set-RegistryValues $foreign "$legacyClass\InprocServer32" @{ CodeBase = $codeBase }
    Remove-Package $foreign
    Assert-Result ((Read-RegistryValue $foreign $legacyOffice 'LoadBehavior') -eq 3 -and [IO.File]::Exists($assemblyPath)) 'Removal touched a foreign registration or its referenced bytes.'
    Install-Package $foreign $inputPackage | Out-Null
    Set-RegistryValues $foreign "$classKey\ProgID" @{ '' = 'OtherProduct.SameCLSID' }
    $beforeCalls = $foreign.Calls.Count
    $failure = $null
    try { Install-Package $foreign $inputPackage | Out-Null } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like '*unrecognized COM class*' -and $foreign.Calls.Count -eq $beforeCalls) 'Install overwrote a foreign target registration.'
    $failure = $null
    try { Remove-Package $foreign } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like '*unrecognized class*' -and $foreign.Calls.Count -eq $beforeCalls) 'Uninstall touched a foreign target registration.'

    # Uninstall cleans the bridge and both retired registrations when they coexist.
    Add-RetiredFixture $registryDouble $legacyBinary $legacyProgId $legacyClassId 'MoreMarkdown'
    Add-RetiredFixture $registryDouble $legacyBinary $v2Prog $v2Class 'MoreMarkdown 0.2'
    $userFile = Join-Path $installedDir 'user-file.txt'
    [IO.File]::WriteAllText($userFile, 'Keep this')
    Remove-Package $registryDouble
    foreach ($item in $actual) {
        Assert-Result (-not [IO.File]::Exists((Join-Path $installedDir $item.name))) "Uninstall missed $($item.name)"
    }
    Assert-Result (-not [IO.File]::Exists((Join-Path $installedDir 'manifest.json'))) 'Uninstall missed its manifest.'
    Remove-Package $registryDouble
    Assert-Result ([IO.File]::ReadAllText($userFile) -ceq 'Keep this') 'Uninstall removed unrelated content.'
    Assert-Result ((Read-RegistryValue $registryDouble $tabsKey 'LoadBehavior') -eq 3 -and
        (Read-RegistryValue $registryDouble $tabsModule 'Executable') -ceq 'fixture-MoreTabs.exe' -and
        (Read-RegistryValue $registryDouble $tabsModule 'Version') -ceq '0.2.17') 'Uninstall changed the MoreTabs module or its OneNote registration.'
    Assert-Result ($null -eq $registryDouble.OpenSubKey($modulePath) -and
        $null -eq (Read-RegistryValue $registryDouble $runKey 'MoreNotes.MoreMarkdown')) 'Uninstall left the module active in the tray or at sign-in.'
    Assert-Result ((Read-RegistryValue $registryDouble $runKey 'MoreTabs') -ceq 'fixture-tabs-startup' -and
        (Read-RegistryValue $registryDouble $runKey 'MoreNotes.Tray') -ceq 'fixture-tray-startup') 'Uninstall changed another MoreNotes sign-in entry.'
}

$project = Split-Path -Parent $PSScriptRoot
if (-not $PackagePath) { $PackagePath = Join-Path $project 'artifacts\package' }
$builtPackage = (Resolve-Path -LiteralPath $PackagePath).ProviderPath
$testRoot = [IO.Directory]::CreateDirectory((Join-Path $project 'artifacts\tests')).FullName
$testRun = [IO.Directory]::CreateDirectory((Join-Path $testRoot ([Guid]::NewGuid().ToString('N')))).FullName
try {
    $payload = Join-Path $testRun 'package'
    Copy-Item -LiteralPath $builtPackage -Destination $payload -Recurse
    foreach ($variant in @('source', 'packaged')) {
        $location = if ($variant -eq 'source') { $project } else { $payload }
        Test-Installer (Join-Path $location 'Install.ps1') $payload (Join-Path $testRun $variant)
        Write-Output "PASS $variant installer on PowerShell $($PSVersionTable.PSVersion)"
    }
} finally {
    if ((Split-Path -Parent $testRun) -eq $testRoot -and (Split-Path -Leaf $testRun) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $testRun -Recurse -Force
    }
}
