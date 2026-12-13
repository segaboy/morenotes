[CmdletBinding()]
param([Parameter(Mandatory)][string]$ExtractedPackages)
$ErrorActionPreference = 'Stop'
if (![Environment]::Is64BitProcess) { throw 'Run the live test from 64-bit PowerShell.' }
$base = 'HKCU:\Software\MoreNotes\Modules'
$data = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MoreNotes\MoreTabs'
$menu = 'HKCU:\Software\Microsoft\Office\OneNote\AddIns\MoreNotes.MoreTabs.PageMenu'
if ((Test-Path "$base\MoreTabs") -or (Test-Path "$base\MoreNotes.Tray") -or (Test-Path $data) -or (Test-Path $menu) -or
    (Get-Process -Name ONENOTE,MoreTabs,MoreTabsPrototype,MoreTabsPrototype-next -ErrorAction SilentlyContinue)) {
    throw 'Use a fresh Windows test account with OneNote closed. This test installs and removes both packages.'
}
function Invoke-TestMsi([string]$Operation, [string]$Package, [string]$Options = '', [switch]$ExpectBlock) {
    $log = Join-Path $ExtractedPackages ([Guid]::NewGuid().ToString('N') + '.log')
    $arguments = '{0} "{1}" /qn /norestart {2} /L*v "{3}"' -f $Operation,$Package,$Options,$log
    $p = Start-Process -FilePath "$env:WINDIR\System32\msiexec.exe" -ArgumentList $arguments -PassThru -Wait -WindowStyle Hidden
    if ($ExpectBlock -and $p.ExitCode -eq 1603 -and (Select-String -LiteralPath $log -SimpleMatch 'A newer version is installed')) { return }
    if ($ExpectBlock -or $p.ExitCode -ne 0) {
        $tail = (Get-Content -LiteralPath $log -Tail 12) -join [Environment]::NewLine
        throw "MSI $Operation $Package returned $($p.ExitCode). $tail"
    }
}
function Check-Owner([string]$Id) {
    for ($i = 0; $i -lt 50; $i++) {
        $handle = $null
        if ([Threading.Mutex]::TryOpenExisting("Local\MoreNotes.$Id.Running", [ref]$handle)) { $handle.Dispose(); return }
        Start-Sleep -Milliseconds 200
    }
    throw "$Id did not start its installed helper."
}
function Check-PageMenuCopy($Module) {
    if ([version]$Module.Version -lt [version]'0.2.12') { return }
    $dll = Get-Item -Path (Join-Path (Split-Path $Module.Executable) 'MoreTabs.PageMenu.*.dll')
    $clsid = ([guid]($dll.BaseName.Split('.')[-1])).ToString('B')
    $codeBase = (Get-ItemProperty "HKCU:\Software\Classes\CLSID\$clsid\InprocServer32").CodeBase
    $cached = ([uri]$codeBase).LocalPath
    $digest = (Get-FileHash -LiteralPath $dll.FullName).Hash
    if ((Split-Path (Split-Path $cached) -Leaf) -ne $digest -or (Get-FileHash -LiteralPath $cached).Hash -ne $digest) {
        throw 'The registered page menu does not match the installed build.'
    }
}
$marker = $null
try {
    $stable = Join-Path $ExtractedPackages 'Stable'
    $dev = Join-Path $ExtractedPackages 'Dev'
    Invoke-TestMsi /i (Join-Path $stable 'MoreTabs.msi')
    $initial = Get-ItemProperty "$base\MoreTabs"
    if (!(Test-Path -LiteralPath $initial.Executable) -or (Test-Path "$base\MoreNotes.Tray")) { throw 'Standalone install failed.' }
    Check-PageMenuCopy $initial
    Check-Owner 'MoreTabs'
    if ((Get-ItemProperty $menu).LoadBehavior -ne 3) { throw 'Native page menu registration missing.' }
    $folder = [IO.Directory]::CreateDirectory($data).FullName
    $marker = Join-Path $folder ('installer-test-' + [Guid]::NewGuid().ToString('N'))
    [IO.File]::WriteAllText($marker,'preserve')
    Invoke-TestMsi /i (Join-Path $stable 'MoreNotes.Tray.msi')
    Check-Owner 'MoreNotes.Tray'
    if ((Get-ItemProperty "$base\MoreTabs").ProductCode -ne $initial.ProductCode) { throw 'Installing tray changed the standalone module.' }
    foreach ($id in 'MoreTabs','MoreNotes.Tray') {
        $previous = Get-ItemProperty "$base\$id"
        Invoke-TestMsi /i (Join-Path $dev "$id.msi")
        $current = Get-ItemProperty "$base\$id"
        if ($id -eq 'MoreTabs') { Check-PageMenuCopy $current }
        if ([version]$current.Version -lt [version]$previous.Version) { throw 'Incorrect upgrade direction.' }
        if ($current.Version -ne $previous.Version) {
            Invoke-TestMsi /i (Join-Path $stable "$id.msi") -ExpectBlock
            Invoke-TestMsi /i (Join-Path $stable "$id.msi") 'MORENOTES_ALLOW_DOWNGRADE=1'
            if ((Get-ItemProperty "$base\$id").ProductCode -ne $previous.ProductCode) { throw 'Downgrade failed.' }
        }
    }
    $tray = Get-ItemProperty "$base\MoreNotes.Tray"
    Invoke-TestMsi /x $tray.ProductCode
    if (!(Test-Path "$base\MoreTabs") -or (Test-Path "$base\MoreNotes.Tray")) { throw 'Tray removal did not preserve MoreTabs.' }
    Invoke-TestMsi /x $initial.ProductCode
    if ((Test-Path "$base\MoreTabs") -or [IO.File]::ReadAllText($marker) -ne 'preserve') { throw 'Uninstall or data preservation failed.' }
    Write-Output 'PASS standalone install, helper startup, suite coexistence, upgrade, downgrade approval, independent removal and user data retention.'
} finally {
    # Only remove products introduced into the verified empty test profile.
    foreach ($id in 'MoreNotes.Tray','MoreTabs') {
        $installed = Get-ItemProperty "$base\$id" -ErrorAction SilentlyContinue
        if ($installed) { Invoke-TestMsi /x $installed.ProductCode }
    }
    if ($marker -and (Test-Path -LiteralPath $marker)) { [IO.File]::Delete($marker) }
    if ((Test-Path -LiteralPath $data) -and !(Get-ChildItem -LiteralPath $data -Force)) { [IO.Directory]::Delete($data) }
}

