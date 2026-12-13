[CmdletBinding()]
param([string]$Version = '0.2.49', [string]$TrayVersion = '0.2.4')
$ErrorActionPreference = 'Stop'
if ($Version -notmatch '^\d+\.\d+\.\d+$' -or $TrayVersion -notmatch '^\d+\.\d+\.\d+$') {
    throw 'Use three-part module versions.'
}
$repo = Split-Path $PSScriptRoot
$directory = Join-Path $repo "artifacts\packages\MoreTabs\$Version"
$package = Get-Item -LiteralPath (Join-Path $directory "MoreNotes-MoreTabs-Private-Beta-1-$Version-x64.msi")
$digest = (Get-FileHash -LiteralPath $package.FullName -Algorithm SHA256).Hash
$tray = Get-Item -LiteralPath (Join-Path $repo "artifacts\distribution\components\MoreNotes.Tray\$TrayVersion\MoreNotes.Tray.msi")
$trayName = "MoreNotes-Tray-$TrayVersion-x64.msi"
$trayDigest = (Get-FileHash -LiteralPath $tray.FullName -Algorithm SHA256).Hash
$name = "MoreTabs-Private-Beta-1-$Version-Tray-$TrayVersion-USB-Diagnostics"
$work = [IO.Directory]::CreateDirectory((Join-Path $directory ([guid]::NewGuid().ToString('N')))).FullName
try {
    $kit = [IO.Directory]::CreateDirectory((Join-Path $work $name)).FullName
    [IO.File]::Copy($package.FullName, (Join-Path $kit $package.Name))
    [IO.File]::Copy($tray.FullName, (Join-Path $kit $trayName))
    $uninstallerName = 'Uninstall MoreTabs Beta.exe'
    if ([version]$Version -ge [version]'0.2.49') {
        # Distribute the exact installed binary, including its signature on signed builds.
        $installer = New-Object -ComObject WindowsInstaller.Installer
        $db = $installer.OpenDatabase($package.FullName, 0)
        $view = $db.OpenView("SELECT Data FROM _Streams WHERE Name='payload.cab'")
        $view.Execute()
        $record = $view.Fetch()
        $cab = Join-Path $work 'payload.cab'
        $outputStream = [IO.File]::Create($cab)
        try {
            $bytesEncoding = [Text.Encoding]::GetEncoding(28591)
            $size = $record.DataSize(1)
            while ($outputStream.Length -lt $size) {
                $bytes = $bytesEncoding.GetBytes($record.ReadStream(1, 65536, 1))
                if (!$bytes.Length) { throw 'Unexpected end of MSI cabinet.' }
                $outputStream.Write($bytes, 0, $bytes.Length)
            }
        } finally {
            $outputStream.Dispose()
            $view.Close()
        }
        & (Join-Path $env:WINDIR 'System32\expand.exe') $cab '-F:BetaUninstaller' $work | Out-Null
        $member = Join-Path $work 'BetaUninstaller'
        if ($LASTEXITCODE -or !(Test-Path -LiteralPath $member -PathType Leaf)) { throw 'Could not extract the beta uninstaller.' }
        [IO.File]::Move($member, (Join-Path $kit $uninstallerName))
    }
    foreach ($file in 'Install MoreTabs.cmd','Collect MoreTabs diagnostics.cmd') {
        $template = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "usb\$file"))
        $content = $template.Replace('@@PACKAGE@@', $package.Name).Replace('@@SHA256@@', $digest)
        $content = $content.Replace('@@TRAY_PACKAGE@@', $trayName).Replace('@@TRAY_SHA256@@', $trayDigest)
        $content = $content.Replace('@@VERSION@@', $Version).Replace('@@TRAY_VERSION@@', $TrayVersion)
        [IO.File]::WriteAllText((Join-Path $kit $file), ($content -replace '\r?\n', "`r`n"), [Text.Encoding]::ASCII)
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = Join-Path $work "$name.zip"
    [IO.Compression.ZipFile]::CreateFromDirectory($kit, $archive, [IO.Compression.CompressionLevel]::Optimal, $true)
    $output = Join-Path $directory "$name.zip"
    if ([IO.File]::Exists($output)) {
        [IO.File]::Replace($archive, $output, (Join-Path $work 'previous.zip'))
    } else {
        [IO.File]::Move($archive, $output)
    }
    if (Test-Path -LiteralPath (Join-Path $kit $uninstallerName)) {
        [IO.File]::Copy((Join-Path $kit $uninstallerName), (Join-Path $directory $uninstallerName), $true)
    }
    Write-Output $output
} finally {
    if ([IO.Path]::GetDirectoryName($work) -eq $directory -and [IO.Path]::GetFileName($work) -match '^[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
