[CmdletBinding()]
param(
    [ValidateSet('Build', 'Measure', 'Placement', 'Com', 'Bind', 'Run', 'Verify', 'HandsOn', 'SelfTest')]
    [string]$Mode = 'Measure',
    [long]$WindowHandle,
    [string]$DistributionDirectory,
    [switch]$DefaultThemesOnly
)
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$source = Join-Path $project 'prototype'
$output = Join-Path $project 'artifacts\prototype'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$wpf = Join-Path (Split-Path -Parent $compiler) 'WPF'
$viewerReferences = 'WindowsBase.dll','PresentationCore.dll','PresentationFramework.dll','WindowsFormsIntegration.dll','System.Xaml.dll','ReachFramework.dll','System.Printing.dll','UIAutomationClient.dll','UIAutomationTypes.dll' |
    ForEach-Object { "/reference:$_" }
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
$office = Join-Path $env:WINDIR 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll'
if (-not (Test-Path -LiteralPath $pia)) { throw 'The OneNote 15 desktop interop assembly is required for this prototype.' }
$sources = Get-ChildItem -LiteralPath $source -Filter '*.cs' | Sort-Object Name | Select-Object -ExpandProperty FullName
$art = 'moretabs-logo','notebook-shelf','fall-maple','fall-grove','christmas-tree','christmas-village','alf-gordon','racecar-flag','robocop-visor' |
    ForEach-Object { '/resource:{0},{1}.png' -f (Join-Path $project "media\$_.png"), $_ }
$art += Get-ChildItem -LiteralPath (Join-Path $project 'media\themes') -File | Where-Object { $_.BaseName -match '^(notebook|fall|winter|spring|summer|christmas)-' -and $_.Extension -in '.png','.jpg' } |
    ForEach-Object { '/resource:{0},{1}' -f $_.FullName, $_.Name }
$art += 'dream-theater-clock','marillion-jester','zappa-guitar' | ForEach-Object {
    '/resource:{0},{1}.png' -f (Join-Path $project "media/themes/$_.png"), $_
}
if (!$DefaultThemesOnly) {
    $art += Get-ChildItem -LiteralPath (Join-Path $project 'themes\optional') -Filter '*.moretabstheme' |
        ForEach-Object { '/resource:{0},{1}' -f $_.FullName, $_.Name }
}
$stickyReader = '/resource:{0},Read-MoreTabsStickyNotes.ps1' -f (Join-Path $PSScriptRoot 'Read-MoreTabsStickyNotes.ps1')
$art += '/resource:{0},FloatiePaper.js' -f (Join-Path $source 'FloatiePaper.js')
$art += '/resource:{0},NotebookGraphAuth.ps1' -f (Join-Path $PSScriptRoot 'NotebookGraphAuth.ps1')
$art += '/resource:{0},Read-MoreTabsNotebooks.ps1' -f (Join-Path $PSScriptRoot 'Read-MoreTabsNotebooks.ps1')
$art += '/resource:{0},Delete-MoreTabsNotebook.ps1' -f (Join-Path $PSScriptRoot 'Delete-MoreTabsNotebook.ps1')
$build = New-Item -ItemType Directory -Path (Join-Path $output ([Guid]::NewGuid().ToString('N'))) -Force
$exe = Join-Path $build.FullName 'MoreTabsPrototype.exe'
$webFiles = @()
try {
    $webFiles = @(& (Join-Path $PSScriptRoot 'Copy-MoreTabsWebView.ps1') -Destination $build.FullName)
    $viewerReferences += $webFiles | Where-Object { [IO.Path]::GetFileName($_) -like 'Microsoft.Web.*.dll' } | ForEach-Object { "/reference:$_" }
    $flavor = '/define:MORETABS_DEVELOPMENT', '/target:exe'
    if ($DistributionDirectory) {
        if ($Mode -ne 'Build') { throw 'DistributionDirectory requires Build mode.' }
        $flavor = '/target:winexe'
    }
    & $compiler /nologo $flavor /platform:x64 /warnaserror+ "/out:$exe" "/lib:$wpf" "/reference:$pia" "/reference:$office" /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.Xml.Linq.dll /reference:System.IO.Compression.dll $viewerReferences $art $stickyReader $sources
    if ($LASTEXITCODE -ne 0) { throw "MoreTabs build failed with exit code $LASTEXITCODE" }
    if ($Mode -eq 'Build') {
        $pageMenu = & (Join-Path $PSScriptRoot 'Set-MoreTabsPageMenu.ps1') -Mode Build
        if ($DistributionDirectory) {
            $dest = [IO.Directory]::CreateDirectory($DistributionDirectory).FullName
            [IO.File]::Copy($exe, (Join-Path $dest 'MoreTabs.exe'), $true)
            foreach ($file in $webFiles) { Copy-Item -LiteralPath $file -Destination $dest -Force }
            $dll = Get-ChildItem -LiteralPath (Split-Path $pageMenu) -Filter 'MoreTabs.PageMenu.*.dll'
            [IO.File]::Copy($dll.FullName, (Join-Path $dest $dll.Name), $true)
            return
        }
        $binaryName = 'MoreTabsPrototype.exe'
        foreach ($file in $webFiles) { Copy-Item -LiteralPath $file -Destination $output -Force }
        try {
            [IO.File]::Copy($exe, (Join-Path $output $binaryName), $true)
        } catch [IO.IOException] {
            if (($_.Exception.HResult -band 0xffff) -ne 32) { throw }
            # Let the running prototype release its OneNote row when the user closes it.
            $binaryName = 'MoreTabsPrototype-next.exe'
            [IO.File]::Copy($exe, (Join-Path $output $binaryName), $true)
        }
        @('@echo off', ('"%~dp0{0}" --register' -f $pageMenu.Substring($output.Length + 1)),
            'if errorlevel 1 echo MoreTabs could not register the OneNote page menu for this user.',
            ('"%~dp0{0}" Run' -f $binaryName), 'if errorlevel 1 pause') |
            Set-Content -LiteralPath (Join-Path $output 'Run-MoreTabs.cmd') -Encoding Ascii
        Write-Output (Join-Path $output $binaryName)
        return
    }
    if ($Mode -eq 'Run') {
        try { & (Join-Path $PSScriptRoot 'Set-MoreTabsPageMenu.ps1') -Mode Enable }
        catch { Write-Warning "The tab strip will start without the native page menu. $($_.Exception.Message)" }
    }
    if ($PSBoundParameters.ContainsKey('WindowHandle')) {
        if ($Mode -notin 'Placement', 'Bind', 'Run', 'Verify', 'HandsOn') { throw 'WindowHandle applies to Placement, Bind, Run, Verify and HandsOn. Use a frame number reported by Measure.' }
        if ($WindowHandle -le 0) { throw 'WindowHandle must be a positive frame number reported by Measure.' }
        & $exe $Mode $WindowHandle
    } elseif ($Mode -eq 'SelfTest') {
        $setup = & (Join-Path $PSScriptRoot 'Set-MoreTabsPageMenu.ps1') -Mode Build
        $helperDirectory = Split-Path -Parent $setup
        & $exe $Mode (Join-Path $helperDirectory ('MoreTabs.PageMenu.{0}.dll' -f (Split-Path -Leaf $helperDirectory)))
    } else {
        & $exe $Mode
    }
    if ($LASTEXITCODE -ne 0) { throw "MoreTabs $Mode failed with exit code $LASTEXITCODE" }
    if ($Mode -eq 'SelfTest') {
        & (Join-Path $PSScriptRoot 'Test-MoreTabsStickyNotes.ps1') -Prototype $exe
        & (Join-Path $PSScriptRoot 'Test-MoreTabsNotebooks.ps1') -Prototype $exe
        & (Join-Path $PSScriptRoot 'Test-MoreTabsNotebookDeletion.ps1') -Prototype $exe
    }
} finally {
    foreach ($file in $webFiles) { Remove-Item -LiteralPath $file }
    if (Test-Path -LiteralPath $exe) { Remove-Item -LiteralPath $exe }
    [IO.Directory]::Delete($build.FullName, $false)
}
