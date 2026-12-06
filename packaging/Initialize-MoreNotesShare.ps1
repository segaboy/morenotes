[CmdletBinding(DefaultParameterSetName = 'Account')]
param(
    [string]$Path = 'C:\Repos\MoreNotesBuilds',
    [Parameter(ParameterSetName = 'Account')][string]$Reader = [Security.Principal.WindowsIdentity]::GetCurrent().Name,
    [Parameter(Mandatory, ParameterSetName = 'Guest')][switch]$GuestRead
)
$ErrorActionPreference = 'Stop'
$path = (Resolve-Path -LiteralPath $Path).Path
if (!(Test-Path -LiteralPath (Join-Path $path 'builds') -PathType Container)) { throw 'Publish a build to the dedicated feed folder first.' }
if ((Test-Path -LiteralPath (Join-Path $path '.git')) -or (Test-Path -LiteralPath (Join-Path $path 'publisher'))) { throw 'Choose the published feed only.' }
if ($GuestRead) {
    # The Everyone SID resolves to the correct group on localized Windows installations.
    $everyone = [Security.Principal.SecurityIdentifier]'S-1-1-0'
    $Reader = $everyone.Translate([Security.Principal.NTAccount]).Value
}
$found = @(Get-SmbShare -ErrorAction Stop | Where-Object Name -eq 'MoreNotesBuilds')
if ($found) {
    if ($found[0].Path -ne $path) { throw "The share name already points to $($found[0].Path)." }
    $acl = @(Get-SmbShareAccess -Name MoreNotesBuilds)
    if (@($acl | Where-Object { $_.AccessControlType -eq 'Allow' -and $_.AccessRight -ne 'Read' }).Count) {
        throw 'The existing share grants remote write access. Review its permissions before using it as the feed.'
    }
    if (!($acl | Where-Object { $_.AccountName -eq $Reader -and $_.AccessRight -eq 'Read' -and $_.AccessControlType -eq 'Allow' })) {
        if (!$GuestRead) { throw "The existing share does not grant read access to $Reader." }
        Grant-SmbShareAccess -Name 'MoreNotesBuilds' -AccountName $Reader -AccessRight Read -Force -ErrorAction Stop | Out-Null
    }
} else {
    New-SmbShare -Name 'MoreNotesBuilds' -Path $path -ReadAccess $Reader -CachingMode None -Description 'MoreNotes test installers and signed release channels' | Out-Null
}
if ($GuestRead) {
    # The share caps network access at Read. Future publications inherit NTFS read access.
    $readRule = [Security.AccessControl.FileSystemAccessRule]::new($everyone, 'ReadAndExecute', 'ContainerInherit,ObjectInherit', 'None', 'Allow')
    $folderAcl = Get-Acl -LiteralPath $path
    $folderAcl.AddAccessRule($readRule)
    Set-Acl -LiteralPath $path -AclObject $folderAcl
    $applied = (Get-Acl -LiteralPath $path).GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])
    if (!($applied | Where-Object {
        $_.IdentityReference -eq $everyone -and $_.AccessControlType -eq 'Allow' -and
        ($_.FileSystemRights -band $readRule.FileSystemRights) -eq $readRule.FileSystemRights -and
        ($_.InheritanceFlags -band $readRule.InheritanceFlags) -eq $readRule.InheritanceFlags -and $_.PropagationFlags -eq 'None'
    })) { throw "Windows did not apply inheritable read access for Everyone on $path." }
    Write-Output 'The feed grants Everyone read access. For guest connections, check Password protected sharing under Advanced sharing settings on this PC.'
}
Write-Output "\\$env:COMPUTERNAME\MoreNotesBuilds"

