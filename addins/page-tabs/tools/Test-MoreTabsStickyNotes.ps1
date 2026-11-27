[CmdletBinding()]
param([string]$Prototype = (Join-Path $PSScriptRoot '..\artifacts\prototype\MoreTabsPrototype.exe'))

# Exercise the exact embedded helper without a Microsoft account, installed SDK or network.
$ErrorActionPreference = 'Stop'
$windowsPowerShell = Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'

function Invoke-Fixture([string]$Operation, [string]$Scenario, [string]$Owner, [string]$Id) {
    $start = New-Object Diagnostics.ProcessStartInfo
    $start.FileName = $windowsPowerShell
    $start.Arguments = '-NoLogo -NoProfile -NonInteractive -EncodedCommand ' +
        [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($stub + [Environment]::NewLine + $helper))
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.StandardOutputEncoding = [Text.Encoding]::UTF8
    $start.EnvironmentVariables['MORETABS_STICKY_SCENARIO'] = $Scenario
    $start.EnvironmentVariables['MORETABS_STICKY_OPERATION'] = $Operation
    $start.EnvironmentVariables['MORETABS_STICKY_OWNER'] = $Owner
    $start.EnvironmentVariables['MORETABS_STICKY_NOTE'] = $Id
    $child = [Diagnostics.Process]::Start($start)
    try {
        $response = $child.StandardOutput.ReadToEnd()
        $child.WaitForExit()
        if ($child.ExitCode -ne 0) { throw 'The helper did not complete.' }
        return ,([xml]$response)
    } finally { $child.Dispose() }
}

$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Prototype).Path))
$resource = $assembly.GetManifestResourceStream('Read-MoreTabsStickyNotes.ps1')
if (-not $resource) { throw 'Build the prototype with the Sticky Notes helper first.' }
$reader = New-Object IO.StreamReader($resource)
try { $helper = $reader.ReadToEnd() } finally { $reader.Dispose() }

# In-memory test doubles shadow module import and all Microsoft Graph calls in the child.
$stub = @'
$env:PSModulePath = [IO.Path]::Combine($PSHOME,'Modules')
$ProgressPreference = 'SilentlyContinue'
$script:connected = $false
function Import-Module($Name, $MinimumVersion, $ErrorAction) {
    if ($Name -ne 'Microsoft.Graph.Authentication' -or $MinimumVersion -ne '2.0' -or $env:MORETABS_STICKY_SCENARIO -eq 'noModule') { throw 'Unavailable module' }
}
function Get-MgContext {
    if ($script:connected -or $env:MORETABS_STICKY_SCENARIO -eq 'cached') {
        return [pscustomobject]@{ AuthType='Delegated'; Environment='Global'; Account='fixture@example.invalid'; TenantId='test-tenant'; Scopes=@('ShortNotes.Read') }
    }
}
function Connect-MgGraph($Scopes, $ContextScope, $Environment, [switch]$NoWelcome) {
    if ($Scopes -cne 'ShortNotes.Read' -or $ContextScope -ne 'CurrentUser' -or $Environment -ne 'Global' -or
        $env:MORETABS_STICKY_SCENARIO -in 'declined','cached') { throw 'Unexpected sign-in' }
    $script:connected = $true
}
function Invoke-MgGraphRequest($Method, [uri]$Uri, $OutputType) {
    if ($Method -cne 'GET' -or $OutputType -ne 'PSObject' -or $Uri.Host -ne 'graph.microsoft.com') { throw 'Unexpected request' }
    $root = 'https://graph.microsoft.com/v1.0/me/notes'
    if ($Uri.AbsolutePath -ceq '/v1.0/me/notes') {
        if ($Uri.Query -eq '?page=2') { return @{ value=@(@{id='two'; subject='A & B'}) } }
        if ($Uri.Query -notlike '*$select=id,subject&*') { throw 'List must only retrieve references' }
        $next = $root + '?page=2'
        if ($env:MORETABS_STICKY_SCENARIO -eq 'wrongHost') { $next = 'https://example.invalid/v1.0/me/notes' }
        return @{ value=@(@{id='a/b+c=?'; subject='A / B'}); '@odata.nextLink'=$next }
    }
    if ($Uri.AbsoluteUri -cne ($root + '/a%2Fb%2Bc%3D%3F?$expand=attachments')) { throw 'Unexpected note path' }
    return @{ id='a/b+c=?'; subject='A / B'; body=@{contentType='text'; content='<body> & reference'};
        attachments=@(@{isInline=$true; contentType='image/png'; contentBytes='AQID'},@{isInline=$false; contentType='image/png'; contentBytes='ignored'}) }
}
'@

$listing = Invoke-Fixture list initial
$owner = $listing.result.account
if ($owner -cnotmatch '^[0-9A-F]{64}$' -or $listing.result.note.Count -ne 2 -or
    $listing.result.note[0].InnerText -cne 'A / B' -or $listing.result.note[1].InnerText -cne 'A & B') { throw 'Paged note lookup failed.' }
$id = $listing.result.note[0].id
foreach ($scenario in 'cached','initial') {
    $read = Invoke-Fixture read $scenario $owner $id
    if ($read.result.title -cne 'A / B' -or $read.result.account -cne $owner -or
        $read.result.body.InnerText -cne '<body> & reference' -or $read.result.image -cne 'AQID') { throw 'Reading the selected note failed.' }
}
if ((Invoke-Fixture read cached ('0' * 64) $id).error.code -ne 'account') { throw 'Expected an account mismatch.' }
if ((Invoke-Fixture read declined $owner $id).error.code -ne 'signIn') { throw 'Expected a declined sign-in.' }
if ((Invoke-Fixture list noModule).error.code -ne 'module') { throw 'Expected a missing module.' }
if ((Invoke-Fixture list wrongHost).error.code -ne 'service') { throw 'Expected a paging error.' }
Write-Output 'PASS bundled Sticky Notes helper: read-only consent, cached sign-in, paged listing, escaped IDs, selected note and image, account mismatch, declined sign-in, missing SDK and rejected foreign paging URL.'
