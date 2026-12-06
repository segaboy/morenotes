[CmdletBinding()]
param([Parameter(Mandatory)][string]$Prototype)
$ErrorActionPreference = 'Stop'
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Prototype).Path))
$stream = $assembly.GetManifestResourceStream('Read-MoreTabsNotebooks.ps1')
$reader = [IO.StreamReader]::new($stream)
try { $helper = [scriptblock]::Create($reader.ReadToEnd()) } finally { $reader.Dispose() }
$profileFolder = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('PickerGraph-' + [Guid]::NewGuid().ToString('N')))).FullName
$scenario = 'paged'
$script:connections = 0
$script:browserLaunches = 0
function Get-Module { [pscustomobject]@{Version=[version]'2.0'} }
function Import-Module {}
function Connect-MgGraph {
    param($Scopes,$ContextScope,$Environment,[switch]$NoWelcome,$TenantId)
    if ($Scopes -ne 'Notes.Read' -or $ContextScope -ne 'CurrentUser') { throw 'Unexpected scope' }
    $script:connections++
}
function Get-MgContext {
    $account = if ($scenario -eq 'different') { 'other' } else { 'fixture' }
    [pscustomobject]@{ Account=$account; TenantId='test-tenant'; AuthType='Delegated' }
}
function Open-NotebookGraphSession($saved, $scopes, [switch]$Connect, [switch]$AllowConsent) {
    if ($scenario -like 'create*') {
        $expected = if ($Connect) { 'Notes.Read,Notes.Create' } else { 'Notes.Create' }
        if (!$AllowConsent -or ($scopes -join ',') -ne $expected) { throw 'Wrong creation consent' }
        $account = if ($scenario -eq 'createMismatch') { 'other' } else { 'fixture' }
        return @{Account=$account;TenantId='test-tenant';BrowserRecord='fixture record'}
    }
    if ($AllowConsent) {
        if ($Connect -or $saved.account.name -ne 'fixture' -or ($scopes -join ',') -ne 'Notes.Read,Files.ReadWrite') { throw 'Wrong consent' }
        $script:consents++
        return @{Account='fixture';TenantId='test-tenant'}
    }
    if ($scopes.Count -ne 1 -or $scopes -ne 'Notes.Read') { throw 'Unexpected permission' }
    if ($Connect) {
        $script:browserLaunches++
        if ($scenario -eq 'cancelled') { throw 'Cancelled in the browser' }
    } elseif ($saved.account.browserRecord -ne 'fixture record') { throw 'Missing account binding' }
    $script:connections++
    $account = if ($scenario -eq 'different') { 'other' } else { 'fixture' }
    @{Account=$account; TenantId='test-tenant'; BrowserRecord='fixture record'}
}
function Invoke-MgGraphRequest {
    param($Method,[uri]$Uri,$OutputType,$Body,$ContentType)
    if ($Method -eq 'POST') {
        if ($Uri.AbsoluteUri -ne 'https://graph.microsoft.com/v1.0/me/onenote/notebooks' -or
            $ContentType -ne 'application/json' -or ($Body | ConvertFrom-Json).displayName -cne 'Crème & plans') { throw 'Wrong notebook request' }
        $script:creates++
        return @{id='new-id';displayName='Crème & plans';links=@{oneNoteClientUrl=@{href='onenote:https://example.test/New'}}}
    }
    if ($Method -ne 'GET' -or $Uri.Host -ne 'graph.microsoft.com') { throw 'Unexpected request' }
    $row = @{displayName='First & Co'; links=@{oneNoteClientUrl=@{href='onenote:https://example.test/First'}}}
    if ($Uri.Query -eq '?page=2') {
        $row.displayName = 'Second'; $row.links.oneNoteClientUrl.href = 'onenote:https://example.test/Second'
        return @{value=@($row)}
    }
    $next = if ($scenario -eq 'badLink') { 'https://example.invalid/v1.0/me/onenote/notebooks?page=2' }
        else { 'https://graph.microsoft.com/v1.0/me/onenote/notebooks?page=2' }
    @{value=@($row); '@odata.nextLink'=$next}
}
function Invoke-Reader($operation) {
    return ,([xml](& $helper -ProfileFolder $profileFolder -Operation $operation))
}
try {
    if ((Invoke-Reader list).result.status -ne 'connect' -or $connections) { throw 'Unconnected opening prompted for authentication.' }
    $list = (Invoke-Reader connect).result.Notebook
    if ($list.Count -ne 2 -or $list[0].name -ne 'First & Co' -or $list[1].path -ne 'https://example.test/Second') { throw 'Paged catalog failed.' }
    if ((Invoke-Reader list).result.Notebook.Count -ne 2 -or $connections -ne 2 -or $browserLaunches -ne 1) { throw 'Refresh failed to reuse the account silently.' }
    $scenario = 'cancelled'
    if ((Invoke-Reader connect).error.code -ne 'signIn' -or (Invoke-Reader list).result.Notebook.Count -ne 2) { throw 'Cancelled reconnect lost the previous account.' }
    $scenario = 'paged'
    if ((Invoke-Reader connect).result.Notebook.Count -ne 2) { throw 'Replacing the saved account failed.' }
    $scenario = 'badLink'
    if ((Invoke-Reader list).error.code -ne 'service') { throw 'Unexpected paging location accepted.' }
    $scenario = 'different'
    if ((Invoke-Reader list).error.code -ne 'signIn') { throw 'Unexpected account accepted.' }
    $scenario = 'paged'
    if ($script:consents -or (Invoke-Reader consent).result.Notebook.Count -ne 2 -or $script:consents -ne 1) { throw 'Explicit deletion consent failed.' }
    [IO.File]::WriteAllText((Join-Path $profileFolder 'notebook-account.xml'),'<account tenant="test-tenant" name="fixture"/>')
    if ((Invoke-Reader list).result.status -ne 'connect' -or $browserLaunches -ne 3) { throw 'Legacy binding accepted or launched the browser.' }
    $env:MORETABS_NOTEBOOK_NAME = 'Crème & plans'
    $scenario = 'create'
    $created = (Invoke-Reader create).result
    if ($created.status -ne 'created' -or $creates -ne 1 -or $created.Notebook.cloudNotebookId -ne 'new-id' -or
        $created.Notebook.path -ne 'https://example.test/New') { throw 'First-time notebook creation failed.' }
    if ((Invoke-Reader create).result.Notebook.name -cne $env:MORETABS_NOTEBOOK_NAME -or $creates -ne 2) { throw 'Bound notebook creation failed.' }
    $scenario = 'createMismatch'
    if ((Invoke-Reader create).error.code -ne 'signIn' -or $creates -ne 2) { throw 'Creation used a different account.' }
    Write-Output 'PASS OneDrive notebook creation with first-time sign-in, existing account, exact request and rejected account change.'
    Write-Output 'PASS notebook Graph reader: opt-in, read-only access, pagination, account persistence, reconnect, rejected foreign paging and account mismatch.'
} finally {
    [IO.File]::Delete((Join-Path $profileFolder 'notebook-account.xml'))
    [IO.Directory]::Delete($profileFolder)
}
