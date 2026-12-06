param([Parameter(Mandatory)][string]$Prototype)
$ErrorActionPreference = 'Stop'
$asm = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Prototype).Path))
$reader = [IO.StreamReader]::new($asm.GetManifestResourceStream('Delete-MoreTabsNotebook.ps1'))
try { $helper = [scriptblock]::Create($reader.ReadToEnd()) } finally { $reader.Dispose() }
$fixture = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('PickerDelete-' + [guid]::NewGuid().ToString('N')))).FullName
$identity = Join-Path $fixture 'notebook-account.xml'
$fixturePath = 'https://d.docs.live.net/1234/Documents/Notebook'
$fixtureFields = 'id,eTag,package,folder,file,parentReference,remoteItem'
$idUri = 'https://graph.microsoft.com/v1.0/drives/1234/items/item1'
$script:writes = @()
$scenario = 'ok'
function Import-Module {}
function Connect-MgGraph {
    param($Scopes,$ContextScope,$Environment,$TenantId,[switch]$NoWelcome)
    if ($Scopes -notcontains 'Files.ReadWrite' -or $TenantId -ne 'tenant') { throw 'scope or tenant' }
}
function Get-MgContext { @{Account='owner'; TenantId='tenant'; AuthType='Delegated'} }
function Open-NotebookGraphSession($saved, $scopes, [switch]$AllowConsent) {
    if ($saved.account.name -ne 'owner' -or $scopes -notcontains 'Files.ReadWrite' -or
        $AllowConsent.IsPresent) { throw 'Unexpected notebook consent' }
    @{Account='owner'; TenantId='tenant'}
}
function Invoke-MgGraphRequest {
    param($Method,[string]$Uri,$Headers,$OutputType)
    if ($Method -ne 'GET') {
        if ($Headers['If-Match'] -ne '"v1"') { throw 'missing precondition' }
        $script:writes += "$Method $Uri"
        return
    }
    if ($Uri -like '*/me/onenote/notebooks?*') {
        return @{value=@(@{id='nb'; links=@{oneNoteClientUrl=@{href="onenote:$fixturePath"};oneNoteWebUrl=@{href='https://onedrive.live.com/edit?resid=item1'}}})}
    }
    if ($Uri -ceq ($idUri + ':/Open%20Notebook.onetoc2?$select=' + $fixtureFields)) {
        return @{file=@{mimeType='application/octet-stream'};parentReference=@{
            id=$(if ($scenario -eq 'wrongFolder') { 'other' } else { 'item1' });driveId='1234'}}
    }
    if ($Uri -notin @(($idUri + '?$select=' + $fixtureFields),('https://graph.microsoft.com/v1.0/me/drive/items/item1?$select=' + $fixtureFields))) {
        throw 'unexpected resolver request'
    }
    $item = @{id='item1'; eTag='"v1"'; package=@{type='oneNote'}; parentReference=@{driveId='1234'}}
    if ($scenario -eq 'changed') { $item.eTag='"v2"' }
    if ($scenario -eq 'ordinary') { $item.package=$null }
    if ($scenario -in 'notebookFolder','wrongFolder') { $item.package=$null; $item.folder=@{childCount=4} }
    return $item
}
function Run-Operation($op) { return ,([xml](& $helper -ProfileFolder $fixture -Operation $op)) }
$names = 'PATH','ITEM','DRIVE','ACCOUNT','TENANT','TAG','GRAPHID'
$old = @{}
foreach ($name in $names) { $old[$name] = [Environment]::GetEnvironmentVariable("MORETABS_NOTEBOOK_$name") }
try {
    [IO.File]::WriteAllText($identity,'<account name="owner" tenant="tenant" allowDelete="true"><browserRecord>fixture</browserRecord></account>')
    $env:MORETABS_NOTEBOOK_PATH = $fixturePath
    $env:MORETABS_NOTEBOOK_GRAPHID = 'nb'
    $receipt = (Run-Operation resolve).result
    if ($writes.Count -or $receipt.item -ne 'item1' -or $receipt.drive -ne '1234') { throw 'preparing a delete should verify the target without writing' }
    foreach ($name in 'item','drive','tag','account','tenant') {
        [Environment]::SetEnvironmentVariable('MORETABS_NOTEBOOK_' + $name.ToUpperInvariant(),$receipt.GetAttribute($name))
    }
    if (!(Run-Operation recycle).DocumentElement.Name.Equals('result') -or !(Run-Operation permanent).DocumentElement.Name.Equals('result') -or
        ($writes -join '|') -cne ("DELETE $idUri|POST $idUri/permanentDelete")) { throw 'wrong deletion route' }
    $env:MORETABS_NOTEBOOK_GRAPHID = 'previous'
    if ((Run-Operation resolve).error.code -ne 'target') { throw 'replaced notebook accepted' }
    $scenario = 'changed'
    if ((Run-Operation permanent).error.code -ne 'target') { throw 'changed drive item accepted' }
    $scenario = 'ordinary'
    if ((Run-Operation recycle).error.code -ne 'target') { throw 'ordinary file accepted' }
    $env:MORETABS_NOTEBOOK_GRAPHID = 'nb'
    $scenario = 'notebookFolder'
    if ((Run-Operation resolve).result.item -ne 'item1') { throw 'notebook backed by a document-library folder was not recognized' }
    $scenario = 'wrongFolder'
    if ((Run-Operation permanent).error.code -ne 'target') { throw 'table of contents from another folder accepted' }
    $scenario = 'ok'
    $env:MORETABS_NOTEBOOK_ACCOUNT = 'other'
    if ((Run-Operation permanent).error.code -ne 'target' -or $writes.Count -ne 2) { throw 'unexpected account or extra writes' }
    [IO.File]::WriteAllText($identity,'<account name="owner" tenant="tenant" allowDelete="true"><browserRecord>fixture</browserRecord></account>')
    $env:MORETABS_NOTEBOOK_ACCOUNT = 'owner'
    if (!(Run-Operation resolve).result) { throw 'Browser-based write consent failed' }
    if ((Run-Operation recycle).DocumentElement.Name -ne 'result') { throw 'Confirmed delete could not reuse browser consent' }
    $before = $writes.Count
    [IO.File]::WriteAllText($identity,'<account name="owner" tenant="tenant"><browserRecord>fixture</browserRecord></account>')
    foreach ($op in 'resolve','recycle','permanent') {
        if ((Run-Operation $op).error.code -ne 'permission' -or $writes.Count -ne $before) { throw 'Notebook deletion toggle ignored' }
    }
    Write-Output 'PASS OneDrive notebook recycle and permanent-delete requests, exact item resolution, account and revision checks.'
} finally {
    foreach ($name in $names) { [Environment]::SetEnvironmentVariable("MORETABS_NOTEBOOK_$name",$old[$name]) }
    [IO.File]::Delete($identity)
    [IO.Directory]::Delete($fixture)
}
