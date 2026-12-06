# Only an explicit cloud menu command can install the SDK or select an account.
param(
    [string]$ProfileFolder = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MoreNotes\MoreTabs'),
    [string]$Operation = $env:MORETABS_NOTEBOOK_OPERATION
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = $WarningPreference = $InformationPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
$connect = $Operation -eq 'connect'
$create = $Operation -eq 'create'
$failure = 'service'
try {
    $connectionFile = Join-Path $profileFolder 'notebook-account.xml'
    $saved = if (Test-Path -LiteralPath $connectionFile) { [xml][IO.File]::ReadAllText($connectionFile) }
    if ($create -and !$saved.account.browserRecord) { $connect = $true }
    if (!$connect -and !$saved) { Write-Output '<result status="connect"/>'; return }
    $failure = 'module'
    if (!(Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Where-Object Version -ge ([version]'2.0'))) {
        if (!$connect -and !$create) { Write-Output '<result status="connect"/>'; return }
        $failure = 'module'
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        if (!(Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue)) {
            $null = Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force
        }
        $null = Install-Module Microsoft.Graph.Authentication -MinimumVersion 2.0 -Repository PSGallery -Scope CurrentUser -Force
    }
    Import-Module Microsoft.Graph.Authentication -MinimumVersion 2.0
    $failure = 'signIn'
    if ($connect -or $saved.account.browserRecord) {
        if (!(Get-Command Open-NotebookGraphSession -CommandType Function -ErrorAction SilentlyContinue)) {
            . (Join-Path $PSScriptRoot 'NotebookGraphAuth.ps1')
        }
        if ($create) {
            $scopes = if ($connect) { @('Notes.Read','Notes.Create') } else { @('Notes.Create') }
            $context = Open-NotebookGraphSession -saved $saved -scopes $scopes -Connect:$connect -AllowConsent
        } elseif ($Operation -eq 'consent') {
            $context = Open-NotebookGraphSession -saved $saved -scopes @('Notes.Read','Files.ReadWrite') -AllowConsent
        } else {
            $context = Open-NotebookGraphSession -saved $saved -scopes @('Notes.Read') -Connect:$connect
        }
    } else { Write-Output '<result status="connect"/>'; return }
    if (!$context.Account -or !$context.TenantId -or (!$connect -and (
        $context.Account -ne $saved.account.name -or $context.TenantId -ne $saved.account.tenant))) { throw 'account' }
    $failure = 'service'
    $document = New-Object Xml.XmlDocument
    $result = $document.CreateElement('result')
    $null = $document.AppendChild($result)
    function Save-NotebookAccount {
        $null = [IO.Directory]::CreateDirectory($profileFolder)
        $identity = [xml]'<account/>'
        $identity.DocumentElement.SetAttribute('tenant', [string]$context.TenantId)
        $identity.DocumentElement.SetAttribute('name', [string]$context.Account)
        $field = $identity.CreateElement('browserRecord')
        $field.InnerText = $context.BrowserRecord
        $null = $identity.DocumentElement.AppendChild($field)
        $temporary = Join-Path $profileFolder ([Guid]::NewGuid().ToString('N') + '.tmp')
        try {
            $identity.Save($temporary)
            if ([IO.File]::Exists($connectionFile)) { [IO.File]::Replace($temporary,$connectionFile,[System.Management.Automation.Language.NullString]::Value) }
            else { [IO.File]::Move($temporary,$connectionFile) }
        } finally { if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) } }
    }
    $endpoint = 'https://graph.microsoft.com/v1.0/me/onenote/notebooks'
    $uri = if ($create) { $endpoint } else { $endpoint + '?$select=id,displayName,links&$top=100' }
    $visited = New-Object 'System.Collections.Generic.HashSet[string]'
    while ($uri) {
        $url = [Uri]$uri
        if ($url.Scheme -ne 'https' -or $url.Host -ne 'graph.microsoft.com' -or !$url.IsDefaultPort -or $url.UserInfo -or
            $url.AbsolutePath -notmatch '^/v1\.0/(me|users/[^/]+)/onenote/notebooks/?$' -or !$visited.Add($uri)) { throw 'paging' }
        if ($create) {
            $name = $env:MORETABS_NOTEBOOK_NAME
            if ([string]::IsNullOrWhiteSpace($name) -or $name.Length -gt 128 -or $name -match '[?*/:<>|''"\\]') {
                $failure = 'name'; throw 'name'
            }
            if ($connect) { Save-NotebookAccount }
            $body = @{displayName=$name} | ConvertTo-Json -Compress
            $books = @(Invoke-MgGraphRequest -Method POST -Uri $endpoint -Body $body -ContentType 'application/json' -OutputType PSObject)
            $result.SetAttribute('status','created')
            $uri = $null
        } else {
            $response = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
            $books = $response.value
            $uri = $response.'@odata.nextLink'
        }
        foreach ($book in $books) {
            $href = [string]$book.links.oneNoteClientUrl.href
            if (!$book.displayName -or $href -notmatch '^onenote:https://') { continue }
            $entry = $document.CreateElement('Notebook')
            $entry.SetAttribute('name', [string]$book.displayName)
            $entry.SetAttribute('path', $href.Substring(8))
            if ($book.id) { $entry.SetAttribute('cloudNotebookId', [string]$book.id) }
            $null = $result.AppendChild($entry)
        }
    }
    if ($connect -and !$create) { Save-NotebookAccount }
    Write-Output $document.OuterXml
} catch {
    if ($_.Exception.Response.StatusCode -eq 401) { $failure = 'signIn' }
    if ($_.Exception.Response.StatusCode -eq 403) { $failure = 'denied' }
    if ($create -and $_.Exception.Response.StatusCode -eq 409) { $failure = 'conflict' }
    if ($create -and $_.Exception.Response.StatusCode -eq 400) { $failure = 'name' }
    if ($failure -eq 'signIn') {
        for ($cause = $_.Exception; $cause; $cause = $cause.InnerException) {
            if ($cause.Message -match '\b(AADSTS[0-9]{4,12})\b') { $failure = $matches[1]; break }
            if ($cause -is [Net.WebException] -or $cause.GetType().FullName -eq 'System.Net.Http.HttpRequestException') {
                $failure = 'network'; break
            }
        }
    }
    Write-Output ('<error code="' + $failure + '"/>')
}
