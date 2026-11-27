# Embedded in MoreTabs. The parent requests one operation and receives one UTF-8 XML document.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$WarningPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
$failure = 'service'

function Add-ResultElement($Parent, [string]$Name, [string]$Text) {
    $element = $document.CreateElement($Name)
    if ($Text) { $element.InnerText = $Text -replace '[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]', '' }
    $null = $Parent.AppendChild($element)
    return ,$element
}

function Get-BoundAccount($Context) {
    if (-not $Context.Account -or -not $Context.TenantId) { return }
    $identity = $Context.TenantId.ToLowerInvariant() + '|' + $Context.Account.ToLowerInvariant()
    $hash = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($identity))).Replace('-', '') }
    finally { $hash.Dispose() }
}

try {
    $failure = 'module'
    Import-Module Microsoft.Graph.Authentication -MinimumVersion 2.0 -ErrorAction Stop
    $failure = 'signIn'
    $operation = $env:MORETABS_STICKY_OPERATION
    if ($operation -notin 'list','read') { throw 'operation' }
    $context = Get-MgContext
    $signedIn = $context -and $context.AuthType -eq 'Delegated' -and
        $context.Environment -eq 'Global' -and $context.Scopes -contains 'ShortNotes.Read'
    if (-not $signedIn) {
        $null = Connect-MgGraph -Scopes 'ShortNotes.Read' -ContextScope CurrentUser -Environment Global -NoWelcome
        $context = Get-MgContext
    }
    $account = Get-BoundAccount $context
    if (-not $account -or $context.AuthType -ne 'Delegated' -or $context.Environment -ne 'Global' -or
        $context.Scopes -notcontains 'ShortNotes.Read') { throw 'signIn' }
    $document = New-Object Xml.XmlDocument
    $result = Add-ResultElement $document 'result'
    $result.SetAttribute('account', $account)
    $failure = 'service'
    if ($operation -eq 'list') {
        $uri = 'https://graph.microsoft.com/v1.0/me/notes?$select=id,subject&$orderby=lastModifiedDateTime%20desc&$top=100'
        $visited = New-Object 'System.Collections.Generic.HashSet[string]'
        while ($uri) {
            # Limit credential-bearing paging requests to the same Graph collection.
            $url = [Uri]$uri
            if ($url.Scheme -ne 'https' -or $url.Host -ne 'graph.microsoft.com' -or -not $url.IsDefaultPort -or
                $url.UserInfo -or $url.AbsolutePath -cne '/v1.0/me/notes' -or -not $visited.Add($uri)) { throw 'paging' }
            $response = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
            foreach ($note in $response.value) {
                if (-not $note.id) { continue }
                $entry = Add-ResultElement $result 'note' $note.subject
                $entry.SetAttribute('id', [string]$note.id)
            }
            $uri = $response.'@odata.nextLink'
        }
    } elseif ($operation -eq 'read') {
        if ($env:MORETABS_STICKY_OWNER -cne $account) { $failure = 'account'; throw 'account' }
        $id = $env:MORETABS_STICKY_NOTE
        if (-not $id -or $id -eq '.' -or $id -eq '..') { $failure = 'missing'; throw 'missing' }
        $uri = 'https://graph.microsoft.com/v1.0/me/notes/' + [Uri]::EscapeDataString($id) + '?$expand=attachments'
        $note = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
        if ($note.id -cne $id -or $note.isDeleted) { $failure = 'missing'; throw 'missing' }
        $null = Add-ResultElement $result 'title' $note.subject
        $body = Add-ResultElement $result 'body' $note.body.content
        $body.SetAttribute('type', [string]$note.body.contentType)
        foreach ($attachment in $note.attachments) {
            if ($attachment.isInline -and $attachment.contentType -in 'image/png','image/jpeg','image/gif','image/bmp') {
                $null = Add-ResultElement $result 'image' $attachment.contentBytes
            }
        }
    } else { throw 'operation' }
    [Console]::Write($document.OuterXml)
} catch {
    $status = $_.Exception.Response.StatusCode
    if ($status -eq 403) { $failure = 'denied' }
    if ($status -eq 404) { $failure = 'missing' }
    if ($status -eq 401) { $failure = 'signIn' }
    # Neither SDK diagnostics nor note contents belong in the UI or diagnostic output.
    [Console]::Write('<error code="' + $failure + '"/>')
}
