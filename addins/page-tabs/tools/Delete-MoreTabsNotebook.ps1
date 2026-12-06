# Embedded helper. Resolve a notebook before closing it. The separate write request
# accepts only the same account, drive item and revision returned by that resolution.
param(
    [string]$ProfileFolder = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MoreNotes\MoreTabs'),
    [string]$Operation = $env:MORETABS_NOTEBOOK_OPERATION
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = $WarningPreference = $InformationPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
$base = 'https://graph.microsoft.com/v1.0'
$fields = '?$select=id,eTag,package,folder,file,parentReference,remoteItem'

function Get-ItemAt($address) {
    try { Invoke-MgGraphRequest -Method GET -Uri ($address + $fields) -OutputType PSObject }
    catch { if ([int]$_.Exception.Response.StatusCode -notin 400,403,404) { throw } }
}
function Get-ShareItem([string]$href) {
    $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($href)).TrimEnd('=').Replace('+','-').Replace('/','_')
    Get-ItemAt "$base/shares/u!$encoded/driveItem"
}
function Resolve-DriveNotebook([uri]$target) {
    # A OneNote API ID and a drive item ID are different. Match the native URL
    # in the account's notebook catalog, then use its server-provided web link.
    $next = "$base/me/onenote/notebooks?" + '$select=id,links&$top=100'
    $visited = [Collections.Generic.HashSet[string]]::new()
    $web = $null
    $matched = $false
    while ($next -and !$matched) {
        $url = [uri]$next
        if ($url.Scheme -ne 'https' -or $url.Host -ne 'graph.microsoft.com' -or !$url.IsDefaultPort -or $url.UserInfo -or
            $url.AbsolutePath -notmatch '^/v1\.0/(me|users/[^/]+)/onenote/notebooks/?$' -or !$visited.Add($next)) { throw 'paging' }
        $batch = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject
        foreach ($book in $batch.value) {
            $client = [string]$book.links.oneNoteClientUrl.href
            if ($client -notmatch '^onenote:https://') { continue }
            $native = [uri]$client.Substring(8)
            if ($native.GetLeftPart([UriPartial]::Path).TrimEnd('/') -eq $target.GetLeftPart([UriPartial]::Path).TrimEnd('/') -and
                $native.Query -eq $target.Query) {
                if ($env:MORETABS_NOTEBOOK_GRAPHID -and $env:MORETABS_NOTEBOOK_GRAPHID -cne $book.id) { throw 'changed notebook' }
                $matched = $true
                $web = $book.links.oneNoteWebUrl.href
                break
            }
        }
        $next = $batch.'@odata.nextLink'
    }
    if ($env:MORETABS_NOTEBOOK_GRAPHID -and !$matched) { throw 'missing notebook' }
    if ($web) {
        $webUri = [uri]$web
        if ($webUri.Scheme -ne 'https' -or $webUri.UserInfo) { throw 'web link' }
        if ($webUri.Host -eq 'onedrive.live.com' -and $webUri.Query -match '(?:^\?|&)resid=([^&]+)') {
            $resource = [Uri]::EscapeDataString([uri]::UnescapeDataString($matches[1]))
            $candidate = Get-ItemAt "$base/me/drive/items/$resource"
            if ($candidate) { return $candidate }
        }
        $candidate = Get-ShareItem $web
        if ($candidate) { return $candidate }
    }
    # WebDAV URLs for personal OneDrive address a CID and an exact path.
    if ($target.Host -eq 'd.docs.live.net' -and $target.Segments.Count -ge 3 -and !$target.Query) {
        $cid = $target.Segments[1].TrimEnd('/')
        $drive = Invoke-MgGraphRequest -Method GET -Uri ($base + '/me/drive?$select=id,driveType') -OutputType PSObject
        if ($drive.driveType -eq 'personal' -and $drive.id -eq $cid) {
            $relative = ($target.Segments[2..($target.Segments.Count-1)] -join '').TrimEnd('/')
            return Get-ItemAt ($base + '/me/drive/root:/' + $relative)
        }
    }
    if ($target.Host -like '*.sharepoint.com' -and !$target.Query) {
        $root = Invoke-MgGraphRequest -Method GET -Uri ($base + '/me/drive/root?$select=webUrl') -OutputType PSObject
        if ($root.webUrl) {
            $rootUrl = [uri]($root.webUrl.TrimEnd('/') + '/')
            if ($rootUrl.IsBaseOf($target)) {
                $relative = $rootUrl.MakeRelativeUri($target).ToString().TrimEnd('/')
                if ($relative) { return Get-ItemAt ($base + '/me/drive/root:/' + $relative) }
            }
        }
    }
    # A notebook can also belong to another document library shared with this account.
    Get-ShareItem $target.AbsoluteUri
}

$failure = 'connect'
try {
    if ($Operation -notin 'resolve','recycle','permanent') { throw 'operation' }
    $binding = Join-Path $ProfileFolder 'notebook-account.xml'
    $saved = [xml][IO.File]::ReadAllText($binding)
    if ($saved.account.allowDelete -cne 'true') { $failure='permission'; throw 'disabled' }
    Import-Module Microsoft.Graph.Authentication -MinimumVersion 2.0
    $failure = 'permission'
    if ($saved.account.browserRecord) {
        if (!(Get-Command Open-NotebookGraphSession -CommandType Function -ErrorAction SilentlyContinue)) {
            . (Join-Path $PSScriptRoot 'NotebookGraphAuth.ps1')
        }
        $context = Open-NotebookGraphSession -saved $saved -scopes @('Notes.Read','Files.ReadWrite')
    } else { $failure = 'connect'; throw 'account' }
    if (!$context.Account -or $context.Account -ne $saved.account.name -or
        $context.TenantId -ne $saved.account.tenant) { throw 'account' }
    $failure = 'target'
    if ($Operation -eq 'resolve') {
        $target = [uri]$env:MORETABS_NOTEBOOK_PATH
        if (!$target.IsAbsoluteUri -or $target.Scheme -ne 'https' -or $target.UserInfo) { throw 'path' }
        $item = Resolve-DriveNotebook $target
        if ($item.remoteItem) { $item = $item.remoteItem }
        if (!$item.id -or !$item.parentReference.driveId) { throw 'notebook' }
        $driveId = $item.parentReference.driveId
        $itemId = $item.id
    } else {
        if ($context.Account -ne $env:MORETABS_NOTEBOOK_ACCOUNT -or $context.TenantId -ne $env:MORETABS_NOTEBOOK_TENANT) { throw 'changed account' }
        $driveId = $env:MORETABS_NOTEBOOK_DRIVE
        $itemId = $env:MORETABS_NOTEBOOK_ITEM
    }
    if (!$driveId -or !$itemId -or $driveId -in '.','..' -or $itemId -in '.','..') { throw 'identity' }
    $resource = "$base/drives/" + [uri]::EscapeDataString($driveId) + '/items/' + [uri]::EscapeDataString($itemId)
    $live = Get-ItemAt $resource
    if ($live.id -cne $itemId -or $live.parentReference.driveId -cne $driveId -or !$live.eTag) { throw 'notebook' }
    if ($live.package.type -ne 'oneNote') {
        # Some document libraries expose a native notebook as a folder with its own table of contents.
        if (!$live.folder -or $live.package) { throw 'notebook' }
        $toc = Get-ItemAt ($resource + ':/Open%20Notebook.onetoc2')
        if (!$toc.file -or $toc.parentReference.id -cne $itemId -or $toc.parentReference.driveId -cne $driveId) { throw 'notebook' }
    }
    $result = [xml]'<result/>'
    if ($Operation -eq 'resolve') {
        foreach ($pair in @{drive=$driveId;item=$itemId;tag=$live.eTag;account=$context.Account;tenant=$context.TenantId}.GetEnumerator()) {
            $result.DocumentElement.SetAttribute($pair.Key,[string]$pair.Value)
        }
    } else {
        if ($live.eTag -cne $env:MORETABS_NOTEBOOK_TAG) { throw 'changed revision' }
        $failure = 'permission'
        if (([xml][IO.File]::ReadAllText($binding)).OuterXml -cne $saved.OuterXml) { throw 'changed account or permission' }
        $failure = 'service'
        $headers = @{'If-Match'=$live.eTag}
        if ($Operation -eq 'recycle') { $null = Invoke-MgGraphRequest -Method DELETE -Uri $resource -Headers $headers }
        else { $null = Invoke-MgGraphRequest -Method POST -Uri ($resource + '/permanentDelete') -Headers $headers }
    }
    Write-Output $result.OuterXml
} catch {
    if ([int]$_.Exception.Response.StatusCode -in 401,403) { $failure = 'permission' }
    Write-Output ('<error code="' + $failure + '"/>')
}
