# Windows PowerShell loads Azure.Identity with Microsoft.Graph.Authentication.
# Use a system-browser credential explicitly so a hidden worker never needs a WAM window.
function Open-NotebookGraphSession($saved, [string[]]$scopes, [switch]$Connect, [switch]$AllowConsent) {
    $cancel = [Threading.CancellationToken]::None
    $options = [Azure.Identity.InteractiveBrowserCredentialOptions]::new()
    # The public client used by Microsoft Graph PowerShell.
    $options.ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
    $options.TenantId = 'common'
    $options.RedirectUri = [uri]'http://localhost'
    if ($options.PSObject.Properties['BrowserCustomization']) {
        $options.BrowserCustomization = [Azure.Identity.BrowserCustomizationOptions]::new()
        $options.BrowserCustomization.UseEmbeddedWebView = $false
    }
    $options.DisableAutomaticAuthentication = $true
    $options.TokenCachePersistenceOptions = [Azure.Identity.TokenCachePersistenceOptions]::new()
    $options.TokenCachePersistenceOptions.Name = 'MoreTabs.Notebooks'
    if (!$Connect) {
        $inputRecord = [IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes($saved.account.browserRecord))
        try { $options.AuthenticationRecord = [Azure.Identity.AuthenticationRecord]::Deserialize($inputRecord, $cancel) }
        finally { $inputRecord.Dispose() }
        $options.TenantId = [string]$saved.account.tenant
    }
    $credential = [Azure.Identity.InteractiveBrowserCredential]::new($options)
    $request = [Azure.Core.TokenRequestContext]::new([string[]]@($scopes | ForEach-Object { "https://graph.microsoft.com/$_" }), $null)
    $record = $options.AuthenticationRecord
    if ($Connect) { $record = $credential.Authenticate($request, $cancel) }
    try { $token = $credential.GetToken($request, $cancel) }
    catch [Azure.Identity.AuthenticationRequiredException] {
        if (!$AllowConsent) { throw }
        $record = $credential.Authenticate($request, $cancel)
        $token = $credential.GetToken($request, $cancel)
    }
    if (!$record.Username -or !$record.TenantId -or (!$Connect -and (
        $record.Username -ne $saved.account.name -or $record.TenantId -ne $saved.account.tenant -or
        $record.HomeAccountId -ne $options.AuthenticationRecord.HomeAccountId))) { throw 'The selected Microsoft account changed.' }
    $secure = ConvertTo-SecureString -String $token.Token -AsPlainText -Force
    $null = Connect-MgGraph -AccessToken $secure -NoWelcome
    $outputRecord = [IO.MemoryStream]::new()
    try {
        $record.Serialize($outputRecord, $cancel)
        # AuthenticationRecord contains account identifiers. Tokens stay in the SDK's protected cache.
        return @{ Account=$record.Username; TenantId=$record.TenantId; BrowserRecord=[Text.Encoding]::UTF8.GetString($outputRecord.ToArray()) }
    } finally { $outputRecord.Dispose() }
}
