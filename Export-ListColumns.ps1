<#
.SYNOPSIS
    Writes a SharePoint list's columns to "<List> columns.json" for the Nintex Converter.

.DESCRIPTION
    The converter binds each form card to the list's real columns (internal name, title, type, choices). Add the JSON file
    this script writes to the Nintex exports you convert (or drop it on the converter with them).

    Three ways to read the columns; none needs SharePoint admin rights, only read access to the list:

      1. -FromFile   (no modules, no sign-in in PowerShell)
         Open the address the script prints (-ShowUrl) in the browser where you're signed in to SharePoint, save the page
         (Ctrl+S) as an .xml file, then run the script with -FromFile on it.

      2. PnP.PowerShell, if it's installed and your organisation has an app registration for it (-ClientId).

      3. -Cookie     The FedAuth / rtFa cookie of your browser session (advanced; see the example).

      4. -ClientId -Thumbprint -TenantId   An app registration's certificate sign-in (app-only, no prompt). The
         certificate is found by its thumbprint in Cert:\CurrentUser\My or Cert:\LocalMachine\My. The app needs the
         SharePoint permission Sites.Read.All (or Sites.Selected with read on the site), application type, consented.
         Uses PnP.PowerShell when it's installed, otherwise signs in by itself (no modules needed).

.PARAMETER SiteUrl
    The list's site, e.g. https://<tenant>.sharepoint.com/sites/<site>

.PARAMETER List
    One or more list titles, e.g. "<List>". With -All, every list on the site that isn't hidden.

.PARAMETER ClientId
    The app registration's Application (client) id (set at the top of the script). With -Thumbprint and -TenantId: the
    app's certificate sign-in (the default). With -Interactive: PnP's interactive sign-in with that app.

.PARAMETER Thumbprint
    The thumbprint of the app's certificate, installed in Cert:\CurrentUser\My or Cert:\LocalMachine\My.

.PARAMETER TenantId
    The tenant's id (a GUID) or its domain (<tenant>.onmicrosoft.com).

.PARAMETER OutFolder
    Where the JSON files go (default: the current folder).

.EXAMPLE
    # Set SiteUrl, List, ClientId, Thumbprint and TenantId at the top of the script (the "EDIT THESE" block), then just:
    .\Export-ListColumns.ps1

.EXAMPLE
    # 1. No modules: print the address, open it in the browser, save it as <List>.xml, then convert it.
    .\Export-ListColumns.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -List "<List>" -ShowUrl
    .\Export-ListColumns.ps1 -List "<List>" -FromFile ".\<List>.xml"

.EXAMPLE
    # 2. PnP.PowerShell (2.x needs your organisation's app registration id).
    .\Export-ListColumns.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -List "<List 1>","<List 2>" -ClientId 00000000-0000-0000-0000-000000000000 -Interactive

.EXAMPLE
    # 4. The app registration's certificate (app-only).
    .\Export-ListColumns.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -List "<List>" `
        -ClientId 00000000-0000-0000-0000-000000000000 -Thumbprint 0123456789ABCDEF0123456789ABCDEF01234567 -TenantId 11111111-1111-1111-1111-111111111111

.EXAMPLE
    # Every list on the site.
    .\Export-ListColumns.ps1 -All

.EXAMPLE
    # 3. Your browser's session cookie (F12 › Application › Cookies › the site: copy FedAuth and rtFa).
    .\Export-ListColumns.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -List "<List>" -Cookie "FedAuth=...; rtFa=..."
#>
[CmdletBinding(DefaultParameterSetName = 'Cert')]
param(
    # ======================= EDIT THESE (used when the script is run with no parameters) =======================
    [string]   $SiteUrl    = 'https://<tenant>.sharepoint.com/sites/<site>',
    [string[]] $List       = @('<List>'),
    [Parameter(ParameterSetName = 'Pnp')]
    [Parameter(ParameterSetName = 'Cert')]
    [string]   $ClientId   = '00000000-0000-0000-0000-000000000000',
    [Parameter(ParameterSetName = 'Cert')]
    [string]   $Thumbprint = '0000000000000000000000000000000000000000',
    [Parameter(ParameterSetName = 'Cert')]
    [string]   $TenantId   = '00000000-0000-0000-0000-000000000000',
    # ===========================================================================================================

    [Parameter(ParameterSetName = 'Pnp')]
    [Parameter(ParameterSetName = 'Cookie')]
    [Parameter(ParameterSetName = 'Cert')]
    [switch] $All,

    # Sign in by itself even when PnP.PowerShell is installed (certificate sign-in only).
    [Parameter(ParameterSetName = 'Cert')]
    [switch] $NoPnp,

    # Interactive PnP sign-in (with -ClientId) instead of the certificate.
    [Parameter(ParameterSetName = 'Pnp', Mandatory)]
    [switch] $Interactive,

    [Parameter(ParameterSetName = 'Cookie', Mandatory)]
    [string] $Cookie,

    [Parameter(ParameterSetName = 'Url', Mandatory)]
    [switch] $ShowUrl,

    [Parameter(ParameterSetName = 'File', Mandatory)]
    [string[]] $FromFile,

    [string] $OutFolder = (Get-Location).Path
)

$ErrorActionPreference = 'Stop'
$select = 'InternalName,StaticName,Title,TypeAsString,Required,ReadOnlyField,RichText,Choices'
$filter = 'Hidden eq false'

function Get-FieldsUrl([string] $site, [string] $title) {
    $t = $title.Replace("'", "''")
    "$($site.TrimEnd('/'))/_api/web/lists/GetByTitle('$([uri]::EscapeDataString($t))')/fields?`$select=$select&`$filter=$([uri]::EscapeDataString($filter))&`$top=1000"
}

function Write-Columns([string] $title, [object[]] $fields) {
    $out = [ordered]@{
        list   = $title
        fields = @($fields | Where-Object { $_.InternalName } | ForEach-Object {
            [ordered]@{
                InternalName  = [string]$_.InternalName
                Title         = [string]$_.Title
                TypeAsString  = [string]$_.TypeAsString
                Choices       = @($_.Choices | Where-Object { $_ -ne $null } | ForEach-Object { [string]$_ })
                RichText      = [bool]$_.RichText
                Required      = [bool]$_.Required
                ReadOnlyField = [bool]$_.ReadOnlyField
            }
        })
    }
    if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
    $safe = ($title -replace '[\\/:*?"<>|]', '_')
    $path = Join-Path $OutFolder "$safe columns.json"
    $json = $out | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText($path, $json, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host ("{0}: {1} columns -> {2}" -f $title, $out.fields.Count, $path) -ForegroundColor Green
}

# A saved REST answer (Atom XML from the browser, or JSON) turned into field objects.
function Read-FieldsFile([string] $path) {
    $text = Get-Content -LiteralPath $path -Raw -Encoding UTF8
    if ($text.TrimStart().StartsWith('{')) {
        $j = $text | ConvertFrom-Json
        $items = if ($j.d.results) { $j.d.results } elseif ($j.value) { $j.value } elseif ($j.fields) { $j.fields } else { @() }
        return @($items | ForEach-Object {
            [pscustomobject]@{
                InternalName = $_.InternalName; Title = $_.Title; TypeAsString = $_.TypeAsString
                Choices = if ($_.Choices.results) { $_.Choices.results } else { $_.Choices }
                RichText = $_.RichText; Required = $_.Required; ReadOnlyField = $_.ReadOnlyField
            }
        })
    }
    [xml] $x = $text
    $ns = New-Object System.Xml.XmlNamespaceManager($x.NameTable)
    $ns.AddNamespace('a', 'http://www.w3.org/2005/Atom')
    $ns.AddNamespace('m', 'http://schemas.microsoft.com/ado/2007/08/dataservices/metadata')
    $ns.AddNamespace('d', 'http://schemas.microsoft.com/ado/2007/08/dataservices')
    $result = foreach ($p in $x.SelectNodes('//a:entry/a:content/m:properties', $ns)) {
        function V($n) { $node = $p.SelectSingleNode("d:$n", $ns); if ($node) { $node.InnerText } else { $null } }
        $choices = @($p.SelectNodes('d:Choices/d:element', $ns) | ForEach-Object { $_.InnerText })
        [pscustomobject]@{
            InternalName = V 'InternalName'; Title = V 'Title'; TypeAsString = V 'TypeAsString'; Choices = $choices
            RichText = (V 'RichText') -eq 'true'; Required = (V 'Required') -eq 'true'; ReadOnlyField = (V 'ReadOnlyField') -eq 'true'
        }
    }
    return @($result)
}

# The app's certificate by its thumbprint (current user's store, then the machine's).
function Get-AppCertificate([string] $thumb) {
    $t = ($thumb -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    foreach ($store in 'Cert:\CurrentUser\My', 'Cert:\LocalMachine\My') {
        $c = Get-ChildItem -Path $store -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $t } | Select-Object -First 1
        if ($c) {
            if (-not $c.HasPrivateKey) { throw "The certificate $t in $store has no private key: import the .pfx (with its key) for this user." }
            return $c
        }
    }
    throw "No certificate with thumbprint $t in Cert:\CurrentUser\My or Cert:\LocalMachine\My."
}

function ConvertTo-Base64Url([byte[]] $b) { [Convert]::ToBase64String($b).TrimEnd('=').Replace('+', '-').Replace('/', '_') }

# An app-only token for SharePoint, signed with the certificate (client assertion; no modules).
function Get-SharePointToken([string] $site, [string] $client, [string] $tenant, $cert) {
    $hostName = ([uri]$site).Host
    $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $aud = "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
    $header = @{ alg = 'RS256'; typ = 'JWT'; x5t = (ConvertTo-Base64Url $cert.GetCertHash()) } | ConvertTo-Json -Compress
    $claims = @{ aud = $aud; iss = $client; sub = $client; jti = [guid]::NewGuid().ToString(); nbf = $now - 60; exp = $now + 600 } | ConvertTo-Json -Compress
    $unsigned = (ConvertTo-Base64Url ([Text.Encoding]::UTF8.GetBytes($header))) + '.' + (ConvertTo-Base64Url ([Text.Encoding]::UTF8.GetBytes($claims)))
    $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
    if (-not $rsa) { throw 'The certificate has no RSA private key this account can use.' }
    $sig = $rsa.SignData([Text.Encoding]::UTF8.GetBytes($unsigned), [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $body = @{
        client_id             = $client
        scope                 = "https://$hostName/.default"
        grant_type            = 'client_credentials'
        client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
        client_assertion      = $unsigned + '.' + (ConvertTo-Base64Url $sig)
    }
    try { (Invoke-RestMethod -Method Post -Uri $aud -Body $body -ContentType 'application/x-www-form-urlencoded').access_token }
    catch {
        $detail = $_.ErrorDetails.Message
        throw "Sign-in with the app's certificate failed: $($_.Exception.Message) $detail"
    }
}

switch ($PSCmdlet.ParameterSetName) {
    'Url' {
        if (-not $List) { throw 'Give -List with the list title(s).' }
        foreach ($l in $List) {
            Write-Host "`n$l" -ForegroundColor Cyan
            Write-Host "  1. Open this in the browser where you're signed in to SharePoint:"
            Write-Host "     $(Get-FieldsUrl $SiteUrl $l)" -ForegroundColor Yellow
            Write-Host "  2. Save the page (Ctrl+S) as `"$l.xml`"."
            Write-Host "  3. Run: .\Export-ListColumns.ps1 -List `"$l`" -FromFile `".\$l.xml`""
        }
    }
    'File' {
        for ($i = 0; $i -lt $FromFile.Count; $i++) {
            $f = $FromFile[$i]
            $title = if ($List -and $List.Count -gt $i) { $List[$i] } else { [System.IO.Path]::GetFileNameWithoutExtension($f) }
            Write-Columns $title (Read-FieldsFile $f)
        }
    }
    'Cookie' {
        $headers = @{ Accept = 'application/json;odata=nometadata'; Cookie = $Cookie }
        $titles = if ($All) {
            (Invoke-RestMethod -Uri "$($SiteUrl.TrimEnd('/'))/_api/web/lists?`$select=Title&`$filter=Hidden eq false" -Headers $headers).value.Title
        } else { $List }
        if (-not $titles) { throw 'Give -List with the list title(s), or -All.' }
        foreach ($l in $titles) {
            try { Write-Columns $l (Invoke-RestMethod -Uri (Get-FieldsUrl $SiteUrl $l) -Headers $headers).value }
            catch { Write-Warning "${l}: $($_.Exception.Message)" }
        }
    }
    'Cert' {
        foreach ($pair in @(@('SiteUrl', $SiteUrl), @('ClientId', $ClientId), @('Thumbprint', $Thumbprint), @('TenantId', $TenantId))) {
            if (-not $pair[1] -or $pair[1] -match '^[0-]+$' -or $pair[1] -match '<') { throw "Set $($pair[0]) at the top of the script (or pass -$($pair[0]))." }
        }
        if ((-not $List -or ($List -join '') -match '<') -and -not $All) { throw 'Set $List at the top of the script, pass -List, or -All.' }
        if (-not $NoPnp -and (Get-Module -ListAvailable -Name PnP.PowerShell)) {
            Import-Module PnP.PowerShell
            Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Thumbprint (($Thumbprint -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()) -Tenant $TenantId
            $titles = if ($All) { (Get-PnPList | Where-Object { -not $_.Hidden }).Title } else { $List }
            if (-not $titles) { throw 'Give -List with the list title(s), or -All.' }
            foreach ($l in $titles) {
                try {
                    $fields = Get-PnPField -List $l | Where-Object { -not $_.Hidden }
                    Write-Columns $l @($fields | ForEach-Object {
                        [pscustomobject]@{
                            InternalName = $_.InternalName; Title = $_.Title; TypeAsString = $_.TypeAsString
                            Choices = $(if ($_.PSObject.Properties['Choices']) { $_.Choices } else { @() })
                            RichText = $(if ($_.PSObject.Properties['RichText']) { $_.RichText } else { $false })
                            Required = $_.Required; ReadOnlyField = $_.ReadOnlyField
                        }
                    })
                }
                catch { Write-Warning "${l}: $($_.Exception.Message)" }
            }
            break
        }
        $token = Get-SharePointToken $SiteUrl $ClientId $TenantId (Get-AppCertificate $Thumbprint)
        $headers = @{ Accept = 'application/json;odata=nometadata'; Authorization = "Bearer $token" }
        $titles = if ($All) {
            (Invoke-RestMethod -Uri "$($SiteUrl.TrimEnd('/'))/_api/web/lists?`$select=Title&`$filter=Hidden eq false" -Headers $headers).value.Title
        } else { $List }
        if (-not $titles) { throw 'Give -List with the list title(s), or -All.' }
        foreach ($l in $titles) {
            try { Write-Columns $l (Invoke-RestMethod -Uri (Get-FieldsUrl $SiteUrl $l) -Headers $headers).value }
            catch { Write-Warning "${l}: $($_.Exception.Message)" }
        }
    }
    'Pnp' {
        if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
            throw "PnP.PowerShell isn't installed. Use -ShowUrl / -FromFile instead (no modules or sign-in needed), or: Install-Module PnP.PowerShell -Scope CurrentUser"
        }
        Import-Module PnP.PowerShell
        if ($ClientId -and $ClientId -notmatch '^[0-]+$') { Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId }
        else { Connect-PnPOnline -Url $SiteUrl -Interactive }
        $titles = if ($All) { (Get-PnPList | Where-Object { -not $_.Hidden }).Title } else { $List }
        if (-not $titles) { throw 'Give -List with the list title(s), or -All.' }
        foreach ($l in $titles) {
            try {
                $fields = Get-PnPField -List $l | Where-Object { -not $_.Hidden }
                Write-Columns $l @($fields | ForEach-Object {
                    [pscustomobject]@{
                        InternalName = $_.InternalName; Title = $_.Title; TypeAsString = $_.TypeAsString
                        Choices = $(if ($_.PSObject.Properties['Choices']) { $_.Choices } else { @() })
                        RichText = $(if ($_.PSObject.Properties['RichText']) { $_.RichText } else { $false })
                        Required = $_.Required; ReadOnlyField = $_.ReadOnlyField
                    }
                })
            }
            catch { Write-Warning "${l}: $($_.Exception.Message)" }
        }
    }
}
