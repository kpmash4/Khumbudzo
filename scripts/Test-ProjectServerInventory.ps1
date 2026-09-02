<#
.SYNOPSIS
    Read-only pre-migration check: connects to a Microsoft Project Server (PWA)
    instance, counts the projects it holds, and lists them.

.DESCRIPTION
    Run this against the OLD (source) Project Server before you migrate so you
    have a baseline of what must arrive on the NEW server. Nothing is written
    to the server; every call is a read.

    Three independent read paths are tried, because each one sees a slightly
    different slice of the data:

      * REST  (_api/ProjectServer/Projects)  Draft store via CSOM REST.
                                             Shows every project, published or not,
                                             including ones that are checked out.
                                             Project Server 2013 / 2016 / 2019 / SE.
      * OData (_api/ProjectData/Projects)    Reporting database. Shows PUBLISHED
                                             projects only. Needs the
                                             "Access Project Server Reporting Service"
                                             permission.
      * PSI   (_vti_bin/PSI/Project.asmx)    Classic SOAP ReadProjectList.
                                             Works back to Project Server 2010.

    If the counts differ between paths that is useful information on its own:
    projects that exist in REST/PSI but not in OData have never been published
    and will be missed by any migration approach that relies on the reporting
    database.

.PARAMETER PwaUrl
    Root URL of the PWA site, e.g. http://projectserver/pwa or https://epm.contoso.com/PWA

.PARAMETER Credential
    Optional PSCredential. If omitted the script uses the identity running
    PowerShell (Windows integrated auth), which is normal on-prem.

.PARAMETER Method
    Which read path(s) to use: All (default), Rest, OData, Psi.

.PARAMETER OutputCsv
    Optional path. When supplied the full project list is exported so you can
    diff it against the new server after migration.

.PARAMETER MppFolder
    Optional folder. If you also have loose .mpp schedule files on a share,
    point at the folder and they are counted (recursively) as well.

.PARAMETER SkipCertificateCheck
    Ignore TLS certificate errors (self-signed certs on an internal server).

.PARAMETER Online
    Treat the URL as Project Online (Microsoft 365). Detected automatically
    for https://<tenant>.sharepoint.com/... URLs, so this is rarely needed.
    Requires the PnP.PowerShell module; a browser sign-in window opens.

.PARAMETER ClientId
    Entra ID application (client) id used for the Project Online sign-in.

.PARAMETER TenantId
    Entra ID tenant id (GUID). Needed with -Thumbprint.

.PARAMETER Thumbprint
    Thumbprint of the app's certificate in the local certificate store.
    When given, the script signs in as the app with no browser prompt.

.PARAMETER Interactive
    Ignore -Thumbprint and sign in with a browser window as a user instead.
    Use this if the app-only sign-in gets 403 from _api/ProjectServer.

.PARAMETER SettingsFile
    JSON file with default values (SourcePwaUrl, ClientId, TenantId,
    Thumbprint, OutputCsv). Defaults to migration.settings.json next to the
    script. Command-line parameters always win over the file.

.PARAMETER PassThru
    Return the project objects to the pipeline in addition to printing the summary.

.EXAMPLE
    .\Test-ProjectServerInventory.ps1 -PwaUrl http://oldpwa/pwa

.EXAMPLE
    # Project Online source
    .\Test-ProjectServerInventory.ps1 -PwaUrl https://contoso.sharepoint.com/sites/pwa -ClientId 00000000-0000-0000-0000-000000000000

.EXAMPLE
    .\Test-ProjectServerInventory.ps1 -PwaUrl https://oldpwa.contoso.com/PWA `
        -Credential (Get-Credential CONTOSO\svc_migrate) `
        -OutputCsv C:\Migration\source-projects.csv -MppFolder \\fileserver\Schedules

.NOTES
    Tested syntax target: Windows PowerShell 5.1 (also runs on PowerShell 7).
    Run from a machine that can reach the PWA URL over HTTP(S).
#>
[CmdletBinding()]
param(
    # Defaults for most parameters come from migration.settings.json next to
    # this script (see -SettingsFile). Anything given here overrides the file.
    [string]$PwaUrl,

    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential = [System.Management.Automation.PSCredential]::Empty,

    [ValidateSet('All', 'Rest', 'OData', 'Psi')]
    [string]$Method = 'All',

    [string]$OutputCsv,

    [string]$MppFolder,

    [switch]$SkipCertificateCheck,

    # Project Online (https://<tenant>.sharepoint.com/sites/<pwa>) options.
    # Online mode is detected automatically from the URL; -Online forces it.
    [switch]$Online,
    [string]$ClientId,
    [string]$TenantId,
    [string]$Thumbprint,
    [switch]$Interactive,

    [string]$SettingsFile = (Join-Path $PSScriptRoot 'migration.settings.json'),

    [switch]$PassThru
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Settings file: fills in any parameter not given on the command line
# ---------------------------------------------------------------------------
if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
    $settings = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
    $map = @{ PwaUrl = 'SourcePwaUrl'; ClientId = 'ClientId'; TenantId = 'TenantId'; Thumbprint = 'Thumbprint'; OutputCsv = 'OutputCsv' }
    foreach ($param in $map.Keys) {
        if (-not $PSBoundParameters.ContainsKey($param)) {
            $key = $map[$param]
            if ($settings.PSObject.Properties[$key] -and "$($settings.$key)" -ne '') { Set-Variable -Name $param -Value ([string]$settings.$key) }
        }
    }
    Write-Verbose "Loaded defaults from $SettingsFile"
}
if (-not $PwaUrl) { throw "No PWA URL. Pass -PwaUrl, or set SourcePwaUrl in $SettingsFile." }

# ---------------------------------------------------------------------------
# Setup
# ---------------------------------------------------------------------------
$PwaUrl = $PwaUrl.TrimEnd('/')
$useDefaultCreds = ($Credential -eq $null -or $Credential -eq [System.Management.Automation.PSCredential]::Empty)

# ---- Project Online sign-in (Microsoft 365) --------------------------------
# On-prem servers accept Windows credentials. Project Online does not: it needs
# a Microsoft 365 sign-in, which we get from the PnP.PowerShell module and then
# pass to every call as a bearer token.
$isOnline = $Online -or ($PwaUrl -match '^https://[^/]+\.sharepoint\.(com|us|cn|de)(/|$)')
$script:BearerToken = $null
if ($isOnline) {
    Write-Host 'Project Online detected - signing in with Microsoft 365...' -ForegroundColor Cyan
    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
        throw "Project Online needs the PnP.PowerShell module. Install it once with:  Install-Module PnP.PowerShell -Scope CurrentUser   (then see README section 'Project Online')."
    }
    Import-Module PnP.PowerShell -ErrorAction Stop
    $connect = @{ Url = $PwaUrl; ReturnConnection = $true }
    if ($ClientId) { $connect['ClientId'] = $ClientId }
    if ($Thumbprint -and -not $Interactive) {
        # App sign-in with a certificate installed on this machine - no browser prompt.
        if (-not $TenantId) { throw 'Certificate sign-in needs -TenantId as well as -Thumbprint.' }
        $connect['Thumbprint'] = $Thumbprint
        $connect['Tenant']     = $TenantId
        Write-Host "  using certificate $Thumbprint (app $ClientId)"
    }
    else {
        $connect['Interactive'] = $true
        if ($TenantId) { $connect['Tenant'] = $TenantId }
        Write-Host '  a browser sign-in window will open'
    }
    $script:PnPConnection = Connect-PnPOnline @connect
    try {
        $script:BearerToken = Get-PnPAccessToken -ResourceTypeName SharePoint -Connection $script:PnPConnection
    }
    catch {
        throw "Signed in, but could not get a SharePoint access token: $($_.Exception.Message)"
    }
    if (-not $script:BearerToken) { throw 'Signed in, but the access token came back empty.' }

    # Show who we are and which permissions (scopes) the token carries. Project
    # Online needs Project.Read (or ProjectWebApp.FullControl) for the project
    # list and ProjectWebAppReporting.Read for the OData reporting feed.
    try {
        $payload = $script:BearerToken.Split('.')[1].Replace('-', '+').Replace('_', '/')
        switch ($payload.Length % 4) { 2 { $payload += '==' } 3 { $payload += '=' } }
        $claims = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json
        $who    = if ($claims.PSObject.Properties['upn']) { $claims.upn } elseif ($claims.PSObject.Properties['app_displayname']) { "app $($claims.app_displayname)" } else { 'unknown' }
        $scopes = if ($claims.PSObject.Properties['scp']) { $claims.scp } elseif ($claims.PSObject.Properties['roles']) { ($claims.roles -join ' ') + ' (app roles)' } else { '(none listed)' }
        Write-Host "  signed in as : $who"
        Write-Host "  token scopes : $scopes"
        if ($claims.PSObject.Properties['scp']) {
            if ($scopes -notmatch 'Project\.Read|Project\.Write|ProjectWebApp\.FullControl') {
                Write-Warning "The token has no Project.Read / ProjectWebApp.FullControl scope. The project list will come back EMPTY. Add the delegated SharePoint permission 'Project.Read' to app $ClientId in Entra ID (API permissions > SharePoint > Delegated), grant admin consent, then sign in again."
            }
            if ($scopes -notmatch 'ProjectWebAppReporting\.Read') {
                Write-Warning "The token has no ProjectWebAppReporting.Read scope. The OData reporting count will fail with 403. Add that delegated SharePoint permission to app $ClientId as well."
            }
        }
    }
    catch { Write-Verbose "Could not decode the access token: $($_.Exception.Message)" }
}

if ($SkipCertificateCheck) {
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
    }
}
# TLS 1.2 is required by most current servers; 5.1 does not enable it by default.
try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }

# Map of PROJ_TYPE / ProjectType integer -> label (from the ProjectData / PSI docs).
$projectTypeNames = @{
    0 = 'Project'
    1 = 'Template'
    2 = 'Proposal'
    3 = 'MasterProject'
    4 = 'InsertedProject'
    6 = 'SharePointTaskList'
}
function Get-ProjectTypeName([object]$Value) {
    if ($null -eq $Value -or "$Value" -eq '') { return 'Unknown' }
    $n = 0
    if ([int]::TryParse([string]$Value, [ref]$n) -and $projectTypeNames.ContainsKey($n)) { return $projectTypeNames[$n] }
    return "Unknown($Value)"
}

function Invoke-PwaRequest {
    <# Low-level GET/POST wrapper that applies credentials, cert options and common headers. #>
    param(
        [Parameter(Mandatory)] [string]$Uri,
        [string]$HttpMethod = 'GET',
        [hashtable]$Headers = @{},
        [string]$Body,
        [string]$ContentType,
        [switch]$Raw
    )
    $splat = @{
        Uri             = $Uri
        Method          = $HttpMethod
        Headers         = $Headers
        UseBasicParsing = $true
        TimeoutSec      = 120
    }
    if ($script:BearerToken) {
        # Project Online: bearer token from the Microsoft 365 sign-in.
        $h = @{} + $Headers
        $h['Authorization'] = "Bearer $($script:BearerToken)"
        $splat['Headers'] = $h
    }
    elseif ($useDefaultCreds) { $splat['UseDefaultCredentials'] = $true } else { $splat['Credential'] = $Credential }
    if ($Body)        { $splat['Body'] = $Body }
    if ($ContentType) { $splat['ContentType'] = $ContentType }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        if ($SkipCertificateCheck) { $splat['SkipCertificateCheck'] = $true }
        # PowerShell 7 refuses to send Windows credentials over plain http:// unless told to.
        # Windows PowerShell 5.1 has no such switch and just sends them.
        if ($Uri -like 'http://*') { $splat['AllowUnencryptedAuthentication'] = $true }
    }

    try {
        $response = Invoke-WebRequest @splat
    }
    catch {
        # Surface the server's own error text (SharePoint / Project Online put the reason in the body).
        $detail = ''
        try {
            if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $detail = $_.ErrorDetails.Message }
            elseif ($_.Exception.Response) {
                $stream = $_.Exception.Response.GetResponseStream()
                if ($stream) { $detail = (New-Object System.IO.StreamReader($stream)).ReadToEnd() }
            }
            if ($detail) {
                try {
                    $j = $detail | ConvertFrom-Json
                    if ($j.PSObject.Properties['error']) {
                        $e = $j.error
                        if ($e.PSObject.Properties['message']) { $detail = if ($e.message.PSObject.Properties['value']) { $e.message.value } else { "$($e.message)" } }
                        if ($e.PSObject.Properties['code']) { $detail = "$($e.code): $detail" }
                    }
                    elseif ($j.PSObject.Properties['odata.error']) { $detail = "$($j.'odata.error'.code): $($j.'odata.error'.message.value)" }
                }
                catch { }
                if ($detail.Length -gt 400) { $detail = $detail.Substring(0, 400) + '...' }
            }
        }
        catch { }
        $msg = $_.Exception.Message
        if ($detail) { $msg = "$msg Server said: $detail" }
        throw $msg
    }
    if ($Raw) { return $response }
    return $response.Content
}

function Write-OnlineHint {
    <# After a failed Project Online call made with the app certificate, say what to try next. #>
    if ($isOnline -and $Thumbprint -and -not $Interactive) {
        Write-Warning "This call was made as the APP (certificate sign-in). Project Online's project endpoints usually need a signed-in USER: re-run with -Interactive to sign in with a browser window."
    }
}

function Get-JsonPage {
    <#
      Reads one JSON page and normalises the two shapes SharePoint returns:
        odata=verbose     -> { d: { results: [...], __next: "..." } }
        odata=nometadata  -> { value: [...], "odata.nextLink": "..." }
    #>
    param([string]$Uri)
    $content = Invoke-PwaRequest -Uri $Uri -Headers @{ Accept = 'application/json;odata=verbose' }
    $json = $content | ConvertFrom-Json
    $items = @(); $next = $null
    if ($json.PSObject.Properties['d']) {
        if ($json.d.PSObject.Properties['results']) { $items = @($json.d.results) } else { $items = @($json.d) }
        if ($json.d.PSObject.Properties['__next']) { $next = $json.d.__next }
    }
    elseif ($json.PSObject.Properties['value']) {
        $items = @($json.value)
        if ($json.PSObject.Properties['odata.nextLink']) { $next = $json.'odata.nextLink' }
    }
    return [pscustomobject]@{ Items = $items; Next = $next }
}

function Get-AllJsonItems {
    param([string]$Uri)
    $all = New-Object System.Collections.Generic.List[object]
    $page = 0
    while ($Uri) {
        $page++
        Write-Verbose "  page $page : $Uri"
        $result = Get-JsonPage -Uri $Uri
        foreach ($i in $result.Items) { $all.Add($i) }
        $Uri = $result.Next
    }
    return $all
}

function Get-Prop([object]$Object, [string]$Name) {
    if ($null -ne $Object -and $Object.PSObject.Properties[$Name]) { return $Object.$Name }
    return $null
}
function ConvertTo-DateOrNull([object]$Value) {
    if ($null -eq $Value -or "$Value" -eq '') { return $null }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse([string]$Value, [ref]$d)) { return $d }
    # SharePoint sometimes uses "/Date(1234567890000)/"
    if ("$Value" -match '\/Date\((\d+)\)\/') { return [datetime]::new(1970,1,1,0,0,0,[DateTimeKind]::Utc).AddMilliseconds([double]$Matches[1]).ToLocalTime() }
    return $null
}

# ---------------------------------------------------------------------------
# 0. Pre-flight: can we reach the PWA site at all, and what version is it?
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host "=== Project Server pre-migration inventory ===" -ForegroundColor Cyan
Write-Host "PWA URL : $PwaUrl"
Write-Host ("Identity: {0}" -f $(if ($isOnline) { 'Microsoft 365 sign-in (Project Online)' } elseif ($useDefaultCreds) { "{0}\{1} (current Windows identity)" -f [Environment]::UserDomainName, [Environment]::UserName } else { $Credential.UserName }))
Write-Host ''

$serverVersion = 'unknown'
try {
    $web = Invoke-PwaRequest -Uri "$PwaUrl/_api/web" -Headers @{ Accept = 'application/json;odata=verbose' } -Raw
    $hdr = $web.Headers['MicrosoftSharePointTeamServices']
    if ($isOnline) { $serverVersion = 'Project Online (SharePoint Online)' }
    elseif ($hdr) {
        $serverVersion = "$hdr"
        switch -Regex ("$hdr") {
            '^14\.' { $serverVersion += ' (SharePoint/Project Server 2010)' }
            '^15\.' { $serverVersion += ' (SharePoint/Project Server 2013)' }
            '^16\.' { $serverVersion += ' (SharePoint/Project Server 2016 / 2019 / Subscription Edition)' }
        }
    }
    $webJson = $web.Content | ConvertFrom-Json
    $title = Get-Prop (Get-Prop $webJson 'd') 'Title'
    Write-Host ("Connected. Site title : {0}" -f $title) -ForegroundColor Green
    Write-Host ("           Server ver : {0}" -f $serverVersion)
}
catch {
    Write-Warning "Could not reach $PwaUrl/_api/web : $($_.Exception.Message)"
    Write-Warning "If this is Project Server 2010 the _api endpoints do not exist; only the PSI method will work."
}
Write-Host ''

# ---------------------------------------------------------------------------
# 1. REST (CSOM) - draft store, all projects
# ---------------------------------------------------------------------------
$restProjects = $null
if ($Method -in 'All', 'Rest') {
    Write-Host "[REST]  $PwaUrl/_api/ProjectServer/Projects" -ForegroundColor Yellow
    try {
        $items = Get-AllJsonItems -Uri "$PwaUrl/_api/ProjectServer/Projects"
        $restProjects = @(foreach ($p in $items) {
            [pscustomobject]@{
                Source          = 'REST'
                Id              = Get-Prop $p 'Id'
                Name            = Get-Prop $p 'Name'
                ProjectType     = Get-ProjectTypeName (Get-Prop $p 'ProjectType')
                ProjectTypeRaw  = Get-Prop $p 'ProjectType'
                Created         = ConvertTo-DateOrNull (Get-Prop $p 'CreatedDate')
                LastSaved       = ConvertTo-DateOrNull (Get-Prop $p 'LastSavedDate')
                LastPublished   = ConvertTo-DateOrNull (Get-Prop $p 'LastPublishedDate')
                IsCheckedOut    = [bool](Get-Prop $p 'IsCheckedOut')
                StartDate       = ConvertTo-DateOrNull (Get-Prop $p 'StartDate')
                FinishDate      = ConvertTo-DateOrNull (Get-Prop $p 'FinishDate')
                PercentComplete = Get-Prop $p 'PercentComplete'
                Owner           = $null
                WorkspaceUrl    = $null
            }
        })
        Write-Host ("        {0} project(s) found in the draft store" -f $restProjects.Count) -ForegroundColor Green
        if ($restProjects.Count -eq 0) {
            Write-Warning "The call worked but returned no projects. Open $PwaUrl/Projects.aspx (Project Center) in a browser as the same user: if projects are visible there, the token is missing the Project.Read scope (see the sign-in warnings above); if Project Center is empty too, the projects live on a different PWA site and the URL must change."
        }
    }
    catch {
        Write-Warning "REST read failed: $($_.Exception.Message)"
        Write-OnlineHint
        $restProjects = $null
    }
}

# ---------------------------------------------------------------------------
# 2. OData reporting - published projects only
# ---------------------------------------------------------------------------
$odataProjects = $null
if ($Method -in 'All', 'OData') {
    Write-Host "[OData] $PwaUrl/_api/ProjectData/Projects" -ForegroundColor Yellow
    try {
        $items = Get-AllJsonItems -Uri "$PwaUrl/_api/ProjectData/Projects"
        $odataProjects = @(foreach ($p in $items) {
            [pscustomobject]@{
                Source          = 'OData'
                Id              = Get-Prop $p 'ProjectId'
                Name            = Get-Prop $p 'ProjectName'
                ProjectType     = Get-ProjectTypeName (Get-Prop $p 'ProjectType')
                ProjectTypeRaw  = Get-Prop $p 'ProjectType'
                Created         = ConvertTo-DateOrNull (Get-Prop $p 'ProjectCreatedDate')
                LastSaved       = ConvertTo-DateOrNull (Get-Prop $p 'ProjectModifiedDate')
                LastPublished   = ConvertTo-DateOrNull (Get-Prop $p 'ProjectLastPublishedDate')
                IsCheckedOut    = $null
                StartDate       = ConvertTo-DateOrNull (Get-Prop $p 'ProjectStartDate')
                FinishDate      = ConvertTo-DateOrNull (Get-Prop $p 'ProjectFinishDate')
                PercentComplete = Get-Prop $p 'ProjectPercentCompleted'
                Owner           = Get-Prop $p 'ProjectOwnerName'
                WorkspaceUrl    = Get-Prop $p 'ProjectWorkspaceInternalUrl'
            }
        })
        Write-Host ("        {0} published project(s) found in the reporting store" -f $odataProjects.Count) -ForegroundColor Green
    }
    catch {
        Write-Warning "OData read failed: $($_.Exception.Message)"
        Write-OnlineHint
        Write-Warning "The account needs the 'Access Project Server Reporting Service' permission for this path."
        $odataProjects = $null
    }
}

# ---------------------------------------------------------------------------
# 3. PSI SOAP ReadProjectList - works on 2010 as well
# ---------------------------------------------------------------------------
$psiProjects = $null
if ($isOnline -and $Method -eq 'All') {
    Write-Host "[PSI]   skipped - not used for Project Online (REST and OData cover it)" -ForegroundColor DarkGray
}
elseif ($Method -in 'All', 'Psi') {
    $psiUri = "$PwaUrl/_vti_bin/PSI/Project.asmx"
    Write-Host "[PSI]   $psiUri (ReadProjectList)" -ForegroundColor Yellow
    $soap = @'
<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/">
  <soap:Body>
    <ReadProjectList xmlns="http://schemas.microsoft.com/office/project/server/webservices/Project/" />
  </soap:Body>
</soap:Envelope>
'@
    try {
        $content = Invoke-PwaRequest -Uri $psiUri -HttpMethod 'POST' -Body $soap -ContentType 'text/xml; charset=utf-8' `
            -Headers @{ SOAPAction = '"http://schemas.microsoft.com/office/project/server/webservices/Project/ReadProjectList"' }
        [xml]$xml = $content
        $rows = $xml.SelectNodes("//*[local-name()='Project' and local-name(..)='ProjectDataSet']")
        $psiProjects = @(foreach ($r in $rows) {
            $get = { param($n) $node = $r.SelectSingleNode("*[local-name()='$n']"); if ($node) { $node.InnerText } else { $null } }
            [pscustomobject]@{
                Source          = 'PSI'
                Id              = & $get 'PROJ_UID'
                Name            = & $get 'PROJ_NAME'
                ProjectType     = Get-ProjectTypeName (& $get 'PROJ_TYPE')
                ProjectTypeRaw  = & $get 'PROJ_TYPE'
                Created         = ConvertTo-DateOrNull (& $get 'CREATED_DATE')
                LastSaved       = ConvertTo-DateOrNull (& $get 'MOD_DATE')
                LastPublished   = ConvertTo-DateOrNull (& $get 'PROJ_LAST_PUB')
                IsCheckedOut    = [bool](& $get 'PROJ_CHECKOUTBY')
                StartDate       = $null
                FinishDate      = $null
                PercentComplete = $null
                Owner           = $null
                WorkspaceUrl    = $null
            }
        })
        Write-Host ("        {0} project(s) returned by ReadProjectList" -f $psiProjects.Count) -ForegroundColor Green
    }
    catch {
        Write-Warning "PSI read failed: $($_.Exception.Message)"
        $psiProjects = $null
    }
}

# ---------------------------------------------------------------------------
# 4. Optional: loose .mpp files on disk / a share
# ---------------------------------------------------------------------------
$mppFiles = $null
if ($MppFolder) {
    Write-Host "[Files] $MppFolder (*.mpp, recursive)" -ForegroundColor Yellow
    if (Test-Path -LiteralPath $MppFolder) {
        $mppFiles = @(Get-ChildItem -LiteralPath $MppFolder -Filter *.mpp -File -Recurse -ErrorAction SilentlyContinue)
        $sizeMb = [math]::Round((($mppFiles | Measure-Object Length -Sum).Sum / 1MB), 1)
        Write-Host ("        {0} .mpp file(s), {1} MB total" -f $mppFiles.Count, $sizeMb) -ForegroundColor Green
    }
    else {
        Write-Warning "Folder not found or not accessible: $MppFolder"
    }
}

# ---------------------------------------------------------------------------
# 5. Summary
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host "=== Summary ===" -ForegroundColor Cyan

# Pick the richest list as the "primary" one for the detail table.
$primary = $null
if ($restProjects -ne $null -and $restProjects.Count -gt 0)      { $primary = $restProjects }
elseif ($psiProjects -ne $null -and $psiProjects.Count -gt 0)    { $primary = $psiProjects }
elseif ($odataProjects -ne $null -and $odataProjects.Count -gt 0) { $primary = $odataProjects }

$summary = [ordered]@{}
if ($restProjects  -ne $null) { $summary['Draft store (REST) - all projects']          = $restProjects.Count }
if ($psiProjects   -ne $null) { $summary['Draft store (PSI ReadProjectList)']          = $psiProjects.Count }
if ($odataProjects -ne $null) { $summary['Reporting store (OData) - published only']   = $odataProjects.Count }
if ($mppFiles      -ne $null) { $summary['Loose .mpp files in folder']                 = $mppFiles.Count }

if ($primary -ne $null) {
    $byType = $primary | Group-Object ProjectType | Sort-Object Name
    foreach ($g in $byType) { $summary["  of which type = $($g.Name)"] = $g.Count }

    $neverPublished = @($primary | Where-Object { $_.LastPublished -eq $null })
    $checkedOut     = @($primary | Where-Object { $_.IsCheckedOut -eq $true })
    $summary['Never published (will NOT be in reporting/OData)'] = $neverPublished.Count
    $summary['Currently checked out (check in before migrating)'] = $checkedOut.Count
}

$summary.GetEnumerator() | ForEach-Object { "{0,-55} {1,6}" -f $_.Key, $_.Value } | Write-Host

# Cross-check: projects in draft store missing from reporting store
if ($restProjects -ne $null -and $odataProjects -ne $null) {
    $odataIds = @{}
    foreach ($o in $odataProjects) { if ($o.Id) { $odataIds["$($o.Id)".ToLower()] = $true } }
    $missing = @($restProjects | Where-Object { $_.Id -and -not $odataIds.ContainsKey("$($_.Id)".ToLower()) })
    if ($missing.Count -gt 0) {
        Write-Host ''
        Write-Host ("{0} project(s) exist in the draft store but not in the reporting store:" -f $missing.Count) -ForegroundColor Yellow
        $missing | Select-Object Name, ProjectType, LastSaved, IsCheckedOut | Format-Table -AutoSize | Out-String -Width 220 | Write-Host
    }
}

if ($primary -ne $null) {
    Write-Host ''
    Write-Host ("Project list (source: {0})" -f $primary[0].Source) -ForegroundColor Cyan
    $primary | Sort-Object Name |
        Select-Object Name, ProjectType, Created, LastSaved, LastPublished, IsCheckedOut, Owner |
        Format-Table -AutoSize | Out-String -Width 220 | Write-Host
}
else {
    Write-Warning "No projects were read by any method. Check the URL, permissions and the warnings above."
}

if ($mppFiles -ne $null -and $mppFiles.Count -gt 0) {
    Write-Host ''
    Write-Host "Loose .mpp files" -ForegroundColor Cyan
    $mppFiles | Select-Object Name, @{n='SizeKB';e={[math]::Round($_.Length/1KB)}}, LastWriteTime, DirectoryName |
        Format-Table -AutoSize | Out-String -Width 220 | Write-Host
}

# ---------------------------------------------------------------------------
# 6. Export
# ---------------------------------------------------------------------------
if ($OutputCsv) {
    $export = @()
    if ($restProjects)  { $export += $restProjects }
    if ($odataProjects) { $export += $odataProjects }
    if ($psiProjects)   { $export += $psiProjects }
    if ($mppFiles) {
        $export += $mppFiles | ForEach-Object {
            [pscustomobject]@{
                Source = 'MppFile'; Id = $null; Name = $_.Name; ProjectType = 'File'; ProjectTypeRaw = $null
                Created = $_.CreationTime; LastSaved = $_.LastWriteTime; LastPublished = $null; IsCheckedOut = $null
                StartDate = $null; FinishDate = $null; PercentComplete = $null; Owner = $null; WorkspaceUrl = $_.FullName
            }
        }
    }
    $dir = Split-Path -Parent $OutputCsv
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $export | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8
    Write-Host ''
    Write-Host ("Exported {0} row(s) to {1}" -f $export.Count, $OutputCsv) -ForegroundColor Green
}

if ($PassThru) {
    if ($primary) { $primary }
}
