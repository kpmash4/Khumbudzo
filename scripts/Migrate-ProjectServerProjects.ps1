<#
.SYNOPSIS
    Moves projects from an old Microsoft Project Server (PWA) to a new
    on-premises Project Server, one project at a time.

.DESCRIPTION
    The script drives Microsoft Project Professional (COM automation) to
    carry each schedule across. It runs in phases:

      Export   Reads the list of projects on the SOURCE server, opens each
               one read-only in Project Professional and saves it as a
               local .mpp file in the work folder.
               Project Professional must be connected to the SOURCE PWA.

      Import   Opens every .mpp in the work folder, saves it into the
               TARGET server (Save As "<>\Name"), publishes it and checks
               it in. Any loose .mpp schedule files you copy into the work
               folder are imported the same way.
               Project Professional must be connected to the TARGET PWA.

      Compare  Reads the project list from both servers and reports what
               is on the source but not the target.

    Every project gets a row in migration-log.csv in the work folder, so
    you can re-run a phase and only the failed / not-yet-done items are
    processed again (use -Force to redo everything).

    WHAT MOVES: the schedule itself - tasks, durations, links, constraints,
    calendars embedded in the file, local resources and their assignments,
    baseline data, notes, local custom field values.

    WHAT DOES NOT MOVE with this method (configure it on the new server
    first, or use the database-attach migration for full fidelity):
    enterprise resource pool, enterprise custom fields and lookup tables,
    enterprise calendars, timesheets and actuals history, workflows,
    project site contents and documents, security groups.
    Enterprise resources are re-matched by NAME on import if the same
    resource exists in the new pool; otherwise they arrive as local
    resources on the project.

.PARAMETER Phase
    Export, Import, Compare.

.PARAMETER SourcePwaUrl
    Old server PWA URL, e.g. http://oldpwa/pwa. Needed for Export and Compare.

.PARAMETER TargetPwaUrl
    New server PWA URL, e.g. http://newpwa/pwa. Needed for Import and Compare.

.PARAMETER WorkFolder
    Where the .mpp files, manifest and log live. Default: .\ProjectMigration

.PARAMETER ProjectName
    One or more names (wildcards allowed) to limit the run, e.g. "Alpha*","Beta Upgrade".

.PARAMETER IncludeTemplates
    Also export enterprise templates (ProjectType 1). Off by default.

.PARAMETER NoPublish
    Import only saves and checks in; it does not publish.

.PARAMETER Force
    Redo items that the log already shows as successful, and overwrite
    existing .mpp files on export.

.PARAMETER SkipConnectionCheck
    Do not verify which PWA Project Professional is connected to before
    working. Only use this if the check misbehaves on your version.

.PARAMETER Hidden
    Run Project Professional without a visible window. Leave it visible
    for the first run so you can see and answer any dialog that pops up.

.PARAMETER Credential
    Account used for the REST/PSI calls that list projects. Defaults to the
    current Windows identity.

.PARAMETER SkipCertificateCheck
    Ignore TLS certificate errors on https PWA sites with self-signed certs.

.PARAMETER ClientId
    Entra ID application (client) id for the Microsoft 365 sign-in when the
    source or target is Project Online (https://<tenant>.sharepoint.com/...).
    Needs the PnP.PowerShell module. See README section "Project Online".

.EXAMPLE
    # Project Online source, on-prem target
    .\Migrate-ProjectServerProjects.ps1 -Phase Export -SourcePwaUrl https://contoso.sharepoint.com/sites/pwa -ClientId <app id> -WorkFolder D:\PSMigration

.EXAMPLE
    # Dry run: show what would be exported, touch nothing
    .\Migrate-ProjectServerProjects.ps1 -Phase Export -SourcePwaUrl http://oldpwa/pwa -WhatIf

.EXAMPLE
    # 1) On a workstation where Project Professional is connected to the OLD server
    .\Migrate-ProjectServerProjects.ps1 -Phase Export -SourcePwaUrl http://oldpwa/pwa -WorkFolder D:\PSMigration

    # 2) Switch Project Professional's account to the NEW server, then
    .\Migrate-ProjectServerProjects.ps1 -Phase Import -TargetPwaUrl http://newpwa/pwa -WorkFolder D:\PSMigration

    # 3) Check nothing was missed
    .\Migrate-ProjectServerProjects.ps1 -Phase Compare -SourcePwaUrl http://oldpwa/pwa -TargetPwaUrl http://newpwa/pwa

.NOTES
    Requirements
      * Windows PowerShell 5.1 (PowerShell 7 also works) on a Windows machine.
      * Microsoft Project Professional 2013 or later installed on that machine,
        with an account profile for each server (File > Info > Manage Accounts).
        Set the right account as default (or pick it when Project starts)
        before each phase.
      * The account running the script needs "Open project" on the source and
        "Save project to Project Server" + "Publish project" on the target.
      * Check in every project on the source before exporting. Checked-out
        projects are still exported (read-only copy) but may be stale.

    Recommended before the real run: run Test-ProjectServerInventory.ps1 on
    both servers and run this script with -WhatIf.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('Export', 'Import', 'Compare')]
    [string]$Phase,

    [string]$SourcePwaUrl,
    [string]$TargetPwaUrl,

    [string]$WorkFolder = (Join-Path (Get-Location) 'ProjectMigration'),

    [string[]]$ProjectName,

    [switch]$IncludeTemplates,
    [switch]$NoPublish,
    [switch]$Force,
    [switch]$SkipConnectionCheck,
    [switch]$Hidden,

    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential = [System.Management.Automation.PSCredential]::Empty,

    [switch]$SkipCertificateCheck,

    # Project Online sign-in. Online mode is detected from any *.sharepoint.com
    # URL. With -Thumbprint the app signs in with its certificate (no prompt);
    # otherwise a browser sign-in window opens. -Interactive forces the browser.
    [string]$ClientId,
    [string]$TenantId,
    [string]$Thumbprint,
    [switch]$Interactive,

    # Defaults for SourcePwaUrl, TargetPwaUrl, WorkFolder, ClientId, TenantId and
    # Thumbprint. Command-line parameters override the file.
    [string]$SettingsFile = (Join-Path $PSScriptRoot 'migration.settings.json')
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Settings file
# ---------------------------------------------------------------------------
if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
    $settings = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
    foreach ($key in 'SourcePwaUrl', 'TargetPwaUrl', 'WorkFolder', 'ClientId', 'TenantId', 'Thumbprint') {
        if (-not $PSBoundParameters.ContainsKey($key)) {
            if ($settings.PSObject.Properties[$key] -and "$($settings.$key)" -ne '') { Set-Variable -Name $key -Value ([string]$settings.$key) }
        }
    }
    Write-Verbose "Loaded defaults from $SettingsFile"
}

# ---------------------------------------------------------------------------
# Parameter validation
# ---------------------------------------------------------------------------
if ($Phase -in 'Export', 'Compare' -and -not $SourcePwaUrl) { throw "No source PWA URL for phase $Phase. Pass -SourcePwaUrl or set SourcePwaUrl in $SettingsFile." }
if ($Phase -in 'Import', 'Compare' -and -not $TargetPwaUrl) { throw "No target PWA URL for phase $Phase. Pass -TargetPwaUrl or fill in TargetPwaUrl in $SettingsFile (the new on-prem PWA address)." }
if ($SourcePwaUrl) { $SourcePwaUrl = $SourcePwaUrl.TrimEnd('/') }
if ($TargetPwaUrl) { $TargetPwaUrl = $TargetPwaUrl.TrimEnd('/') }

$useDefaultCreds = ($Credential -eq $null -or $Credential -eq [System.Management.Automation.PSCredential]::Empty)

if ($SkipCertificateCheck -and $PSVersionTable.PSVersion.Major -lt 6) {
    [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
}
try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }

# ---- Project Online sign-in (Microsoft 365) --------------------------------
# Windows credentials work for on-prem servers only. For a *.sharepoint.com
# URL we sign in through PnP.PowerShell and send a bearer token instead.
# Tokens are kept per host so source and target can be different kinds.
$script:BearerTokens = @{}
function Test-OnlineUrl([string]$Url) { return ($Url -match '^https://[^/]+\.sharepoint\.(com|us|cn|de)(/|$)') }
function Connect-ProjectOnline([string]$PwaUrl) {
    $pwaHost = ([uri]$PwaUrl).Host.ToLowerInvariant()
    if ($script:BearerTokens.ContainsKey($pwaHost)) { return }
    Write-Host "Project Online detected ($pwaHost) - signing in with Microsoft 365..." -ForegroundColor Cyan
    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
        throw "Project Online needs the PnP.PowerShell module. Install it once with:  Install-Module PnP.PowerShell -Scope CurrentUser   (then see README section 'Project Online')."
    }
    Import-Module PnP.PowerShell -ErrorAction Stop
    $connect = @{ Url = $PwaUrl; ReturnConnection = $true }
    if ($ClientId) { $connect['ClientId'] = $ClientId }
    if ($Thumbprint -and -not $Interactive) {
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
    $conn = Connect-PnPOnline @connect
    $token = Get-PnPAccessToken -ResourceTypeName SharePoint -Connection $conn
    if (-not $token) { throw 'Signed in, but the SharePoint access token came back empty.' }
    try {
        $payload = $token.Split('.')[1].Replace('-', '+').Replace('_', '/')
        switch ($payload.Length % 4) { 2 { $payload += '==' } 3 { $payload += '=' } }
        $claims = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json
        $who    = if ($claims.PSObject.Properties['upn']) { $claims.upn } else { "app $ClientId" }
        $scopes = if ($claims.PSObject.Properties['scp']) { $claims.scp } else { '(app roles)' }
        Write-Host "  signed in as : $who"
        Write-Host "  token scopes : $scopes"
        if ($claims.PSObject.Properties['scp'] -and $scopes -notmatch 'Project\.Read|Project\.Write|ProjectWebApp\.FullControl') {
            Write-Warning "The token has no Project.Read scope, so the project list will be EMPTY. Add the delegated SharePoint permission 'Project.Read' to app $ClientId in Entra ID and grant admin consent."
        }
    }
    catch { Write-Verbose "Could not decode the access token: $($_.Exception.Message)" }
    $script:BearerTokens[$pwaHost] = $token
}
foreach ($u in @($SourcePwaUrl, $TargetPwaUrl)) {
    if ($u -and (Test-OnlineUrl $u)) { Connect-ProjectOnline $u }
}

if (-not (Test-Path -LiteralPath $WorkFolder)) { New-Item -ItemType Directory -Path $WorkFolder -Force | Out-Null }
$WorkFolder   = (Resolve-Path -LiteralPath $WorkFolder).Path
$LogPath      = Join-Path $WorkFolder 'migration-log.csv'
$ManifestPath = Join-Path $WorkFolder 'export-manifest.csv'

# Project Professional constants
$pjDoNotSave = 0
$pjProjectTypeTemplate = 1

# ---------------------------------------------------------------------------
# Logging / state
# ---------------------------------------------------------------------------
function Write-MigrationLog {
    param([string]$LogPhase, [string]$Project, [string]$Status, [string]$Message = '', [string]$File = '')
    $row = [pscustomobject]@{
        Time    = (Get-Date).ToString('s')
        Phase   = $LogPhase
        Project = $Project
        Status  = $Status
        File    = $File
        Message = ($Message -replace '[\r\n]+', ' ')
    }
    if (-not $WhatIfPreference) { $row | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Append -Encoding UTF8 }
    $color = switch ($Status) { 'Success' { 'Green' } 'Skipped' { 'DarkGray' } 'Failed' { 'Red' } default { 'Yellow' } }
    Write-Host ("  [{0,-8}] {1}{2}" -f $Status, $Project, $(if ($Message) { " - $Message" } else { '' })) -ForegroundColor $color
}

function Get-CompletedSet {
    <# Names already logged as Success for the given phase (for resume). #>
    param([string]$LogPhase)
    $set = @{}
    if (Test-Path -LiteralPath $LogPath) {
        foreach ($r in (Import-Csv -LiteralPath $LogPath)) {
            if ($r.Phase -eq $LogPhase -and $r.Status -eq 'Success') { $set[$r.Project.ToLowerInvariant()] = $true }
        }
    }
    return $set
}

function Get-SafeFileName([string]$Name) {
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() -join ''
    $safe = $Name -replace ("[{0}]" -f [regex]::Escape($invalid)), '_'
    return $safe.Trim().TrimEnd('.')
}

function Test-NameMatch([string]$Name) {
    if (-not $ProjectName) { return $true }
    foreach ($pattern in $ProjectName) { if ($Name -like $pattern) { return $true } }
    return $false
}

# ---------------------------------------------------------------------------
# PWA read helpers (same approach as Test-ProjectServerInventory.ps1)
# ---------------------------------------------------------------------------
function Invoke-PwaRequest {
    param([Parameter(Mandatory)][string]$Uri, [string]$HttpMethod = 'GET', [hashtable]$Headers = @{}, [string]$Body, [string]$ContentType)
    $splat = @{ Uri = $Uri; Method = $HttpMethod; Headers = $Headers; UseBasicParsing = $true; TimeoutSec = 120 }
    $uriHost = ([uri]$Uri).Host.ToLowerInvariant()
    if ($script:BearerTokens.ContainsKey($uriHost)) {
        $h = @{} + $Headers
        $h['Authorization'] = "Bearer $($script:BearerTokens[$uriHost])"
        $splat['Headers'] = $h
    }
    elseif ($useDefaultCreds) { $splat['UseDefaultCredentials'] = $true } else { $splat['Credential'] = $Credential }
    if ($Body)        { $splat['Body'] = $Body }
    if ($ContentType) { $splat['ContentType'] = $ContentType }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        if ($SkipCertificateCheck) { $splat['SkipCertificateCheck'] = $true }
        if ($Uri -like 'http://*') { $splat['AllowUnencryptedAuthentication'] = $true }
    }
    try {
        return (Invoke-WebRequest @splat).Content
    }
    catch {
        # Include the server's own error text so a 400/403 explains itself.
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
                }
                catch { }
                if ($detail.Length -gt 400) { $detail = $detail.Substring(0, 400) + '...' }
            }
        }
        catch { }
        $msg = $_.Exception.Message
        if ($detail) { $msg = "$msg Server said: $detail" }
        if ((Test-OnlineUrl $Uri) -and $Thumbprint -and -not $Interactive) {
            $msg += " (This call used the app certificate. Project Online's project endpoints usually need a signed-in user: re-run with -Interactive.)"
        }
        throw $msg
    }
}

function Get-Prop([object]$Object, [string]$Name) {
    if ($null -ne $Object -and $Object.PSObject.Properties[$Name]) { return $Object.$Name }
    return $null
}

function Get-PwaProjectList {
    <#
      Returns Name / Id / ProjectType / IsCheckedOut for every project on a PWA.
      Tries CSOM REST (2013+) first, then PSI ReadProjectList (2010+).
    #>
    param([Parameter(Mandatory)][string]$PwaUrl)

    $list = New-Object System.Collections.Generic.List[object]
    try {
        $uri = "$PwaUrl/_api/ProjectServer/Projects"
        while ($uri) {
            $json = (Invoke-PwaRequest -Uri $uri -Headers @{ Accept = 'application/json;odata=verbose' }) | ConvertFrom-Json
            $items = @(); $next = $null
            if ($json.PSObject.Properties['d']) {
                $items = @($json.d.results)
                if ($json.d.PSObject.Properties['__next']) { $next = $json.d.__next }
            }
            elseif ($json.PSObject.Properties['value']) {
                $items = @($json.value)
                if ($json.PSObject.Properties['odata.nextLink']) { $next = $json.'odata.nextLink' }
            }
            foreach ($p in $items) {
                $list.Add([pscustomobject]@{
                    Name         = Get-Prop $p 'Name'
                    Id           = Get-Prop $p 'Id'
                    ProjectType  = [int](Get-Prop $p 'ProjectType')
                    IsCheckedOut = [bool](Get-Prop $p 'IsCheckedOut')
                })
            }
            $uri = $next
        }
        Write-Verbose "REST list from $PwaUrl : $($list.Count) project(s)"
        return $list.ToArray()
    }
    catch {
        if (Test-OnlineUrl $PwaUrl) { throw "Could not list projects on $PwaUrl : $($_.Exception.Message)" }
        Write-Verbose "REST list failed on $PwaUrl ($($_.Exception.Message)); trying PSI."
    }

    $soap = @'
<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/">
  <soap:Body>
    <ReadProjectList xmlns="http://schemas.microsoft.com/office/project/server/webservices/Project/" />
  </soap:Body>
</soap:Envelope>
'@
    $content = Invoke-PwaRequest -Uri "$PwaUrl/_vti_bin/PSI/Project.asmx" -HttpMethod POST -Body $soap -ContentType 'text/xml; charset=utf-8' `
        -Headers @{ SOAPAction = '"http://schemas.microsoft.com/office/project/server/webservices/Project/ReadProjectList"' }
    [xml]$xml = $content
    foreach ($r in $xml.SelectNodes("//*[local-name()='Project' and local-name(..)='ProjectDataSet']")) {
        $get = { param($n) $node = $r.SelectSingleNode("*[local-name()='$n']"); if ($node) { $node.InnerText } else { $null } }
        $t = 0; [void][int]::TryParse([string](& $get 'PROJ_TYPE'), [ref]$t)
        $list.Add([pscustomobject]@{
            Name         = & $get 'PROJ_NAME'
            Id           = & $get 'PROJ_UID'
            ProjectType  = $t
            IsCheckedOut = [bool](& $get 'PROJ_CHECKOUTBY')
        })
    }
    Write-Verbose "PSI list from $PwaUrl : $($list.Count) project(s)"
    return $list.ToArray()
}

# ---------------------------------------------------------------------------
# Project Professional helpers
# ---------------------------------------------------------------------------
function Start-ProjectPro {
    Write-Host 'Starting Microsoft Project Professional...' -ForegroundColor Cyan
    try {
        $app = New-Object -ComObject 'MSProject.Application'
    }
    catch {
        throw "Could not start Microsoft Project (COM 'MSProject.Application'). Project Professional must be installed on this machine and the script must run on Windows. $($_.Exception.Message)"
    }
    $app.Visible = (-not $Hidden)
    $app.DisplayAlerts = $false
    try { $app.ScreenUpdating = $false } catch { }
    return $app
}

function Stop-ProjectPro($app) {
    if ($null -eq $app) { return }
    try { $app.Quit($pjDoNotSave) } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

function Get-UrlHost([string]$Url) {
    try { return ([uri]$Url).Host.ToLowerInvariant() } catch { return $Url.ToLowerInvariant() }
}

function Get-ConnectedPwaUrl($app) {
    <# Best effort: which PWA is Project Professional connected to right now? #>
    try {
        foreach ($profile in $app.Profiles) {
            # PjProfileType: 0 = computer (no server), 1 = Project Server
            if ($profile.Type -eq 1 -and $profile.ConnectionState -eq 1) { return [string]$profile.Server }
        }
    }
    catch { Write-Verbose "Profiles collection not available: $($_.Exception.Message)" }
    return $null
}

function Assert-ProjectConnection($app, [string]$ExpectedUrl, [string]$Role) {
    if ($SkipConnectionCheck) { return }
    $connected = Get-ConnectedPwaUrl $app
    if (-not $connected) {
        Write-Warning "Could not determine which PWA Project Professional is connected to. Make sure it is the $Role server ($ExpectedUrl) before continuing."
        Write-Warning "Re-run with -SkipConnectionCheck to silence this, or press Ctrl+C now to abort."
        return
    }
    if ((Get-UrlHost $connected) -ne (Get-UrlHost $ExpectedUrl)) {
        throw "Project Professional is connected to '$connected' but this phase needs the $Role server '$ExpectedUrl'. In Project go to File > Info > Manage Accounts, make the $Role account the default (or choose it at start-up), close Project and re-run."
    }
    Write-Host "Project Professional is connected to $connected" -ForegroundColor Green
}

function Close-ActiveProject($app, [bool]$CheckIn) {
    try { $app.FileCloseEx($pjDoNotSave, $CheckIn) } catch { try { $app.FileCloseEx($pjDoNotSave) } catch { } }
}

# ===========================================================================
# PHASE: Export
# ===========================================================================
function Invoke-ExportPhase {
    Write-Host ''
    Write-Host "=== Export from $SourcePwaUrl to $WorkFolder ===" -ForegroundColor Cyan

    $projects = @(Get-PwaProjectList -PwaUrl $SourcePwaUrl)
    Write-Host ("Source server lists {0} project(s)." -f $projects.Count)

    $done = if ($Force) { @{} } else { Get-CompletedSet 'Export' }
    $queue = @()
    foreach ($p in ($projects | Sort-Object Name)) {
        if (-not (Test-NameMatch $p.Name)) { continue }
        if ($p.ProjectType -eq $pjProjectTypeTemplate -and -not $IncludeTemplates) {
            Write-MigrationLog 'Export' $p.Name 'Skipped' 'Template (use -IncludeTemplates)'; continue
        }
        if ($p.ProjectType -notin 0, 1, 3) {
            Write-MigrationLog 'Export' $p.Name 'Skipped' "ProjectType $($p.ProjectType) is not a standalone schedule"; continue
        }
        if ($done.ContainsKey($p.Name.ToLowerInvariant())) {
            Write-MigrationLog 'Export' $p.Name 'Skipped' 'Already exported (log). Use -Force to redo.'; continue
        }
        $queue += $p
    }
    Write-Host ("{0} project(s) to export." -f $queue.Count)
    if ($queue.Count -eq 0) { return }

    if ($WhatIfPreference) {
        foreach ($p in $queue) { Write-Host ("  WhatIf: would export '{0}' to {1}.mpp" -f $p.Name, (Get-SafeFileName $p.Name)) }
        return
    }

    $app = Start-ProjectPro
    try {
        Assert-ProjectConnection $app $SourcePwaUrl 'source'

        $manifest = @()
        if (Test-Path -LiteralPath $ManifestPath) { $manifest = @(Import-Csv -LiteralPath $ManifestPath) }

        $i = 0
        foreach ($p in $queue) {
            $i++
            Write-Progress -Activity 'Exporting projects' -Status $p.Name -PercentComplete ([int](100 * $i / $queue.Count))
            $file = Join-Path $WorkFolder ((Get-SafeFileName $p.Name) + '.mpp')

            if ((Test-Path -LiteralPath $file) -and -not $Force) {
                Write-MigrationLog 'Export' $p.Name 'Skipped' 'File already exists (use -Force to overwrite)' $file
                continue
            }
            if (-not $PSCmdlet.ShouldProcess($p.Name, 'Export to .mpp')) { continue }

            try {
                # "<>\" prefix = enterprise project on the connected server. ReadOnly = $true so nothing is checked out.
                [void]$app.FileOpenEx("<>\$($p.Name)", $true)
                if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
                [void]$app.FileSaveAs($file)
                Close-ActiveProject $app $false

                if (-not (Test-Path -LiteralPath $file)) { throw 'Project reported success but the .mpp file was not written.' }
                $note = if ($p.IsCheckedOut) { 'Exported (project was CHECKED OUT on source - copy may be stale)' } else { '' }
                Write-MigrationLog 'Export' $p.Name 'Success' $note $file

                $manifest = @($manifest | Where-Object { $_.File -ne (Split-Path -Leaf $file) })
                $manifest += [pscustomobject]@{ Name = $p.Name; Id = $p.Id; File = (Split-Path -Leaf $file); ProjectType = $p.ProjectType; ExportedAt = (Get-Date).ToString('s') }
                $manifest | Export-Csv -LiteralPath $ManifestPath -NoTypeInformation -Encoding UTF8
            }
            catch {
                Write-MigrationLog 'Export' $p.Name 'Failed' $_.Exception.Message $file
                Close-ActiveProject $app $false
            }
        }
        Write-Progress -Activity 'Exporting projects' -Completed
    }
    finally {
        Stop-ProjectPro $app
    }
}

# ===========================================================================
# PHASE: Import
# ===========================================================================
function Invoke-ImportPhase {
    Write-Host ''
    Write-Host "=== Import from $WorkFolder to $TargetPwaUrl ===" -ForegroundColor Cyan

    $files = @(Get-ChildItem -LiteralPath $WorkFolder -Filter *.mpp -File | Sort-Object Name)
    Write-Host ("{0} .mpp file(s) in the work folder." -f $files.Count)
    if ($files.Count -eq 0) { return }

    # Original names from the export manifest (file names may have been sanitised)
    $nameByFile = @{}
    if (Test-Path -LiteralPath $ManifestPath) {
        foreach ($m in (Import-Csv -LiteralPath $ManifestPath)) { $nameByFile[$m.File.ToLowerInvariant()] = $m.Name }
    }

    $existing = @{}
    try {
        foreach ($t in (Get-PwaProjectList -PwaUrl $TargetPwaUrl)) { $existing[$t.Name.ToLowerInvariant()] = $true }
        Write-Host ("Target server already holds {0} project(s)." -f $existing.Count)
    }
    catch {
        Write-Warning "Could not list projects on the target ($($_.Exception.Message)). Duplicate-name detection is off."
    }

    $done = if ($Force) { @{} } else { Get-CompletedSet 'Import' }
    $queue = @()
    foreach ($f in $files) {
        $name = $nameByFile[$f.Name.ToLowerInvariant()]
        if (-not $name) { $name = [System.IO.Path]::GetFileNameWithoutExtension($f.Name) }
        if (-not (Test-NameMatch $name)) { continue }
        if ($done.ContainsKey($name.ToLowerInvariant())) {
            Write-MigrationLog 'Import' $name 'Skipped' 'Already imported (log). Use -Force to redo.' $f.FullName; continue
        }
        if ($existing.ContainsKey($name.ToLowerInvariant())) {
            Write-MigrationLog 'Import' $name 'Skipped' 'A project with this name already exists on the target' $f.FullName; continue
        }
        $queue += [pscustomobject]@{ Name = $name; File = $f.FullName }
    }
    Write-Host ("{0} project(s) to import." -f $queue.Count)
    if ($queue.Count -eq 0) { return }

    if ($WhatIfPreference) {
        foreach ($q in $queue) { Write-Host ("  WhatIf: would import {0} as '{1}'{2}" -f (Split-Path -Leaf $q.File), $q.Name, $(if ($NoPublish) { '' } else { ' and publish' })) }
        return
    }

    $app = Start-ProjectPro
    try {
        Assert-ProjectConnection $app $TargetPwaUrl 'target'

        $i = 0
        foreach ($q in $queue) {
            $i++
            Write-Progress -Activity 'Importing projects' -Status $q.Name -PercentComplete ([int](100 * $i / $queue.Count))
            if (-not $PSCmdlet.ShouldProcess($q.Name, 'Import into target Project Server')) { continue }

            try {
                [void]$app.FileOpenEx($q.File)
                # Save the local file into the connected server under the original name.
                [void]$app.FileSaveAs("<>\$($q.Name)")

                $msg = 'Saved'
                if (-not $NoPublish) {
                    try { [void]$app.Publish($true); $msg = 'Saved and published' }
                    catch { $msg = "Saved, but publish failed: $($_.Exception.Message)" }
                }
                Close-ActiveProject $app $true   # check in
                Write-MigrationLog 'Import' $q.Name 'Success' $msg $q.File
            }
            catch {
                Write-MigrationLog 'Import' $q.Name 'Failed' $_.Exception.Message $q.File
                Close-ActiveProject $app $false
            }
        }
        Write-Progress -Activity 'Importing projects' -Completed
    }
    finally {
        Stop-ProjectPro $app
    }
}

# ===========================================================================
# PHASE: Compare
# ===========================================================================
function Invoke-ComparePhase {
    Write-Host ''
    Write-Host "=== Compare $SourcePwaUrl  ->  $TargetPwaUrl ===" -ForegroundColor Cyan

    $src = @(Get-PwaProjectList -PwaUrl $SourcePwaUrl)
    $tgt = @(Get-PwaProjectList -PwaUrl $TargetPwaUrl)
    $tgtNames = @{}
    foreach ($t in $tgt) { $tgtNames[$t.Name.ToLowerInvariant()] = $true }
    $srcNames = @{}
    foreach ($s in $src) { $srcNames[$s.Name.ToLowerInvariant()] = $true }

    $considered = @($src | Where-Object { (Test-NameMatch $_.Name) -and ($IncludeTemplates -or $_.ProjectType -ne $pjProjectTypeTemplate) })
    $missing = @($considered | Where-Object { -not $tgtNames.ContainsKey($_.Name.ToLowerInvariant()) })
    $extra   = @($tgt | Where-Object { -not $srcNames.ContainsKey($_.Name.ToLowerInvariant()) })

    "{0,-45} {1,6}" -f 'Projects on source (after filters)', $considered.Count | Write-Host
    "{0,-45} {1,6}" -f 'Projects on target', $tgt.Count | Write-Host
    "{0,-45} {1,6}" -f 'On source but NOT on target', $missing.Count | Write-Host
    "{0,-45} {1,6}" -f 'On target but not on source', $extra.Count | Write-Host

    if ($missing.Count -gt 0) {
        Write-Host ''
        Write-Host 'Missing on target:' -ForegroundColor Yellow
        $missing | Select-Object Name, ProjectType, IsCheckedOut | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
    }
    else {
        Write-Host ''
        Write-Host 'Every source project (after filters) exists on the target.' -ForegroundColor Green
    }

    $report = Join-Path $WorkFolder 'compare-report.csv'
    $rows = @()
    foreach ($s in $considered) { $rows += [pscustomobject]@{ Name = $s.Name; OnSource = $true; OnTarget = $tgtNames.ContainsKey($s.Name.ToLowerInvariant()) } }
    foreach ($e in $extra)      { $rows += [pscustomobject]@{ Name = $e.Name; OnSource = $false; OnTarget = $true } }
    $rows | Export-Csv -LiteralPath $report -NoTypeInformation -Encoding UTF8
    Write-Host "Report written to $report"
}

# ===========================================================================
# Main
# ===========================================================================
Write-Host ''
Write-Host "Project Server migration - phase: $Phase" -ForegroundColor Cyan
Write-Host "Work folder: $WorkFolder"
Write-Host "Log        : $LogPath"

switch ($Phase) {
    'Export'  { Invoke-ExportPhase }
    'Import'  { Invoke-ImportPhase }
    'Compare' { Invoke-ComparePhase }
}

if ($Phase -ne 'Compare' -and (Test-Path -LiteralPath $LogPath)) {
    Write-Host ''
    Write-Host "Totals for phase $Phase (all runs so far):" -ForegroundColor Cyan
    Import-Csv -LiteralPath $LogPath | Where-Object { $_.Phase -eq $Phase } |
        Sort-Object Project, Time | Group-Object Project | ForEach-Object { $_.Group[-1] } |
        Group-Object Status | ForEach-Object { "{0,-10} {1,6}" -f $_.Name, $_.Count } | Write-Host
}
