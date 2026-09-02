# Khumbudzo – Project Server migration scripts

PowerShell tooling for moving projects off a Microsoft Project Server or
Project Online instance that is being retired onto a new on-premises
Project Server.

## Getting the scripts onto your machine

Either clone the repository, or download it as a ZIP from GitHub and unzip
it. Then change into that folder before running anything. The `.\scripts\`
in the examples is relative to the repository folder.

```powershell
git clone https://github.com/kpmash4/Khumbudzo.git C:\Khumbudzo
cd C:\Khumbudzo
Unblock-File .\scripts\*.ps1        # only needed after a ZIP download
```

Examples that span several lines end each line with a backtick. Paste all
the lines together, or join them into one line. Pasting them one at a time
makes PowerShell treat each parameter as a separate command.

## Settings file: scripts/migration.settings.json

Both scripts read `scripts/migration.settings.json` and use it for any
parameter you do not type. It already holds the source PWA URL and the
Entra app details (ClientId, TenantId, certificate Thumbprint), so the
normal commands are short:

```powershell
cd C:\Khumbudzo
.\scripts\Test-ProjectServerInventory.ps1                       # count projects on the source
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Export       # export them to .mpp files
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Import       # import into the new server
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Compare      # verify
```

Before Import or Compare, open the settings file in Notepad and fill in
`TargetPwaUrl` with the new on-prem PWA address, for example
`http://newpwa/pwa`. `WorkFolder` and `OutputCsv` can be changed there too.
Anything typed on the command line overrides the file.

## Project Online source (https://tenant.sharepoint.com/...)

A `sharepoint.com` URL is Project Online, part of Microsoft 365. Windows
credentials do not work there. Both scripts detect this from the URL and
sign in through the PnP.PowerShell module instead, which must be installed
once on the machine that runs them:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser        # PowerShell 7 recommended
```

Two sign-in styles are supported:

- **Certificate (no prompt).** Used automatically when `Thumbprint`,
  `TenantId` and `ClientId` are set in the settings file. The certificate
  with that thumbprint must be installed on the machine running the script,
  the same way it is for your existing `Connect-PnPOnline` snippet.
- **Browser sign-in as a user.** Add `-Interactive` to either script. Use
  this when the certificate sign-in connects to the site but the project
  calls fail with 400 or 403: Project Online's project endpoints
  (`_api/ProjectServer`, `_api/ProjectData`) require a signed-in user, not
  an app. The user needs access to the PWA site and the "Access Project
  Server Reporting Service" permission for the OData count.

  ```powershell
  .\scripts\Test-ProjectServerInventory.ps1 -Interactive
  .\scripts\Migrate-ProjectServerProjects.ps1 -Phase Export -Interactive
  ```

  After signing in, the script prints "signed in as" and "token scopes".
  The scopes must include `Project.Read` (project list) and
  `ProjectWebAppReporting.Read` (OData count); the script warns if either
  is missing. A run that connects but reports 0 projects is almost always
  the missing `Project.Read` scope. A 403 "GeneralSecurityAccessDenied" on
  OData is either the missing `ProjectWebAppReporting.Read` scope or the
  user lacking "Access Project Server Reporting Service" in PWA Settings >
  Manage Users (or Manage Groups) on the Project Online site.

  For the browser sign-in to work, the Entra app used for `ClientId` needs,
  under **Authentication**, a "Mobile and desktop applications" platform
  with redirect URI `http://localhost` and "Allow public client flows"
  set to Yes, and under **API permissions** the delegated SharePoint
  permissions `AllSites.Read`, `Project.Read` and
  `ProjectWebAppReporting.Read` (admin consent granted). If changing that
  app is not possible, register a separate one for the sign-in and pass
  its id with `-ClientId`:

  ```powershell
  Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "ProjectMigrationUser" -Tenant yourtenant.onmicrosoft.com -Interactive
  ```

Project Professional connects to Project Online with its own account
profile (File > Info > Manage Accounts), so the Export phase works the
same way as for an on-prem source.

## scripts/Test-ProjectServerInventory.ps1

Read-only pre-flight check. Run it against the **source** server before any
migration to prove the account and machine you will migrate from can actually
see the schedules, and to record a baseline count to compare against the new
server afterwards.

```powershell
# Simplest form: current Windows identity, print counts and the project list
.\scripts\Test-ProjectServerInventory.ps1 -PwaUrl http://oldpwa/pwa

# Explicit account, CSV baseline, and also count loose .mpp files on a share
.\scripts\Test-ProjectServerInventory.ps1 -PwaUrl https://oldpwa.contoso.com/PWA `
    -Credential (Get-Credential CONTOSO\svc_migrate) `
    -OutputCsv C:\Migration\source-projects.csv `
    -MppFolder \\fileserver\Schedules

# Only one read path (Rest | OData | Psi)
.\scripts\Test-ProjectServerInventory.ps1 -PwaUrl http://oldpwa/pwa -Method Psi
```

What it reports:

| Line | Meaning |
|------|---------|
| Draft store (REST) | Every project the server holds, published or not. `_api/ProjectServer/Projects`, Project Server 2013 and later. |
| Draft store (PSI) | Same store via the classic SOAP `ReadProjectList`. Also works on Project Server 2010. |
| Reporting store (OData) | Published projects only. `_api/ProjectData/Projects`. Needs the *Access Project Server Reporting Service* permission. |
| Never published | Projects that will be missed by anything that reads the reporting database. |
| Currently checked out | Check these in before migrating or they will migrate stale. |
| Loose .mpp files | Optional count of schedule files in a folder or share. |

The script makes no changes on the server.

If you are running Windows PowerShell 5.1 and the script is blocked by the
execution policy, start it with:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\scripts\Test-ProjectServerInventory.ps1 -PwaUrl http://oldpwa/pwa
```

## scripts/Migrate-ProjectServerProjects.ps1

Moves the projects across, one at a time, by driving Microsoft Project
Professional. Run it on a Windows workstation that has Project Professional
installed with an account profile for each server
(File > Info > Manage Accounts).

### Steps

```powershell
# 0. Dry run - lists what would happen, changes nothing
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Export -SourcePwaUrl http://oldpwa/pwa -WorkFolder D:\PSMigration -WhatIf

# 1. Project Professional connected to the OLD server
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Export -SourcePwaUrl http://oldpwa/pwa -WorkFolder D:\PSMigration

#    (optional) copy any loose .mpp schedule files into D:\PSMigration as well

# 2. Switch Project Professional's default account to the NEW server, then
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Import -TargetPwaUrl http://newpwa/pwa -WorkFolder D:\PSMigration

# 3. Confirm nothing was missed
.\scripts\Migrate-ProjectServerProjects.ps1 -Phase Compare -SourcePwaUrl http://oldpwa/pwa -TargetPwaUrl http://newpwa/pwa -WorkFolder D:\PSMigration
```

Useful switches:

| Switch | Effect |
|--------|--------|
| `-ProjectName "Alpha*","Beta Upgrade"` | Limit the run to matching names. Good for a pilot. |
| `-IncludeTemplates` | Also move enterprise templates. |
| `-NoPublish` | Save and check in on the target but do not publish. |
| `-Force` | Redo items already marked successful in the log, overwrite existing .mpp files. |
| `-Hidden` | Run Project without a window. Keep it visible on the first run so you can answer any dialog. |
| `-SkipConnectionCheck` | Do not verify which PWA Project is connected to. |

Files in the work folder:

| File | Purpose |
|------|---------|
| `*.mpp` | One file per exported project, plus any loose files you add. |
| `export-manifest.csv` | Original project name and id for each file. |
| `migration-log.csv` | One row per project per phase. Re-running a phase skips rows already marked Success. |
| `compare-report.csv` | Output of the Compare phase. |

### What this method does and does not move

Moves: tasks, durations, links, constraints, baselines, notes, local
resources and assignments, local custom field values, calendars stored in
the file.

Does not move: the enterprise resource pool, enterprise custom fields and
lookup tables, enterprise calendars, timesheet and actuals history,
workflows, project sites and documents, security groups. Set those up on the
new server first. Enterprise resources are re-matched by name on import if
the new pool contains the same names; otherwise they land as local
resources on the project.

If you need full fidelity for everything above, the Microsoft-supported
route is a database migration: back up the PWA database(s) on the old farm,
restore on the new SQL Server, then on the new farm run
`Mount-SPProjectDatabase` / `Mount-SPProjectWebInstance` (or
`Upgrade-SPProjectWebInstance`) from the SharePoint Management Shell.
The Compare phase of this script works for that route too.

### Before the real run

1. Run `Test-ProjectServerInventory.ps1` against both servers.
2. Check in every project on the old server. Checked-out projects are exported read-only and may be stale.
3. Run Export with `-WhatIf`, then a pilot with `-ProjectName` on two or three projects, then the full set.
