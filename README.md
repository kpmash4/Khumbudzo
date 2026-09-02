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

## Project Online source (https://tenant.sharepoint.com/...)

If the URL you are migrating from is on `sharepoint.com`, it is Project
Online, part of Microsoft 365. Windows credentials do not work there. Both
scripts detect this from the URL and sign in through the PnP.PowerShell
module instead. One-time setup:

```powershell
# 1. Install the module (PowerShell 7 is recommended)
Install-Module PnP.PowerShell -Scope CurrentUser

# 2. Register an Entra ID app for the sign-in. This opens a browser; a
#    Global Admin may need to grant consent. Note the Client Id it prints.
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "ProjectMigration" -Tenant yourtenant.onmicrosoft.com -Interactive
```

Then pass the id on every run:

```powershell
.\scripts\Test-ProjectServerInventory.ps1 -PwaUrl https://yourtenant.sharepoint.com/sites/pwa -ClientId <client id from step 2>
```

A browser sign-in window opens each time. The account you sign in with
needs access to the PWA site and the "Access Project Server Reporting
Service" permission for the OData count.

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
