# Khumbudzo – Project Server migration scripts

PowerShell tooling for moving projects off a Microsoft Project Server instance
that is being retired onto a new on-premises Project Server.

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
