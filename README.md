# M365 UPN Refresh (PSADT v4.1.8)

A self-service **PSAppDeployToolkit (PSADT) v4.1.8** Win32 package built for **Intune Company Portal (User Context)** to automate local Windows endpoint cleanup after an in-tenant Microsoft 365 UPN / domain migration.

## What It Does

1. **Pre-Flight UPN Check** — Reads `whoami /upn` and `dsregcmd /status` (`UserEmail`, `AzureAdPrt`, `WorkplaceJoined`) to confirm Windows detects the user's new domain before making changes. Exits cleanly (`1602`) with a prompt if the device is still on the old UPN.
2. **Graceful App Closure** — Uses `Show-ADTInstallationWelcome` (with up to 3 deferrals) to prompt the user to save and close Word, Excel, PowerPoint, Classic Outlook, New Outlook (`olk`), OneNote, New Teams (`ms-teams`), and OneDrive.
3. **OneNote Desktop Backup & Cache Reset** — Captures open notebook URLs from `HKCU:\Software\Microsoft\Office\16.0\OneNote\OpenNotebooks`, rewrites SharePoint personal-site slugs (`_olddomain` → `_newdomain`) to `%LOCALAPPDATA%\UPNMigrationBackup\OneNote-Notebooks.txt`, safely renames the local OneNote cache folder (`cache.bak_<timestamp>`), and clears stale `OpenNotebooks` entries. *(Can be toggled off via `RemediateOneNote = $false` if handled by a separate OneNote script.)*
4. **Office / M365 Auth & WAM Cleanup** — Clears `HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Identities` & `Profiles`, `%LOCALAPPDATA%\Microsoft\OneAuth`, `%LOCALAPPDATA%\Microsoft\IdentityCache`, WAM `TokenBroker\Cache`, and matching Windows Credential Manager (`cmdkey`) entries.
5. **OneDrive Reset & Relink** — Unlinks stale `Business*` account registry keys and settings metadata (leaving local synced files intact), runs `OneDrive.exe /reset`, and relaunches OneDrive.
6. **Outlook & New Teams** — Clears Classic Outlook Autodiscover XML / `RoamCache` / `AutoDiscover` registry keys (optional `ResetOutlookProfile` switch), removes New Outlook `%LOCALAPPDATA%\Microsoft\Olk`, and clears New Teams cache.
7. **Intune Completion Stamp** — Writes `CompletedUPN`, `CompletedDate`, and `PackageVersion` to `HKCU` for User-context Intune detection.

## Configuration

Before packaging for your tenant, update the `$MigrationConfig` hashtable at the top of `Invoke-AppDeployToolkit.ps1` and the matching variables in `Detect-UPNMigration.ps1`:

- `OldDomain` / `NewDomain` — Source and target UPN domains.
- `OrgRegPath` — `HKCU:\Software\<YourOrg>\UPNMigration` (must match `Detect-UPNMigration.ps1`).
- Feature toggles — `VerifyNewUPN`, `RemediateOneNote`, `RemediateOfficeAuth`, `RemediateOneDrive`, `RemediateOutlook`, `ResetOutlookProfile`, `RemediateTeams`.

## Testing Locally on Windows

Run interactively in **standard user context** (do not run elevated — `RequireAdmin` is `$false` and `OneDrive.exe` does not run elevated):

```powershell
.\Invoke-AppDeployToolkit.exe -DeploymentType Install -DeployMode Interactive
```

To clear the completion marker and test again:

```powershell
.\Invoke-AppDeployToolkit.exe -DeploymentType Uninstall -DeployMode Silent
```

## Intune Win32 Packaging (Company Portal)

Wrap this repository folder with `IntuneWinAppUtil.exe` targeting `Invoke-AppDeployToolkit.exe`, then configure the Win32 app in Intune:

- **Install behavior:** `User`
- **Install command:** `Invoke-AppDeployToolkit.exe -DeploymentType Install -DeployMode Interactive`
- **Uninstall command:** `Invoke-AppDeployToolkit.exe -DeploymentType Uninstall -DeployMode Silent`
- **Detection rule:** Custom PowerShell script (`Detect-UPNMigration.ps1`)
- **Assignment:** Available for enrolled devices (Company Portal)

### Copilot Studio Deep Link (Optional)

Once published as Available in Company Portal, grab the Intune App GUID and surface a direct launch link from a Copilot Studio agent after verifying the user's UPN via Graph:

```text
companyportal:ApplicationId=<your-intune-app-guid>
```
