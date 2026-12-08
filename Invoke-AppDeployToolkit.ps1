<#
.SYNOPSIS
    PSADT v4.1.8 User-Context Remediation Package for M365 UPN / Domain Migrations.

.DESCRIPTION
    Cleans stale local Microsoft 365 sign-in tokens and app caches after an in-tenant UPN/domain change:
      1. Pre-flight check that Windows/Entra sees the user's new UPN (optional toggle).
      2. Graceful closure of M365 desktop apps (Office, Outlook, OneNote, Teams, OneDrive).
      3. OneNote Desktop: saves remapped notebook URLs (_olddomain -> _newdomain) to a text backup,
         safely backs up the local OneNote cache (.bak_), and clears stale OpenNotebooks links.
      4. Office / M365 Auth: clears Office Identity reg keys, OneAuth, IdentityCache, WAM cache, and Credential Manager.
      5. OneDrive: unlinks Business* accounts (preserving local files), runs /reset, and relaunches.
      6. Outlook (Classic + New) and New Teams: clears stale Autodiscover/Olk/Teams caches.
      7. Writes HKCU completion marker for Intune Win32 User-context detection.

.NOTES
    Deploy via Intune Win32 App in USER context (no ServiceUI required).
    Install command:   Invoke-AppDeployToolkit.exe -DeploymentType Install -DeployMode Interactive
    Uninstall command: Invoke-AppDeployToolkit.exe -DeploymentType Uninstall -DeployMode Silent
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $false)]
    [ValidateSet('Install', 'Uninstall', 'Repair')]
    [System.String]$DeploymentType = 'Install',

    [Parameter(Mandatory = $false)]
    [ValidateSet('Auto', 'Interactive', 'Silent', 'NonInteractive')]
    [System.String]$DeployMode = 'Interactive',

    [Parameter(Mandatory = $false)]
    [System.Management.Automation.SwitchParameter]$SuppressRebootPassThru,

    [Parameter(Mandatory = $false)]
    [System.Management.Automation.SwitchParameter]$TerminalServerMode,

    [Parameter(Mandatory = $false)]
    [System.Management.Automation.SwitchParameter]$DisableLogging
)

#region --- Migration Configuration ---
$MigrationConfig = @{
    OldDomain           = 'anthonymargherio.onmicrosoft.com'
    NewDomain           = 'anthonymargherio.com'
    OrgRegPath          = 'HKCU:\Software\anthonymargherio\UPNMigration'
    BackupRoot          = Join-Path $env:LOCALAPPDATA 'UPNMigrationBackup'
    VerifyNewUPN        = $true
    RemediateOneNote    = $true
    RemediateOfficeAuth = $true
    RemediateOneDrive   = $true
    RemediateOutlook    = $true
    ResetOutlookProfile = $false  # Set $true only if Autodiscover/Identity reset is insufficient
    RemediateTeams      = $true
}
#endregion

#region --- PSADT v4 Session Metadata ---
$adtSession = @{
    AppVendor                   = 'IT Operations'
    AppName                     = 'M365 Account Refresh (Domain Migration)'
    AppVersion                  = '1.0.0'
    AppArch                     = 'x64'
    AppLang                     = 'EN'
    AppRevision                 = '01'
    AppSuccessExitCodes         = @(0)
    AppRebootExitCodes          = @(1641, 3010)
    AppProcessesToClose         = @()
    AppScriptVersion            = '1.0.0'
    AppScriptDate               = '2026-12-07'
    AppScriptAuthor             = 'IT Operations'
    RequireAdmin                = $false  # CRITICAL: Must be $false for Intune User-context deployment
    InstallName                 = ''
    InstallTitle                = 'Microsoft 365 Account Refresh'
    DeployAppScriptFriendlyName = $MyInvocation.MyCommand.Name
    DeployAppScriptParameters   = $PSBoundParameters
    DeployAppScriptVersion      = '4.1.8'
}
#endregion

#region --- Helper Functions ---
function Get-CurrentUserUPN {
    $upn = $null
    try {
        $whoamiUpn = (& whoami.exe /upn 2>$null)
        if ($LASTEXITCODE -eq 0 -and $whoamiUpn -match '@') { $upn = $whoamiUpn.Trim() }
    } catch {}

    $dsregEmail = $null; $prtPresent = $false; $workplaceJoined = $false
    try {
        $dsreg = & dsregcmd.exe /status 2>$null
        if ($dsreg) {
            $emailLine = $dsreg | Where-Object { $_ -match '^\s*UserEmail\s*:\s*(.+)$' } | Select-Object -First 1
            if ($emailLine -match ':\s*(.+)$' -and $Matches[1].Trim() -match '@') { $dsregEmail = $Matches[1].Trim() }
            if ($dsreg | Where-Object { $_ -match '^\s*AzureAdPrt\s*:\s*YES' })      { $prtPresent = $true }
            if ($dsreg | Where-Object { $_ -match '^\s*WorkplaceJoined\s*:\s*YES' }) { $workplaceJoined = $true }
        }
    } catch {}

    return [PSCustomObject]@{
        ActiveUPN       = if ($upn) { $upn } else { $dsregEmail }
        EntraEmail      = $dsregEmail
        AzureAdPrt      = $prtPresent
        WorkplaceJoined = $workplaceJoined
    }
}

function Remove-PathSafely {
    param(
        [Parameter(Mandatory)][string]$Path,
        [switch]$BackupInstead
    )
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try {
        if ($BackupInstead) {
            $dest = "${Path}.bak_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
            Move-Item -LiteralPath $Path -Destination $dest -Force -ErrorAction Stop
            Write-ADTLogEntry -Message "Backed up [$Path] to [$dest]." -Severity 1
        } else {
            Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
            Write-ADTLogEntry -Message "Removed [$Path]." -Severity 1
        }
    } catch {
        Write-ADTLogEntry -Message "Could not clean [$Path]: $($_.Exception.Message)" -Severity 2
    }
}

function Backup-OneNoteNotebooks {
    param(
        [Parameter(Mandatory)][string]$OldDomain,
        [Parameter(Mandatory)][string]$NewDomain,
        [Parameter(Mandatory)][string]$OutputFolder
    )
    $openNbKey = 'HKCU:\Software\Microsoft\Office\16.0\OneNote\OpenNotebooks'
    if (-not (Test-Path $openNbKey)) {
        Write-ADTLogEntry -Message 'No OneNote OpenNotebooks registry key found.' -Severity 1
        return 0
    }

    $oldSlug = $OldDomain.ToLower() -replace '[^a-z0-9]', '_'
    $newSlug = $NewDomain.ToLower() -replace '[^a-z0-9]', '_'
    $props   = Get-ItemProperty -Path $openNbKey -ErrorAction SilentlyContinue
    if (-not $props) { return 0 }
    $lines   = @()

    foreach ($p in $props.PSObject.Properties) {
        if ($p.Name -like 'PS*') { continue }
        $rawUrl = [string]$p.Value
        if ($rawUrl -notmatch '^https?://') { continue }

        # Rewrite personal OneDrive slug: /personal/user_olddomain_com/ -> /personal/user_newdomain_com/
        $fixedUrl = $rawUrl -ireplace ([regex]::Escape("_$oldSlug") + '(?=/|\?|$)'), "_$newSlug"
        $name     = [System.Uri]::UnescapeDataString(($fixedUrl.TrimEnd('/') -split '/')[-1])
        $lines   += "$name`t$fixedUrl"
        Write-ADTLogEntry -Message "OneNote notebook [$name] -> [$fixedUrl]" -Severity 1
    }

    if ($lines.Count -gt 0) {
        New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
        $outFile = Join-Path $OutputFolder 'OneNote-Notebooks.txt'
        $lines | Set-Content -Path $outFile -Encoding UTF8
        Write-ADTLogEntry -Message "Saved $($lines.Count) remapped OneNote notebook URL(s) to [$outFile]." -Severity 1
    }
    return $lines.Count
}
#endregion

#region --- Deployment Functions ---
function Install-ADTDeployment {
    $adtSession.InstallPhase = "Pre-$($adtSession.DeploymentType)"

    # 1. Pre-flight UPN check
    $identity      = Get-CurrentUserUPN
    $detectedLabel = if ($identity.ActiveUPN) { $identity.ActiveUPN } else { '(none detected)' }
    Write-ADTLogEntry -Message "Detected ActiveUPN=[$detectedLabel], AzureAdPrt=[$($identity.AzureAdPrt)], WorkplaceJoined=[$($identity.WorkplaceJoined)]" -Severity 1

    if ($MigrationConfig.VerifyNewUPN) {
        if (-not $identity.ActiveUPN -or ($identity.ActiveUPN -notlike "*@$($MigrationConfig.NewDomain)")) {
            Show-ADTInstallationPrompt `
                -Message "Domain Migration Pre-Check`n`nWindows still detects your account as:`n$detectedLabel`n`nPlease sign out of Windows (or lock and unlock using your new @$($MigrationConfig.NewDomain) email), then run this tool again from Company Portal." `
                -ButtonRightText 'Close' `
                -Icon Exclamation
            Close-ADTSession -ExitCode 1602
            return
        }
    }

    # 2. Close M365 apps gracefully
    $appsToClose = @(
        @{ Name = 'WINWORD';  Description = 'Microsoft Word' },
        @{ Name = 'EXCEL';    Description = 'Microsoft Excel' },
        @{ Name = 'POWERPNT'; Description = 'Microsoft PowerPoint' },
        @{ Name = 'OUTLOOK';  Description = 'Microsoft Outlook (Classic)' },
        @{ Name = 'olk';      Description = 'Microsoft Outlook (New)' },
        @{ Name = 'ONENOTE';  Description = 'Microsoft OneNote' },
        @{ Name = 'ms-teams'; Description = 'Microsoft Teams' },
        @{ Name = 'OneDrive'; Description = 'Microsoft OneDrive' }
    )
    Show-ADTInstallationWelcome -CloseProcesses $appsToClose -AllowDefer -DeferTimes 3 -PersistPrompt

    $adtSession.InstallPhase = $adtSession.DeploymentType

    # 3. OneNote Desktop: save remapped URLs, safely back up cache (.bak_), clear stale OpenNotebooks
    $oneNoteCount = 0
    if ($MigrationConfig.RemediateOneNote) {
        Show-ADTInstallationProgress -StatusMessage 'Backing up OneNote notebooks and clearing stale cache...'
        $oneNoteCount = Backup-OneNoteNotebooks `
            -OldDomain $MigrationConfig.OldDomain `
            -NewDomain $MigrationConfig.NewDomain `
            -OutputFolder $MigrationConfig.BackupRoot

        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\OneNote\16.0\cache') -BackupInstead
        Remove-PathSafely -Path 'HKCU:\Software\Microsoft\Office\16.0\OneNote\OpenNotebooks'
    }

    # 4. Office / M365 Identity, OneAuth, WAM & Credential Manager
    if ($MigrationConfig.RemediateOfficeAuth) {
        Show-ADTInstallationProgress -StatusMessage 'Clearing cached Microsoft 365 sign-in tokens...'

        Remove-PathSafely -Path 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Identities'
        Remove-PathSafely -Path 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Profiles'
        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\OneAuth')
        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\IdentityCache')
        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy\AC\TokenBroker\Cache')

        $credLines = & cmdkey.exe /list 2>$null | Where-Object { $_ -match '^\s*Target:\s*(.+)$' }
        foreach ($line in $credLines) {
            if ($line -match '^\s*Target:\s*(.+)$') {
                $cleanTarget = $Matches[1].Trim() -replace '^[^:]+:target=', ''
                if ($cleanTarget -match 'MicrosoftOffice16_Data|OneDrive Cached Credential|msteams|ADAL' -or
                    $cleanTarget -like "*$($MigrationConfig.OldDomain)*") {
                    $delOut = & cmdkey.exe "/delete:$cleanTarget" 2>&1
                    if ($LASTEXITCODE -eq 0) {
                        Write-ADTLogEntry -Message "Deleted Credential Manager target [$cleanTarget]." -Severity 1
                    } else {
                        Write-ADTLogEntry -Message "Could not delete Credential Manager target [$cleanTarget]: $($delOut -join ' ')" -Severity 2
                    }
                }
            }
        }
    }

    # 5. OneDrive: unlink Business* accounts (local files stay intact), reset, and relaunch
    if ($MigrationConfig.RemediateOneDrive) {
        Show-ADTInstallationProgress -StatusMessage 'Resetting and relinking OneDrive...'

        $odAccountsPath = 'HKCU:\Software\Microsoft\OneDrive\Accounts'
        if (Test-Path $odAccountsPath) {
            Get-ChildItem -Path $odAccountsPath -ErrorAction SilentlyContinue |
                Where-Object { $_.PSChildName -like 'Business*' } |
                ForEach-Object { Remove-PathSafely -Path $_.PSPath }
        }

        $odSettingsRoot = Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\settings'
        if (Test-Path $odSettingsRoot) {
            Get-ChildItem -Path $odSettingsRoot -Filter 'Business*' -Directory -ErrorAction SilentlyContinue |
                ForEach-Object { Remove-PathSafely -Path $_.FullName }
        }

        $oneDriveExe = @(
            (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDrive.exe'),
            (Join-Path $env:ProgramFiles 'Microsoft OneDrive\OneDrive.exe'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft OneDrive\OneDrive.exe')
        ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

        if ($oneDriveExe) {
            $odResetProc = Start-Process -FilePath $oneDriveExe -ArgumentList '/reset' -PassThru -ErrorAction SilentlyContinue
            if ($odResetProc) { [void]$odResetProc.WaitForExit(30000) }
            Start-Sleep -Seconds 5
            Start-Process -FilePath $oneDriveExe -ErrorAction SilentlyContinue
        } else {
            Write-ADTLogEntry -Message 'OneDrive.exe not found on this device.' -Severity 2
        }
    }

    # 6. Outlook (Classic & New)
    if ($MigrationConfig.RemediateOutlook) {
        Show-ADTInstallationProgress -StatusMessage 'Refreshing Outlook cache...'

        $outlookLocal = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
        if (Test-Path $outlookLocal) {
            Get-ChildItem -Path $outlookLocal -Filter '*.xml' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
            Remove-PathSafely -Path (Join-Path $outlookLocal 'RoamCache')
        }
        Remove-PathSafely -Path 'HKCU:\Software\Microsoft\Office\16.0\Outlook\AutoDiscover'
        if ($MigrationConfig.ResetOutlookProfile) {
            Remove-PathSafely -Path 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
        }
        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\Olk')
    }

    # 7. New Microsoft Teams
    if ($MigrationConfig.RemediateTeams) {
        Show-ADTInstallationProgress -StatusMessage 'Clearing Microsoft Teams sign-in cache...'
        Remove-PathSafely -Path (Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams')
    }

    # 8. Stamp HKCU completion marker for Intune detection
    $adtSession.InstallPhase = "Post-$($adtSession.DeploymentType)"
    $completedUpn = if ($identity.ActiveUPN) { $identity.ActiveUPN } else { "unverified@$($MigrationConfig.NewDomain)" }
    New-Item -Path $MigrationConfig.OrgRegPath -Force | Out-Null
    Set-ItemProperty -Path $MigrationConfig.OrgRegPath -Name 'CompletedUPN'   -Value $completedUpn -Type String
    Set-ItemProperty -Path $MigrationConfig.OrgRegPath -Name 'CompletedDate'  -Value (Get-Date -Format 'o') -Type String
    Set-ItemProperty -Path $MigrationConfig.OrgRegPath -Name 'PackageVersion' -Value $adtSession.AppVersion -Type String

    Close-ADTInstallationProgress

    $msg = "Account Refresh Complete`n`n" +
           "Your Microsoft 365 apps have been reset for $completedUpn.`n`n" +
           "Next steps:`n" +
           "1. Sign in to OneDrive if prompted (your local files were preserved).`n" +
           "2. Open Outlook and Teams and sign in with your new email.`n"
    if ($oneNoteCount -gt 0) {
        $msg += "3. Open OneNote, sign in with your new email, and reopen your notebooks via File > Open."
    }

    Show-ADTInstallationPrompt -Message $msg -ButtonRightText 'Finish' -Icon Information
}

function Uninstall-ADTDeployment {
    # Removing the HKCU completion marker allows re-running from Company Portal
    $adtSession.InstallPhase = $adtSession.DeploymentType
    Remove-PathSafely -Path $MigrationConfig.OrgRegPath
}

function Repair-ADTDeployment {
    Install-ADTDeployment
}
#endregion

#region --- PSADT v4 Initialization ---
try {
    $moduleName = if (Test-Path -LiteralPath "$PSScriptRoot\PSAppDeployToolkit\PSAppDeployToolkit.psd1") {
        "$PSScriptRoot\PSAppDeployToolkit\PSAppDeployToolkit.psd1"
    } else {
        'PSAppDeployToolkit'
    }
    Import-Module -FullyQualifiedName $moduleName -Force
    $iadtParams = Get-ADTBoundParametersAndDefaultValues -Invocation $MyInvocation
    $adtSession = Remove-ADTHashtableNullOrEmptyValues -Hashtable $adtSession
    $adtSession = Open-ADTSession @adtSession @iadtParams -PassThru
} catch {
    $Host.UI.WriteErrorLine((Out-String -InputObject $_ -Width ([System.Int32]::MaxValue)))
    exit 60008
}

try {
    & "$($adtSession.DeploymentType)-ADTDeployment"
    Close-ADTSession
} catch {
    $errDetails = if (Get-Command Resolve-ADTErrorRecord -ErrorAction SilentlyContinue) {
        Resolve-ADTErrorRecord -ErrorRecord $_
    } else {
        $_.Exception.Message
    }
    Write-ADTLogEntry -Message "Unhandled error during $($adtSession.DeploymentType):`n$errDetails" -Severity 3
    Close-ADTSession -ExitCode 60001
}
#endregion
