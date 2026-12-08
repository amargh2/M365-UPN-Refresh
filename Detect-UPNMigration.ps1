<#
.SYNOPSIS
    Intune Win32 User-Context Detection Script for M365 UPN Migration Remediation.
#>

$regPath   = 'HKCU:\Software\anthonymargherio\UPNMigration'
$newDomain = 'anthonymargherio.com'

if (Test-Path $regPath) {
    $completedUpn = (Get-ItemProperty -Path $regPath -Name 'CompletedUPN' -ErrorAction SilentlyContinue).CompletedUPN
    if ($completedUpn -like "*@$newDomain") {
        Write-Output "Remediated for $completedUpn"
        exit 0
    }
}
exit 1
