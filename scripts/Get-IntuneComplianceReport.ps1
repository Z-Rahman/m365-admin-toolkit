<#
.SYNOPSIS
    Reports Intune-managed devices that are non-compliant or have stopped checking in.

.DESCRIPTION
    Read-only. Pulls managed devices from Microsoft Intune through Microsoft Graph and
    flags devices that are non-compliant, in grace period, or have not synced within a
    set number of days. Includes an OS breakdown for patch planning.

    Required Graph permissions (delegated): DeviceManagementManagedDevices.Read.All

.PARAMETER StaleDays
    Days since last sync before a device is flagged as stale. Default 14.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.EXAMPLE
    .\Get-IntuneComplianceReport.ps1 -StaleDays 30
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 365)]
    [int]$StaleDays = 14,
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output')
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.DeviceManagement)) {
    throw "Microsoft.Graph module not found. Install it with: Install-Module Microsoft.Graph -Scope CurrentUser"
}

Connect-MgGraph -Scopes 'DeviceManagementManagedDevices.Read.All' -NoWelcome

$staleCutoff = (Get-Date).ToUniversalTime().AddDays(-$StaleDays)

Write-Verbose 'Retrieving Intune managed devices...'
$devices = Get-MgDeviceManagementManagedDevice -All

$report = foreach ($dev in $devices) {
    $issues = @()
    if ($dev.ComplianceState -eq 'noncompliant') { $issues += 'Non-compliant' }
    if ($dev.ComplianceState -eq 'inGracePeriod') { $issues += 'Grace period' }
    if ($dev.LastSyncDateTime -lt $staleCutoff)  { $issues += "No sync in $StaleDays+ days" }
    if (-not $dev.IsEncrypted)                   { $issues += 'Not encrypted' }

    [PSCustomObject]@{
        DeviceName      = $dev.DeviceName
        User            = $dev.UserPrincipalName
        OperatingSystem = $dev.OperatingSystem
        OsVersion       = $dev.OsVersion
        Ownership       = $dev.ManagedDeviceOwnerType
        ComplianceState = $dev.ComplianceState
        Encrypted       = $dev.IsEncrypted
        LastSync        = $dev.LastSyncDateTime
        Issues          = ($issues -join '; ')
        NeedsAttention  = [bool]$issues
    }
}

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("IntuneCompliance_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date))
$report | Sort-Object NeedsAttention -Descending | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

$attention = @($report | Where-Object NeedsAttention)

Write-Host ''
Write-Host 'Intune Device Compliance' -ForegroundColor Cyan
Write-Host ("  Managed devices    : {0}" -f @($report).Count)
Write-Host ("  Need attention     : {0}" -f $attention.Count) -ForegroundColor ($(if ($attention.Count) { 'Yellow' } else { 'Green' }))
Write-Host ''
Write-Host 'By operating system:'
$report | Group-Object OperatingSystem | Sort-Object Count -Descending |
    Format-Table @{ n = 'OS'; e = { $_.Name } }, Count,
                 @{ n = 'NeedAttention'; e = { @($_.Group | Where-Object NeedsAttention).Count } } -AutoSize
Write-Host ("Report: {0}" -f $file)
