<#
.SYNOPSIS
    Summarises Microsoft 365 licence purchases versus assignments.

.DESCRIPTION
    Read-only. Lists every subscribed SKU with purchased, assigned and available
    seats, and flags over-allocated or under-used subscriptions so you can right-size
    renewals.

    Required Graph permissions (delegated): Organization.Read.All

.PARAMETER UnderUsedThreshold
    Percentage of seats unused before a SKU is flagged as under-used. Default 15.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.EXAMPLE
    .\Get-LicenseUsageReport.ps1 -UnderUsedThreshold 10
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 100)]
    [int]$UnderUsedThreshold = 15,
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output')
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Identity.DirectoryManagement)) {
    throw "Microsoft.Graph module not found. Install it with: Install-Module Microsoft.Graph -Scope CurrentUser"
}

Connect-MgGraph -Scopes 'Organization.Read.All' -NoWelcome

$skus = Get-MgSubscribedSku -All

$report = foreach ($s in $skus) {
    $purchased = [int]$s.PrepaidUnits.Enabled
    $assigned  = [int]$s.ConsumedUnits
    $available = $purchased - $assigned
    $unusedPct = if ($purchased -gt 0) { [math]::Round(($available / $purchased) * 100, 1) } else { 0 }

    [PSCustomObject]@{
        Sku          = $s.SkuPartNumber
        Status       = $s.CapabilityStatus
        Purchased    = $purchased
        Assigned     = $assigned
        Available    = $available
        UnusedPct    = $unusedPct
        Suspended    = [int]$s.PrepaidUnits.Suspended
        Warning      = [int]$s.PrepaidUnits.Warning
        Flag         = if ($available -lt 0) { 'OVER-ALLOCATED' }
                       elseif ($purchased -gt 0 -and $unusedPct -ge $UnderUsedThreshold) { 'UNDER-USED' }
                       else { 'OK' }
    }
}

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("LicenseUsage_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date))
$report | Sort-Object Available -Descending | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

$report | Sort-Object Available -Descending |
    Format-Table Sku, Purchased, Assigned, Available, UnusedPct, Flag -AutoSize

Write-Host ("Unused seats across all SKUs: {0}" -f (($report | Measure-Object Available -Sum).Sum)) -ForegroundColor Cyan
Write-Host ("Report: {0}" -f $file)
