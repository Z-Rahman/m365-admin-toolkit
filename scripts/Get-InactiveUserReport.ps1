<#
.SYNOPSIS
    Finds enabled accounts that have not signed in for a set number of days.

.DESCRIPTION
    Read-only. Uses Microsoft Graph signInActivity to find stale member and guest
    accounts, including whether each one is still consuming licences. Useful for
    licence clean-up and reducing the attack surface. Nothing is disabled or deleted.

    Required Graph permissions (delegated): User.Read.All, AuditLog.Read.All
    signInActivity requires an Entra ID P1/P2 licence.

.PARAMETER DaysInactive
    Number of days without a sign-in before an account is reported. Default 90.

.PARAMETER IncludeGuests
    Include guest (B2B) accounts. Members only by default.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.EXAMPLE
    .\Get-InactiveUserReport.ps1 -DaysInactive 60 -IncludeGuests
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 3650)]
    [int]$DaysInactive = 90,
    [switch]$IncludeGuests,
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output')
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    throw "Microsoft.Graph module not found. Install it with: Install-Module Microsoft.Graph -Scope CurrentUser"
}

Connect-MgGraph -Scopes 'User.Read.All', 'AuditLog.Read.All' -NoWelcome

$cutoff = (Get-Date).ToUniversalTime().AddDays(-$DaysInactive)
$props  = 'Id', 'DisplayName', 'UserPrincipalName', 'AccountEnabled', 'UserType',
          'CreatedDateTime', 'SignInActivity', 'AssignedLicenses'

Write-Verbose 'Retrieving enabled users with sign-in activity...'
# Filtered client-side: Graph restricts combining $filter with signInActivity
$users = Get-MgUser -All -Property $props |
    Where-Object { $_.AccountEnabled -and ($IncludeGuests -or $_.UserType -eq 'Member') }

$report = foreach ($u in $users) {
    $interactive    = $u.SignInActivity.LastSignInDateTime
    $nonInteractive = $u.SignInActivity.LastNonInteractiveSignInDateTime
    $lastSignIn     = @($interactive, $nonInteractive) | Where-Object { $_ } |
                      Sort-Object -Descending | Select-Object -First 1

    # Accounts never signed in are only flagged once they are older than the cutoff
    $isStale = if ($lastSignIn) { $lastSignIn -lt $cutoff } else { $u.CreatedDateTime -lt $cutoff }
    if (-not $isStale) { continue }

    [PSCustomObject]@{
        UserPrincipalName  = $u.UserPrincipalName
        DisplayName        = $u.DisplayName
        UserType           = $u.UserType
        Created            = $u.CreatedDateTime
        LastSignIn         = $lastSignIn
        DaysSinceSignIn    = if ($lastSignIn) { [int]((Get-Date).ToUniversalTime() - $lastSignIn).TotalDays } else { 'Never' }
        LicenceCount       = @($u.AssignedLicenses).Count
        Recommendation     = if (@($u.AssignedLicenses).Count -gt 0) { 'Review - licensed and inactive' } else { 'Review - unlicensed and inactive' }
    }
}

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("InactiveUsers_{0}d_{1:yyyyMMdd_HHmm}.csv" -f $DaysInactive, (Get-Date))
$report | Sort-Object LicenceCount -Descending | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

$licensed = @($report | Where-Object { $_.LicenceCount -gt 0 }).Count

Write-Host ''
Write-Host "Inactive Accounts (no sign-in for $DaysInactive+ days)" -ForegroundColor Cyan
Write-Host ("  Enabled accounts checked : {0}" -f @($users).Count)
Write-Host ("  Inactive accounts        : {0}" -f @($report).Count)
Write-Host ("  Inactive and licensed    : {0}" -f $licensed) -ForegroundColor ($(if ($licensed) { 'Yellow' } else { 'Green' }))
Write-Host ("  Report                   : {0}" -f $file)
