#requires -Version 5.1
<#
.SYNOPSIS
    Audits Teams meeting policies and, on request, creates a dedicated policy that lets
    external/anonymous attendees join one organizer's meetings without waiting in the lobby.

.DESCRIPTION
    Built for organizer accounts that run meetings with people outside the company -
    onboarding sessions, candidate interviews, public webinars - where lobby admission
    and email one-time-code checks get in the way.

    The dedicated policy sets:
      - Anonymous users may join                 (AllowAnonymousUsersToJoinMeeting = True)
      - No email one-time-code check             (AnonymousUserAuthenticationMethod = None)
      - Everyone bypasses the lobby              (AutoAdmittedUsers = Everyone)
      - Dial-in (PSTN) callers bypass the lobby  (AllowPSTNUsersToBypassLobby = True)
      - Anonymous users can NOT start a meeting  (unless -AllowAnonymousMeetingStart)

    The policy is assigned ONLY to the organizer you name. Other users are not affected.

    Safety:
      - AUDIT ONLY unless -Apply is supplied. Audit mode writes a CSV of every relevant
        setting with Compliant / Change required.
      - Supports -WhatIf and -Confirm.
      - If anonymous join is blocked TENANT-WIDE, the script reports it but will only
        change it when you also pass -AllowTenantWideChange (that setting affects every user).

    SECURITY NOTE: anyone with the meeting link can join and skip the lobby. Use a
    dedicated organizer account, do not forward links widely, and review this choice
    with your security owner.

.PARAMETER Organizer
    UPN of the organizer account that receives the policy.

.PARAMETER PolicyName
    Name of the dedicated meeting policy. Default 'External-AnonymousJoin-NoLobby'.

.PARAMETER Apply
    Create or update the policy and assign it to the organizer.

.PARAMETER AllowTenantWideChange
    With -Apply: also re-enable anonymous join at tenant level if it is disabled.

.PARAMETER AllowAnonymousMeetingStart
    Not recommended. Lets anonymous attendees start the meeting without the organizer.

.PARAMETER ReportPath
    CSV audit report path. Default: current folder, timestamped.

.EXAMPLE
    .\Set-TeamsAnonymousJoinMeetingPolicy.ps1 -Organizer onboarding@contoso.com

.EXAMPLE
    .\Set-TeamsAnonymousJoinMeetingPolicy.ps1 -Organizer onboarding@contoso.com -Apply

.EXAMPLE
    .\Set-TeamsAnonymousJoinMeetingPolicy.ps1 -Organizer onboarding@contoso.com -Apply -AllowTenantWideChange -WhatIf

.NOTES
    Prerequisite: Install-Module MicrosoftTeams -Scope CurrentUser
    Role: Teams Administrator. Policy assignment can take up to a few hours to apply
    to new meetings; existing meetings may need to be re-created.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory)][string]$Organizer,
    [string]$PolicyName = 'External-AnonymousJoin-NoLobby',
    [switch]$Apply,
    [switch]$AllowTenantWideChange,
    [switch]$AllowAnonymousMeetingStart,
    [string]$ReportPath = (Join-Path $PWD ("Teams-AnonymousJoin-Policy-Audit-{0:yyyyMMdd-HHmmss}.csv" -f (Get-Date)))
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$DesiredAnonymousStart = [bool]$AllowAnonymousMeetingStart
$Audit = [System.Collections.Generic.List[object]]::new()

function Write-Section {
    param([Parameter(Mandatory)][string]$Text)
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
    Write-Host $Text -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
}

function Add-AuditRecord {
    param([string]$Scope, [string]$Identity, [string]$Setting, $Current, $Desired, [string]$Status)
    $Audit.Add([pscustomobject]@{
        Timestamp    = Get-Date
        Scope        = $Scope
        Identity     = $Identity
        Setting      = $Setting
        CurrentValue = if ($null -eq $Current) { '<null>' } else { [string]$Current }
        DesiredValue = if ($null -eq $Desired) { '<null>' } else { [string]$Desired }
        Status       = $Status
    })
}

function Compare-Setting {
    param([string]$Scope, [string]$Identity, [string]$Setting, $Current, $Desired)
    $status = if ([string]$Current -eq [string]$Desired) { 'Compliant' } else { 'Change required' }
    Add-AuditRecord $Scope $Identity $Setting $Current $Desired $status
}

# Desired policy values in one place so audit, create, update and validation stay in sync
$Desired = [ordered]@{
    AllowAnonymousUsersToJoinMeeting  = $true
    AnonymousUserAuthenticationMethod = 'None'
    AutoAdmittedUsers                 = 'Everyone'
    AllowPSTNUsersToBypassLobby       = $true
    AllowAnonymousUsersToStartMeeting = $DesiredAnonymousStart
}

Write-Section 'Module check'
$module = Get-Module -ListAvailable -Name MicrosoftTeams | Sort-Object Version -Descending | Select-Object -First 1
if (-not $module) { throw 'MicrosoftTeams module not installed. Run: Install-Module MicrosoftTeams -Scope CurrentUser' }
Import-Module MicrosoftTeams -MinimumVersion $module.Version
Write-Host "MicrosoftTeams $($module.Version)"

Write-Section 'Connect'
Connect-MicrosoftTeams | Out-Null

try {
    Write-Section 'Organizer'
    $user = Get-CsOnlineUser -Identity $Organizer
    $assigned = if ([string]::IsNullOrWhiteSpace([string]$user.TeamsMeetingPolicy)) { 'Global' } else { [string]$user.TeamsMeetingPolicy }
    Write-Host "Organizer : $($user.DisplayName) <$($user.UserPrincipalName)>"
    Write-Host "Policy    : $assigned"
    if ($user.Enabled -ne $true) { Write-Warning 'Organizer account is not enabled.' }
    Compare-Setting 'User' $Organizer 'TeamsMeetingPolicy' ($assigned -replace '^Tag:', '') $PolicyName

    Write-Section 'Tenant-wide anonymous join'
    $tenantCfg = @(Get-CsTeamsMeetingConfiguration) | Sort-Object { $_.Identity -ne 'Global' } | Select-Object -First 1
    Compare-Setting 'Tenant' $tenantCfg.Identity 'DisableAnonymousJoin' $tenantCfg.DisableAnonymousJoin $false
    if ($tenantCfg.DisableAnonymousJoin) {
        Write-Warning 'Anonymous join is disabled for the whole tenant. A per-user policy cannot override this.'
        if ($Apply -and $AllowTenantWideChange) {
            if ($PSCmdlet.ShouldProcess($tenantCfg.Identity, 'Enable anonymous join tenant-wide')) {
                Set-CsTeamsMeetingConfiguration -Identity $tenantCfg.Identity -DisableAnonymousJoin $false
                Write-Host 'Tenant-wide anonymous join enabled.' -ForegroundColor Green
            }
        } elseif ($Apply) {
            Write-Warning 'Not changed. Add -AllowTenantWideChange to enable it (affects all users).'
        }
    } else {
        Write-Host 'Anonymous join is allowed tenant-wide.' -ForegroundColor Green
    }

    Write-Section 'Existing meeting policies'
    $policies = @(Get-CsTeamsMeetingPolicy)
    $policies | Select-Object Identity, AllowAnonymousUsersToJoinMeeting, AnonymousUserAuthenticationMethod,
        AutoAdmittedUsers, AllowPSTNUsersToBypassLobby, AllowAnonymousUsersToStartMeeting |
        Sort-Object Identity | Format-Table -AutoSize
    foreach ($p in $policies) {
        foreach ($s in 'AllowAnonymousUsersToJoinMeeting', 'AnonymousUserAuthenticationMethod', 'AutoAdmittedUsers') {
            Add-AuditRecord 'Existing policy' $p.Identity $s $p.$s 'Informational' 'Inventory'
        }
    }

    Write-Section 'Dedicated policy'
    $target = $policies | Where-Object { $_.Identity -in @($PolicyName, "Tag:$PolicyName") } | Select-Object -First 1
    if ($target) {
        Write-Host "Found: $($target.Identity)"
        foreach ($k in $Desired.Keys) { Compare-Setting 'Target policy' $target.Identity $k $target.$k $Desired[$k] }
    } else {
        Write-Warning "Policy '$PolicyName' does not exist yet."
        Add-AuditRecord 'Target policy' $PolicyName 'PolicyExists' $false $true 'Create required'
    }

    if (-not $Apply) {
        Write-Section 'AUDIT ONLY - no changes made'
        Write-Host "Review the CSV, then re-run with -Apply (add -WhatIf first to preview)." -ForegroundColor Yellow
        return
    }

    Write-Section 'Apply'
    $settings = @{}
    foreach ($k in $Desired.Keys) { $settings[$k] = $Desired[$k] }
    if (-not $target) {
        if ($PSCmdlet.ShouldProcess($PolicyName, 'Create Teams meeting policy')) {
            New-CsTeamsMeetingPolicy -Identity $PolicyName `
                -Description 'External attendees can join without lobby or email verification. Assigned to specific organizers only.' `
                @settings | Out-Null
            Write-Host "Created: $PolicyName" -ForegroundColor Green
        }
    } elseif ($PSCmdlet.ShouldProcess($target.Identity, 'Update Teams meeting policy')) {
        Set-CsTeamsMeetingPolicy -Identity $target.Identity @settings
        Write-Host "Updated: $($target.Identity)" -ForegroundColor Green
    }

    if ($PSCmdlet.ShouldProcess($Organizer, "Assign meeting policy '$PolicyName'")) {
        Grant-CsTeamsMeetingPolicy -Identity $Organizer -PolicyName $PolicyName
        Write-Host "Assigned '$PolicyName' to $Organizer." -ForegroundColor Green
    }

    if ($WhatIfPreference) { return }

    Write-Section 'Validation'
    $vp = Get-CsTeamsMeetingPolicy -Identity $PolicyName
    $vu = Get-CsOnlineUser -Identity $Organizer
    $failures = @()
    foreach ($k in $Desired.Keys) {
        if ([string]$vp.$k -ne [string]$Desired[$k]) { $failures += "$k is '$($vp.$k)', expected '$($Desired[$k])'." }
    }
    if (([string]$vu.TeamsMeetingPolicy -replace '^Tag:', '') -ne $PolicyName) {
        $failures += 'Organizer does not show the new policy yet (assignment can take time to replicate).'
    }
    if ($failures) { $failures | ForEach-Object { Write-Warning $_ } }
    else { Write-Host 'Validation passed.' -ForegroundColor Green }
}
finally {
    $Audit | Export-Csv -Path $ReportPath -NoTypeInformation -Encoding UTF8
    Write-Host "Audit report: $ReportPath"
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
