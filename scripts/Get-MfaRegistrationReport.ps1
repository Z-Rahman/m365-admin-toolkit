<#
.SYNOPSIS
    Reports MFA registration status for every user in a Microsoft 365 tenant.

.DESCRIPTION
    Read-only. Pulls the Entra ID authentication-methods registration report through
    Microsoft Graph and flags users who are not MFA-registered, with extra attention
    on administrators. Exports a CSV and prints a summary.

    Required Graph permissions (delegated): AuditLog.Read.All, UserAuthenticationMethod.Read.All
    Requires an Entra ID P1/P2 licence for the registration-details report.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.PARAMETER AdminsOnly
    Only report users that hold an admin role.

.EXAMPLE
    .\Get-MfaRegistrationReport.ps1

.EXAMPLE
    .\Get-MfaRegistrationReport.ps1 -AdminsOnly -OutputPath C:\Reports
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output'),
    [switch]$AdminsOnly
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Reports)) {
    throw "Microsoft.Graph module not found. Install it with: Install-Module Microsoft.Graph -Scope CurrentUser"
}

Connect-MgGraph -Scopes 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All' -NoWelcome

Write-Verbose 'Retrieving authentication method registration details...'
$details = Get-MgReportAuthenticationMethodUserRegistrationDetail -All

if ($AdminsOnly) {
    $details = $details | Where-Object { $_.IsAdmin }
}

$report = foreach ($d in $details) {
    [PSCustomObject]@{
        UserPrincipalName   = $d.UserPrincipalName
        DisplayName         = $d.UserDisplayName
        IsAdmin             = $d.IsAdmin
        MfaRegistered       = $d.IsMfaRegistered
        MfaCapable          = $d.IsMfaCapable
        PasswordlessCapable = $d.IsPasswordlessCapable
        SsprRegistered      = $d.IsSsprRegistered
        DefaultMfaMethod    = $d.DefaultMfaMethod
        MethodsRegistered   = ($d.MethodsRegistered -join '; ')
        Risk                = if ($d.IsAdmin -and -not $d.IsMfaRegistered) { 'CRITICAL' }
                              elseif (-not $d.IsMfaRegistered) { 'HIGH' }
                              else { 'OK' }
    }
}

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("MfaRegistration_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date))
$report | Sort-Object Risk, UserPrincipalName | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

$total     = @($report).Count
$noMfa     = @($report | Where-Object { -not $_.MfaRegistered }).Count
$adminGaps = @($report | Where-Object { $_.Risk -eq 'CRITICAL' }).Count

Write-Host ''
Write-Host 'MFA Registration Summary' -ForegroundColor Cyan
Write-Host ("  Users checked        : {0}" -f $total)
Write-Host ("  Not MFA-registered   : {0}" -f $noMfa)
Write-Host ("  Admins without MFA   : {0}" -f $adminGaps) -ForegroundColor ($(if ($adminGaps) { 'Red' } else { 'Green' }))
Write-Host ("  Report               : {0}" -f $file)
