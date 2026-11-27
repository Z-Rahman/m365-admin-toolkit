<#
.SYNOPSIS
    Audits Full Access, Send As and Send on Behalf permissions on Exchange Online mailboxes.

.DESCRIPTION
    Read-only. Lists every explicit delegate permission on user and shared mailboxes so
    you can spot over-shared mailboxes, leftover access from departed staff, and
    unexpected Send As rights. Inherited and self permissions are excluded.

    Requires the ExchangeOnlineManagement module and an account with at least the
    View-Only Recipients role.

.PARAMETER Identity
    One or more mailboxes to audit. If omitted, all user and shared mailboxes are audited.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.EXAMPLE
    .\Get-MailboxPermissionAudit.ps1

.EXAMPLE
    .\Get-MailboxPermissionAudit.ps1 -Identity accounting@contoso.com, ceo@contoso.com
#>
[CmdletBinding()]
param(
    [string[]]$Identity,
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output')
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    throw "ExchangeOnlineManagement module not found. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
}

if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    Connect-ExchangeOnline -ShowBanner:$false
}

$mailboxes = if ($Identity) {
    $Identity | ForEach-Object { Get-EXOMailbox -Identity $_ -Properties GrantSendOnBehalfTo }
} else {
    Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox -Properties GrantSendOnBehalfTo
}

$results = [System.Collections.Generic.List[object]]::new()
$i = 0

foreach ($mbx in $mailboxes) {
    $i++
    Write-Progress -Activity 'Auditing mailbox permissions' -Status $mbx.PrimarySmtpAddress -PercentComplete (($i / @($mailboxes).Count) * 100)

    # Full Access
    Get-EXOMailboxPermission -Identity $mbx.Identity |
        Where-Object { -not $_.IsInherited -and $_.User -notlike 'NT AUTHORITY\*' } |
        ForEach-Object {
            $results.Add([PSCustomObject]@{
                Mailbox     = $mbx.PrimarySmtpAddress
                MailboxType = $mbx.RecipientTypeDetails
                # A raw SID usually means the delegate account was deleted - flag it for clean-up
                Delegate    = if ($_.User -like 'S-1-5-*') { "$($_.User) (orphaned)" } else { $_.User }
                Permission  = ($_.AccessRights -join ', ')
            })
        }

    # Send As
    Get-EXORecipientPermission -Identity $mbx.Identity |
        Where-Object { -not $_.IsInherited -and $_.Trustee -notlike 'NT AUTHORITY\*' } |
        ForEach-Object {
            $results.Add([PSCustomObject]@{
                Mailbox     = $mbx.PrimarySmtpAddress
                MailboxType = $mbx.RecipientTypeDetails
                Delegate    = $_.Trustee
                Permission  = 'SendAs'
            })
        }

    # Send on Behalf
    foreach ($delegate in $mbx.GrantSendOnBehalfTo) {
        $results.Add([PSCustomObject]@{
            Mailbox     = $mbx.PrimarySmtpAddress
            MailboxType = $mbx.RecipientTypeDetails
            Delegate    = $delegate
            Permission  = 'SendOnBehalf'
        })
    }
}
Write-Progress -Activity 'Auditing mailbox permissions' -Completed

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("MailboxPermissions_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date))
$results | Sort-Object Mailbox, Permission | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

Write-Host ''
Write-Host 'Mailbox Permission Audit' -ForegroundColor Cyan
Write-Host ("  Mailboxes audited     : {0}" -f @($mailboxes).Count)
Write-Host ("  Delegate entries      : {0}" -f $results.Count)
Write-Host ("  Mailboxes with access : {0}" -f @($results | Select-Object -ExpandProperty Mailbox -Unique).Count)
Write-Host ("  Report                : {0}" -f $file)
