#requires -Version 5.1
<#
.SYNOPSIS
    Read-only discovery before merging or re-pointing two (or more) email identities
    in Microsoft 365 - for example after a rebrand, merger, or a user who ended up
    with two mailboxes.

.DESCRIPTION
    READ-ONLY. Nothing in the tenant or Active Directory is changed.

    For every address you supply, the script collects:
      - Which Exchange recipient(s) own the address (primary or alias)
      - Mailbox type, size, item counts, deleted items, archive status
      - Forwarding, retention, litigation hold and in-place hold settings
      - Folder statistics, inbox rules (including hidden), Full Access and Send As
      - Entra ID user objects, UPN, sync state, licences (with SKU names)
      - On-premises AD attributes (incl. msDS-ConsistencyGuid) if the AD module is present
      - Hybrid remote-mailbox data if Get-RemoteMailbox is available
      - Soft-deleted mailboxes that still hold the address

    Everything is written to a timestamped folder as CSV/JSON, plus a transcript.
    Use the output to decide the cutover plan, then run
    operations\Invoke-MailboxAddressCutover.ps1.

.PARAMETER Address
    Two or more email addresses to investigate.

.PARAMETER OutputRoot
    Parent folder for the report folder. Defaults to the current user's Desktop.

.EXAMPLE
    .\Get-MailboxConsolidationAudit.ps1 -Address jane.doe@oldbrand.example, jane@newbrand.example

.NOTES
    Prerequisites:
      Install-Module ExchangeOnlineManagement -Scope CurrentUser
      Install-Module Microsoft.Graph -Scope CurrentUser
      (Optional) RSAT Active Directory tools for on-premises discovery

    Permissions: Exchange View-Only Recipients (or higher) and Graph
    User.Read.All, Directory.Read.All, Organization.Read.All.

    Reports contain personal data. Store them securely and never commit them to source control.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateCount(1, 20)]
    [string[]]$Address,

    [string]$OutputRoot = (Join-Path $env:USERPROFILE 'Desktop')
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

$Targets      = @($Address | ForEach-Object { $_.Trim().ToLowerInvariant() } | Select-Object -Unique)
$OutputFolder = Join-Path $OutputRoot ("Mailbox-Consolidation-Audit-{0:yyyyMMdd-HHmmss}" -f (Get-Date))
New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
Start-Transcript -Path (Join-Path $OutputFolder 'Transcript.txt') -Force | Out-Null

# -------------------------------------------------------------------
# Helpers
# -------------------------------------------------------------------

function Write-Section {
    param([Parameter(Mandatory)][string]$Title)
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
    Write-Host $Title -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
}

function Export-Report {
    # Writes CSV (default) or JSON. Empty results produce a placeholder file so gaps are visible.
    param(
        [Parameter(Mandatory)][string]$FileName,
        [AllowNull()]$InputObject,
        [switch]$Json
    )
    $path = Join-Path $OutputFolder $FileName
    if ($null -eq $InputObject -or @($InputObject).Count -eq 0) {
        'No data returned.' | Set-Content -Path $path -Encoding UTF8
    } elseif ($Json) {
        $InputObject | ConvertTo-Json -Depth 10 | Set-Content -Path $path -Encoding UTF8
    } else {
        $InputObject | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    }
}

function Get-CleanAddresses {
    param($ProxyList)
    @($ProxyList | ForEach-Object { ($_.ToString() -replace '^(?i)smtp:', '').ToLowerInvariant() })
}

function Get-MailboxAuditData {
    param(
        [Parameter(Mandatory)]$Recipient,
        [Parameter(Mandatory)][string]$Label
    )

    $mailboxTypes = 'UserMailbox', 'SharedMailbox', 'RoomMailbox', 'EquipmentMailbox',
                    'DiscoveryMailbox', 'TeamMailbox', 'SchedulingMailbox'
    if ([string]$Recipient.RecipientTypeDetails -notin $mailboxTypes) {
        Write-Warning "$Label is $($Recipient.RecipientTypeDetails), not a mailbox. Skipping mailbox detail."
        return
    }

    $id   = $Recipient.PrimarySmtpAddress.ToString()
    $safe = $Label -replace '[^A-Za-z0-9_-]', '-'
    Write-Host "Collecting mailbox data for $id..." -ForegroundColor Gray

    $mbx = Get-EXOMailbox -Identity $id -Properties DisplayName, UserPrincipalName, PrimarySmtpAddress,
        EmailAddresses, RecipientTypeDetails, ExchangeGuid, ArchiveGuid, ArchiveStatus, ArchiveName,
        ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward, LitigationHoldEnabled,
        LitigationHoldDate, LitigationHoldOwner, RetentionPolicy, RetentionHoldEnabled,
        SingleItemRecoveryEnabled, InPlaceHolds, WhenMailboxCreated, WhenSoftDeleted,
        HiddenFromAddressListsEnabled, ExternalDirectoryObjectId

    Export-Report "$safe-Mailbox-Configuration.csv" ([pscustomobject]@{
        Label                         = $Label
        DisplayName                   = $mbx.DisplayName
        UserPrincipalName             = $mbx.UserPrincipalName
        PrimarySmtpAddress            = $mbx.PrimarySmtpAddress
        RecipientTypeDetails          = $mbx.RecipientTypeDetails
        ExchangeGuid                  = $mbx.ExchangeGuid
        ExternalDirectoryObjectId     = $mbx.ExternalDirectoryObjectId
        ArchiveStatus                 = $mbx.ArchiveStatus
        ArchiveGuid                   = $mbx.ArchiveGuid
        ForwardingAddress             = $mbx.ForwardingAddress
        ForwardingSmtpAddress         = $mbx.ForwardingSmtpAddress
        DeliverToMailboxAndForward    = $mbx.DeliverToMailboxAndForward
        LitigationHoldEnabled         = $mbx.LitigationHoldEnabled
        LitigationHoldDate            = $mbx.LitigationHoldDate
        RetentionPolicy               = $mbx.RetentionPolicy
        RetentionHoldEnabled          = $mbx.RetentionHoldEnabled
        SingleItemRecoveryEnabled     = $mbx.SingleItemRecoveryEnabled
        InPlaceHolds                  = ($mbx.InPlaceHolds -join '; ')
        HiddenFromAddressLists        = $mbx.HiddenFromAddressListsEnabled
        WhenMailboxCreated            = $mbx.WhenMailboxCreated
        EmailAddresses                = ($mbx.EmailAddresses -join '; ')
    })
    Export-Report "$safe-Mailbox-Configuration.json" $mbx -Json

    try {
        $s = Get-EXOMailboxStatistics -Identity $id -Properties ItemCount, TotalItemSize, TotalDeletedItemSize,
            DeletedItemCount, LastLogonTime, LastUserActionTime, MailboxGuid
        Export-Report "$safe-Mailbox-Statistics.csv" ($s | Select-Object @{n='Label';e={$Label}}, DisplayName,
            MailboxGuid, ItemCount, TotalItemSize, DeletedItemCount, TotalDeletedItemSize, LastLogonTime, LastUserActionTime)
    } catch { Write-Warning "Mailbox statistics unavailable for $id. $($_.Exception.Message)" }

    if ($mbx.ArchiveStatus -eq 'Active') {
        try {
            $a = Get-EXOMailboxStatistics -Identity $id -Archive -Properties ItemCount, TotalItemSize,
                TotalDeletedItemSize, DeletedItemCount, MailboxGuid
            Export-Report "$safe-Archive-Statistics.csv" ($a | Select-Object @{n='Label';e={$Label}}, DisplayName,
                MailboxGuid, ItemCount, TotalItemSize, DeletedItemCount, TotalDeletedItemSize)
        } catch { Write-Warning "Archive statistics unavailable for $id." }
    }

    try {
        Export-Report "$safe-Folder-Statistics.csv" (Get-EXOMailboxFolderStatistics -Identity $id |
            Select-Object Name, FolderPath, FolderType, ItemsInFolder, ItemsInFolderAndSubfolders,
                FolderSize, FolderAndSubfolderSize, DeletedItemsInFolder, OldestItemReceivedDate, NewestItemReceivedDate)
    } catch { Write-Warning "Folder statistics unavailable for $id." }

    try {
        Export-Report "$safe-FullAccess-Permissions.csv" (Get-MailboxPermission -Identity $id |
            Where-Object { -not $_.IsInherited -and $_.User -notlike 'NT AUTHORITY\SELF' } |
            Select-Object Identity, User, AccessRights, Deny, IsInherited)
    } catch { Write-Warning "Mailbox permissions unavailable for $id." }

    try {
        Export-Report "$safe-SendAs-Permissions.csv" (Get-RecipientPermission -Identity $id |
            Where-Object { $_.Trustee -notlike 'NT AUTHORITY\SELF' } |
            Select-Object Identity, Trustee, AccessRights, IsInherited)
    } catch { Write-Warning "Send As permissions unavailable for $id." }

    try {
        Export-Report "$safe-Inbox-Rules.csv" (Get-InboxRule -Mailbox $id -IncludeHidden |
            Select-Object Name, Enabled, Priority, Description, ForwardTo, ForwardAsAttachmentTo,
                RedirectTo, DeleteMessage, MoveToFolder, StopProcessingRules)
    } catch { Write-Warning "Inbox rules unavailable for $id." }
}

function Test-MatchesTarget {
    param($Values)
    foreach ($v in @($Values)) {
        if ($v -and (($v -replace '^(?i)smtp:', '').ToLowerInvariant() -in $Targets)) { return $true }
    }
    $false
}

# -------------------------------------------------------------------
# Main
# -------------------------------------------------------------------

try {
    Write-Section 'Prerequisites'
    $required = 'ExchangeOnlineManagement', 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Users',
                'Microsoft.Graph.Identity.DirectoryManagement'
    $missing = @($required | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($missing.Count -gt 0) {
        throw "Missing modules: $($missing -join ', '). Run: Install-Module ExchangeOnlineManagement, Microsoft.Graph -Scope CurrentUser"
    }

    Write-Section 'Connect (read-only scopes)'
    Connect-ExchangeOnline -ShowBanner:$false -ShowProgress:$false
    Connect-MgGraph -Scopes 'User.Read.All', 'Directory.Read.All', 'Organization.Read.All' -NoWelcome
    Write-Host "Graph account: $((Get-MgContext).Account)" -ForegroundColor Green

    Write-Section 'Tenant'
    $org = Get-MgOrganization -Property Id, DisplayName, VerifiedDomains, OnPremisesSyncEnabled
    $tenant = [pscustomobject]@{
        TenantId              = $org.Id
        DisplayName           = $org.DisplayName
        OnPremisesSyncEnabled = $org.OnPremisesSyncEnabled
        VerifiedDomains       = ($org.VerifiedDomains | ForEach-Object { "$($_.Name) [Default=$($_.IsDefault)]" }) -join '; '
    }
    $tenant | Format-List
    Export-Report 'Tenant-Summary.csv' $tenant

    Write-Section 'Exchange address ownership'
    $recipients = foreach ($t in $Targets) {
        Get-EXORecipient -Filter "EmailAddresses -eq 'smtp:$t'" -ResultSize Unlimited -Properties DisplayName,
            Alias, RecipientType, RecipientTypeDetails, PrimarySmtpAddress, EmailAddresses, ExternalEmailAddress,
            Guid, ExchangeGuid, ExternalDirectoryObjectId
    }
    $recipients = @($recipients | Where-Object { $_ } | Sort-Object Guid -Unique)

    $ownership = foreach ($r in $recipients) {
        foreach ($p in @($r.EmailAddresses)) {
            $proxy = $p.ToString()
            $clean = ($proxy -replace '^(?i)smtp:', '').ToLowerInvariant()
            if ($clean -in $Targets) {
                [pscustomobject]@{
                    Address              = $clean
                    IsPrimary            = $proxy -cmatch '^SMTP:'
                    OwnerDisplayName     = $r.DisplayName
                    OwnerType            = $r.RecipientTypeDetails
                    OwnerPrimarySmtp     = $r.PrimarySmtpAddress
                    OwnerExchangeGuid    = $r.ExchangeGuid
                    OwnerEntraObjectId   = $r.ExternalDirectoryObjectId
                }
            }
        }
    }
    $ownership | Sort-Object Address | Format-Table -AutoSize
    Export-Report 'Address-Ownership.csv' $ownership
    Export-Report 'Exchange-Recipients.json' $recipients -Json

    $unowned = @($Targets | Where-Object { $_ -notin @($ownership.Address) })
    foreach ($u in $unowned) { Write-Warning "$u is not assigned to any Exchange recipient." }

    Write-Section 'Mailbox details'
    $i = 0
    foreach ($r in $recipients) {
        $i++
        Get-MailboxAuditData -Recipient $r -Label ("Recipient{0}-{1}" -f $i, $r.Alias)
    }

    Write-Section 'Entra ID users'
    $userProps = 'Id', 'DisplayName', 'UserPrincipalName', 'Mail', 'ProxyAddresses', 'AccountEnabled', 'UserType',
                 'CreatedDateTime', 'OnPremisesSyncEnabled', 'OnPremisesImmutableId', 'OnPremisesDistinguishedName',
                 'OnPremisesSamAccountName', 'OnPremisesUserPrincipalName', 'AssignedLicenses'
    $entraUsers = @(Get-MgUser -All -Property $userProps | Where-Object {
        Test-MatchesTarget (@($_.UserPrincipalName, $_.Mail) + @($_.ProxyAddresses))
    })
    $entraUsers | Select-Object DisplayName, UserPrincipalName, AccountEnabled, OnPremisesSyncEnabled,
        @{n='Licences';e={@($_.AssignedLicenses).Count}} | Format-Table -AutoSize
    Export-Report 'Entra-Users.csv' ($entraUsers | Select-Object DisplayName, Id, UserPrincipalName, Mail,
        AccountEnabled, UserType, CreatedDateTime, OnPremisesSyncEnabled, OnPremisesImmutableId,
        OnPremisesDistinguishedName, OnPremisesSamAccountName, OnPremisesUserPrincipalName,
        @{n='LicenceCount';e={@($_.AssignedLicenses).Count}}, @{n='ProxyAddresses';e={$_.ProxyAddresses -join '; '}})
    Export-Report 'Entra-Users.json' $entraUsers -Json

    Write-Section 'Licence assignments'
    $skuNames = @{}
    Get-MgSubscribedSku -All | ForEach-Object { $skuNames[$_.SkuId.ToString()] = $_.SkuPartNumber }
    $licences = foreach ($u in $entraUsers) {
        if (@($u.AssignedLicenses).Count -eq 0) {
            [pscustomobject]@{ UserPrincipalName = $u.UserPrincipalName; ObjectId = $u.Id; Sku = 'UNLICENSED'; DisabledPlans = $null }
        } else {
            foreach ($l in $u.AssignedLicenses) {
                [pscustomobject]@{
                    UserPrincipalName = $u.UserPrincipalName
                    ObjectId          = $u.Id
                    Sku               = $skuNames[$l.SkuId.ToString()]
                    DisabledPlans     = ($l.DisabledPlans -join '; ')
                }
            }
        }
    }
    $licences | Format-Table -AutoSize
    Export-Report 'Licence-Assignments.csv' $licences

    Write-Section 'On-premises Active Directory (optional)'
    if (Get-Module -ListAvailable -Name ActiveDirectory) {
        Import-Module ActiveDirectory
        # LDAP filter keeps this fast on large directories
        $ldapParts = foreach ($t in $Targets) { "(mail=$t)(userPrincipalName=$t)(proxyAddresses=smtp:$t)" }
        $adUsers = @(Get-ADUser -LDAPFilter "(|$($ldapParts -join ''))" -Properties mail, proxyAddresses,
            userPrincipalName, Enabled, ObjectGUID, 'msDS-ConsistencyGuid', targetAddress, legacyExchangeDN,
            mailNickname, msExchRecipientTypeDetails, msExchRemoteRecipientType, whenCreated, whenChanged)

        $adSummary = foreach ($ad in $adUsers) {
            $cg = $ad.'msDS-ConsistencyGuid'
            [pscustomobject]@{
                Name                       = $ad.Name
                Enabled                    = $ad.Enabled
                SamAccountName             = $ad.SamAccountName
                UserPrincipalName          = $ad.UserPrincipalName
                Mail                       = $ad.mail
                TargetAddress              = $ad.targetAddress
                ObjectGuid                 = $ad.ObjectGUID
                # msDS-ConsistencyGuid is stored as 16 bytes; this is the sourceAnchor Entra Connect matches on
                ConsistencyGuid            = if ($cg) { [Guid]::new([byte[]]$cg) } else { $null }
                DistinguishedName          = $ad.DistinguishedName
                MsExchRecipientTypeDetails = $ad.msExchRecipientTypeDetails
                MsExchRemoteRecipientType  = $ad.msExchRemoteRecipientType
                ProxyAddresses             = ($ad.proxyAddresses -join '; ')
            }
        }
        $adSummary | Format-Table Name, SamAccountName, UserPrincipalName, Enabled -AutoSize
        Export-Report 'OnPrem-AD-Users.csv' $adSummary

        if (Get-Command Get-RemoteMailbox -ErrorAction SilentlyContinue) {
            $remote = foreach ($ad in $adUsers) {
                try {
                    Get-RemoteMailbox -Identity $ad.DistinguishedName | Select-Object Name, Alias, UserPrincipalName,
                        PrimarySmtpAddress, RemoteRoutingAddress, RecipientTypeDetails, ExchangeGuid, ArchiveGuid
                } catch { Write-Warning "No remote mailbox for $($ad.Name)." }
            }
            Export-Report 'OnPrem-Remote-Mailboxes.csv' $remote
        } else {
            Write-Warning 'Get-RemoteMailbox not available. Run from the Exchange Management Shell for hybrid attributes.'
        }
    } else {
        Write-Warning 'ActiveDirectory module not found. On-premises discovery skipped.'
    }

    Write-Section 'Soft-deleted mailboxes'
    $softDeleted = @(Get-EXOMailbox -SoftDeletedMailbox -ResultSize Unlimited -Properties DisplayName,
        PrimarySmtpAddress, EmailAddresses, ExchangeGuid, WhenSoftDeleted |
        Where-Object { Test-MatchesTarget (Get-CleanAddresses $_.EmailAddresses) } |
        Select-Object DisplayName, PrimarySmtpAddress, ExchangeGuid, WhenSoftDeleted,
            @{n='EmailAddresses';e={$_.EmailAddresses -join '; '}})
    Export-Report 'Soft-Deleted-Mailboxes.csv' $softDeleted

    Write-Section 'Summary'
    $summary = [pscustomobject]@{
        AuditDate              = Get-Date
        AddressesChecked       = $Targets -join '; '
        UnassignedAddresses    = $unowned -join '; '
        ExchangeRecipients     = $recipients.Count
        EntraUsers             = $entraUsers.Count
        SoftDeletedMatches     = $softDeleted.Count
        TenantDirSyncEnabled   = $org.OnPremisesSyncEnabled
        ReportFolder           = $OutputFolder
    }
    $summary | Format-List
    Export-Report 'Summary.csv' $summary
    Write-Host 'Audit complete. No changes were made.' -ForegroundColor Green
}
catch {
    Write-Host "AUDIT FAILED: $($_.Exception.Message)" -ForegroundColor Red
    $_ | Format-List * -Force | Out-String | Set-Content -Path (Join-Path $OutputFolder 'Audit-Error.txt') -Encoding UTF8
    throw
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
    try { Stop-Transcript | Out-Null } catch { }
}
