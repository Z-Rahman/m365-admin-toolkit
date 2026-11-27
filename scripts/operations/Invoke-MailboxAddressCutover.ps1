#requires -Version 7.2
#requires -Modules ExchangeOnlineManagement, Microsoft.Graph.Authentication, Microsoft.Graph.Users

<#
.SYNOPSIS
    Moves a primary email address and sign-in name from a shared mailbox to a
    user's licensed mailbox, and keeps the shared mailbox as an archive.

.DESCRIPTION
    Typical scenario: a user has two mailboxes after a merger or rebrand.
      - A licensed mailbox on the old domain (the one they use every day).
      - A shared mailbox that owns the address they now want (the new domain).

    This script:
      1. Validates both objects by Entra object ID and Exchange GUID.
      2. Stops if either identity is synchronized from on-premises AD.
      3. Gives the shared mailbox a new archive address and makes it primary.
      4. Releases the desired address from the shared mailbox.
      5. Adds the desired address to the licensed mailbox and makes it primary.
      6. Keeps the old address as an alias on the licensed mailbox.
      7. Changes the shared object's UPN to the archive address, then the
         licensed user's UPN to the desired address.
      8. Ensures the user keeps Full Access and Send As on the archive.
      9. Validates the result and writes before/after state to JSON.

    Safety:
      - READ-ONLY preflight unless -Execute is supplied.
      - Requires a typed confirmation phrase before any change.
      - Restartable: every step checks current state first, so the script can be
        re-run safely after a partial or interrupted cutover.
      - Never merges, copies or deletes mailbox content.
      - Never adds or removes licences.

.PARAMETER LicensedObjectId
    Entra object ID of the user's licensed account.

.PARAMETER SharedObjectId
    Entra object ID of the shared mailbox that currently owns the desired address.

.PARAMETER LicensedExchangeGuid
    Exchange GUID of the licensed mailbox (Get-EXOMailbox <id> | Select ExchangeGuid).

.PARAMETER SharedExchangeGuid
    Exchange GUID of the shared mailbox.

.PARAMETER OldAddress
    The licensed mailbox's current primary address. Kept as an alias.

.PARAMETER DesiredAddress
    The address that becomes the licensed mailbox's primary SMTP and UPN.

.PARAMETER ArchiveAddress
    The new primary SMTP and UPN for the shared (archive) mailbox.

.PARAMETER ExpectedLicenseCount
    Optional. If set, the licensed account must have exactly this many licences
    before and after the change.

.PARAMETER MinimumLicensedItemCount
    Optional safety check. Stop if the licensed mailbox has fewer items than this.

.PARAMETER MinimumArchiveItemCount
    Optional safety check. Stop if the shared mailbox has fewer items than this.

.PARAMETER OutputRoot
    Folder for the transcript and JSON state files. Default C:\Scripts

.PARAMETER Execute
    Make the changes. Without this switch the script only validates and reports.

.EXAMPLE
    # Preflight only - no changes
    .\Invoke-MailboxAddressCutover.ps1 `
        -LicensedObjectId     00000000-0000-0000-0000-000000000001 `
        -SharedObjectId       00000000-0000-0000-0000-000000000002 `
        -LicensedExchangeGuid 00000000-0000-0000-0000-00000000000a `
        -SharedExchangeGuid   00000000-0000-0000-0000-00000000000b `
        -OldAddress     jane.doe@oldbrand.example `
        -DesiredAddress jane@newbrand.example `
        -ArchiveAddress jane.archive@newbrand.example

.EXAMPLE
    # Same parameters plus -Execute to perform the cutover
    .\Invoke-MailboxAddressCutover.ps1 @params -Execute

.NOTES
    Rollback: the before-state JSON records every address, UPN and permission.
    Reverse the steps in order (licensed UPN, licensed primary SMTP, remove the
    desired address, restore it on the shared mailbox, shared UPN). Do it by hand
    and check each step. Do not script a blind rollback after a partial run.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][Guid]$LicensedObjectId,
    [Parameter(Mandatory)][Guid]$SharedObjectId,
    [Parameter(Mandatory)][Guid]$LicensedExchangeGuid,
    [Parameter(Mandatory)][Guid]$SharedExchangeGuid,

    [Parameter(Mandatory)][string]$OldAddress,
    [Parameter(Mandatory)][string]$DesiredAddress,
    [Parameter(Mandatory)][string]$ArchiveAddress,

    [int]$ExpectedLicenseCount = -1,
    [int]$MinimumLicensedItemCount = 0,
    [int]$MinimumArchiveItemCount = 0,

    [string]$OutputRoot = 'C:\Scripts',

    [switch]$Execute
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

$LicensedId   = $LicensedObjectId.ToString()
$SharedId     = $SharedObjectId.ToString()
$LicensedGuid = $LicensedExchangeGuid.ToString()
$SharedGuid   = $SharedExchangeGuid.ToString()
$Phrase       = 'CONFIRM MAILBOX CUTOVER'

$OutputFolder = Join-Path $OutputRoot ("MailboxCutover-{0:yyyyMMdd-HHmmss}" -f (Get-Date))
New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null

$TranscriptPath = Join-Path $OutputFolder 'Transcript.txt'
$BeforePath     = Join-Path $OutputFolder 'State-Before.json'
$AfterPath      = Join-Path $OutputFolder 'State-After.json'

Start-Transcript -Path $TranscriptPath -Force | Out-Null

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

function ConvertTo-NormalizedSmtp {
    param([Parameter(Mandatory)][string]$Address)
    ($Address -replace '^(?i)smtp:', '').Trim().ToLowerInvariant()
}

function Get-AddressOwner {
    # Returns every recipient that holds the address (primary or alias)
    param([Parameter(Mandatory)][string]$Address)
    $target = ConvertTo-NormalizedSmtp $Address
    @(Get-EXORecipient -Filter "EmailAddresses -eq 'smtp:$target'" -ResultSize Unlimited `
        -Properties DisplayName, PrimarySmtpAddress, ExchangeGuid, ExternalDirectoryObjectId, RecipientTypeDetails)
}

function Test-MailboxHasAddress {
    param(
        [Parameter(Mandatory)][string]$Identity,
        [Parameter(Mandatory)][string]$Address
    )
    $target = ConvertTo-NormalizedSmtp $Address
    $mbx    = Get-EXOMailbox -Identity $Identity -Properties EmailAddresses
    @($mbx.EmailAddresses | ForEach-Object { ConvertTo-NormalizedSmtp $_.ToString() }) -contains $target
}

function Wait-Until {
    param(
        [Parameter(Mandatory)][scriptblock]$Condition,
        [Parameter(Mandatory)][string]$Description,
        [int]$TimeoutSeconds = 600,
        [int]$IntervalSeconds = 10
    )
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    do {
        try {
            if (& $Condition) {
                Write-Host "$Description - confirmed." -ForegroundColor Green
                return $true
            }
        } catch {
            Write-Verbose $_.Exception.Message
        }
        Write-Host "Waiting: $Description..." -ForegroundColor Yellow
        Start-Sleep -Seconds $IntervalSeconds
    } while ((Get-Date) -lt $deadline)
    $false
}

function Get-MailboxState {
    param([Parameter(Mandatory)][string]$Identity)
    $mbx = Get-EXOMailbox -Identity $Identity -Properties DisplayName, UserPrincipalName, PrimarySmtpAddress,
        EmailAddresses, RecipientTypeDetails, ExchangeGuid, ExternalDirectoryObjectId,
        ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward, LitigationHoldEnabled
    $stats = Get-EXOMailboxStatistics -Identity $Identity

    [pscustomobject]@{
        DisplayName                = $mbx.DisplayName
        UserPrincipalName          = $mbx.UserPrincipalName
        PrimarySmtpAddress         = $mbx.PrimarySmtpAddress.ToString()
        RecipientTypeDetails       = $mbx.RecipientTypeDetails.ToString()
        ExchangeGuid               = $mbx.ExchangeGuid.ToString()
        ExternalDirectoryObjectId  = $mbx.ExternalDirectoryObjectId
        EmailAddresses             = @($mbx.EmailAddresses | ForEach-Object { $_.ToString() })
        ForwardingAddress          = [string]$mbx.ForwardingAddress
        ForwardingSmtpAddress      = [string]$mbx.ForwardingSmtpAddress
        DeliverToMailboxAndForward = $mbx.DeliverToMailboxAndForward
        LitigationHoldEnabled      = $mbx.LitigationHoldEnabled
        ItemCount                  = $stats.ItemCount
        TotalItemSize              = $stats.TotalItemSize.ToString()
    }
}

function Get-UserState {
    param([Parameter(Mandatory)][string]$ObjectId)
    $u = Get-MgUser -UserId $ObjectId -Property Id, DisplayName, UserPrincipalName, Mail,
        AccountEnabled, AssignedLicenses, ProxyAddresses, OnPremisesSyncEnabled

    [pscustomobject]@{
        Id                    = $u.Id
        DisplayName           = $u.DisplayName
        UserPrincipalName     = $u.UserPrincipalName
        Mail                  = $u.Mail
        AccountEnabled        = $u.AccountEnabled
        LicenseCount          = @($u.AssignedLicenses).Count
        LicenseSkuIds         = @($u.AssignedLicenses | ForEach-Object { $_.SkuId.ToString() })
        ProxyAddresses        = @($u.ProxyAddresses)
        OnPremisesSyncEnabled = $u.OnPremisesSyncEnabled
    }
}

# -------------------------------------------------------------------
# Main
# -------------------------------------------------------------------

try {
    Write-Section 'Connect to Microsoft 365'
    Connect-ExchangeOnline -ShowBanner:$false -ShowProgress:$false
    Connect-MgGraph -Scopes 'User.ReadWrite.All', 'Directory.Read.All' -NoWelcome
    Write-Host 'Connected.' -ForegroundColor Green

    Write-Section 'Capture current state'
    $licensedMbx  = Get-MailboxState $LicensedId
    $sharedMbx    = Get-MailboxState $SharedId
    $licensedUser = Get-UserState $LicensedId
    $sharedUser   = Get-UserState $SharedId

    [ordered]@{
        CapturedAt        = Get-Date
        LicensedMailbox   = $licensedMbx
        ArchiveMailbox    = $sharedMbx
        LicensedUser      = $licensedUser
        ArchiveUser       = $sharedUser
        DesiredOwners     = @(Get-AddressOwner $DesiredAddress | Select-Object DisplayName, PrimarySmtpAddress, ExchangeGuid)
    } | ConvertTo-Json -Depth 10 | Set-Content -Path $BeforePath -Encoding UTF8
    Write-Host "State saved: $BeforePath" -ForegroundColor Green

    Write-Section 'Validate objects'
    $blocks = @()

    if ($licensedMbx.ExchangeGuid -ne $LicensedGuid)         { $blocks += 'Licensed mailbox Exchange GUID does not match.' }
    if ($sharedMbx.ExchangeGuid -ne $SharedGuid)             { $blocks += 'Shared mailbox Exchange GUID does not match.' }
    if ($licensedMbx.ExternalDirectoryObjectId -ne $LicensedId) { $blocks += 'Licensed mailbox is not linked to the expected Entra object.' }
    if ($sharedMbx.ExternalDirectoryObjectId -ne $SharedId)     { $blocks += 'Shared mailbox is not linked to the expected Entra object.' }
    if ($licensedMbx.RecipientTypeDetails -ne 'UserMailbox') { $blocks += 'Licensed recipient is not a UserMailbox.' }
    if ($sharedMbx.RecipientTypeDetails -ne 'SharedMailbox') { $blocks += 'Archive recipient is not a SharedMailbox.' }
    if (-not $licensedUser.AccountEnabled)                   { $blocks += 'Licensed account is disabled.' }
    if ($sharedUser.AccountEnabled)                          { $blocks += 'Shared mailbox account is enabled (expected disabled).' }
    if ($licensedUser.LicenseCount -lt 1)                    { $blocks += 'Licensed account has no licences.' }
    if ($ExpectedLicenseCount -ge 0 -and $licensedUser.LicenseCount -ne $ExpectedLicenseCount) {
        $blocks += "Licensed account has $($licensedUser.LicenseCount) licences, expected $ExpectedLicenseCount."
    }
    if ($sharedUser.LicenseCount -ne 0)                      { $blocks += 'Shared mailbox account unexpectedly has licences.' }
    if ($licensedUser.OnPremisesSyncEnabled -eq $true)       { $blocks += 'Licensed account is synced from on-premises AD. Make UPN/proxy changes in AD instead.' }
    if ($sharedUser.OnPremisesSyncEnabled -eq $true)         { $blocks += 'Shared mailbox account is synced from on-premises AD. Make changes in AD instead.' }
    if ($licensedMbx.ItemCount -lt $MinimumLicensedItemCount) { $blocks += 'Licensed mailbox item count is below the safety minimum.' }
    if ($sharedMbx.ItemCount -lt $MinimumArchiveItemCount)    { $blocks += 'Archive mailbox item count is below the safety minimum.' }

    # Desired address may be on the shared mailbox (not started), nowhere (mid-run)
    # or on the licensed mailbox (done). Anything else is unsafe.
    $desiredOwners = Get-AddressOwner $DesiredAddress
    $foreign = @($desiredOwners | Where-Object { $_.ExchangeGuid.ToString() -notin @($LicensedGuid, $SharedGuid) })
    if ($foreign.Count -gt 0) { $blocks += "$DesiredAddress is held by an unrelated recipient: $($foreign.PrimarySmtpAddress -join ', ')" }

    $archiveOwners = Get-AddressOwner $ArchiveAddress
    $foreignArchive = @($archiveOwners | Where-Object { $_.ExchangeGuid.ToString() -ne $SharedGuid })
    if ($foreignArchive.Count -gt 0) { $blocks += "$ArchiveAddress is held by another recipient." }

    if ($blocks.Count -gt 0) {
        $blocks | ForEach-Object { Write-Host "  BLOCKED: $_" -ForegroundColor Red }
        throw 'Preflight validation failed. No changes were made.'
    }
    Write-Host 'All preflight checks passed.' -ForegroundColor Green

    Write-Section 'Plan'
    [pscustomobject]@{
        Mode                 = if ($Execute) { 'EXECUTE' } else { 'READ-ONLY PREFLIGHT' }
        LicensedUPN          = "$($licensedUser.UserPrincipalName)  ->  $DesiredAddress"
        LicensedPrimarySmtp  = "$($licensedMbx.PrimarySmtpAddress)  ->  $DesiredAddress"
        AliasKept            = $OldAddress
        ArchiveUPN           = "$($sharedUser.UserPrincipalName)  ->  $ArchiveAddress"
        ArchivePrimarySmtp   = "$($sharedMbx.PrimarySmtpAddress)  ->  $ArchiveAddress"
        LicensedItems        = "$($licensedMbx.ItemCount) ($($licensedMbx.TotalItemSize))"
        ArchiveItems         = "$($sharedMbx.ItemCount) ($($sharedMbx.TotalItemSize))"
        Licences             = $licensedUser.LicenseCount
    } | Format-List

    if (-not $Execute) {
        Write-Host 'PREFLIGHT PASSED. NO CHANGES WERE MADE.' -ForegroundColor Green
        Write-Host 'Re-run with -Execute to perform the cutover.' -ForegroundColor Yellow
        return
    }

    Write-Section 'Confirmation'
    Write-Host "Type exactly: $Phrase" -ForegroundColor Yellow
    if ((Read-Host 'Confirmation') -cne $Phrase) {
        throw 'Confirmation phrase did not match. No changes were made.'
    }

    # Step 1 - archive address on shared mailbox, made primary
    Write-Section 'Step 1 - set archive address on shared mailbox'
    if (-not (Test-MailboxHasAddress -Identity $SharedId -Address $ArchiveAddress)) {
        Set-Mailbox -Identity $SharedId -EmailAddresses @{ Add = "smtp:$ArchiveAddress" }
    }
    if ((Get-EXOMailbox -Identity $SharedId).PrimarySmtpAddress -ine $ArchiveAddress) {
        Set-Mailbox -Identity $SharedId -PrimarySmtpAddress $ArchiveAddress
    }
    if (-not (Wait-Until -Description "archive primary SMTP is $ArchiveAddress" -Condition {
            (Get-EXOMailbox -Identity $SharedId).PrimarySmtpAddress -ieq $ArchiveAddress })) {
        throw 'Archive primary SMTP did not update.'
    }

    # Step 2 - release desired address
    Write-Section 'Step 2 - release desired address from shared mailbox'
    if (Test-MailboxHasAddress -Identity $SharedId -Address $DesiredAddress) {
        Set-Mailbox -Identity $SharedId -EmailAddresses @{ Remove = "smtp:$DesiredAddress" }
    }
    if (-not (Wait-Until -Description "$DesiredAddress released by shared mailbox" -Condition {
            @(Get-AddressOwner $DesiredAddress | Where-Object { $_.ExchangeGuid.ToString() -eq $SharedGuid }).Count -eq 0 })) {
        throw "$DesiredAddress was not released."
    }

    # Step 3 - shared object UPN (frees the desired UPN)
    Write-Section 'Step 3 - change archive UPN'
    if ((Get-UserState $SharedId).UserPrincipalName -ine $ArchiveAddress) {
        Update-MgUser -UserId $SharedId -UserPrincipalName $ArchiveAddress
    }
    if (-not (Wait-Until -Description "archive UPN is $ArchiveAddress" -Condition {
            (Get-MgUser -UserId $SharedId -Property UserPrincipalName).UserPrincipalName -ieq $ArchiveAddress })) {
        throw 'Archive UPN did not update.'
    }

    # Step 4 - desired address on licensed mailbox, made primary, old address kept
    Write-Section 'Step 4 - assign desired address to licensed mailbox'
    if (-not (Test-MailboxHasAddress -Identity $LicensedId -Address $DesiredAddress)) {
        Set-Mailbox -Identity $LicensedId -EmailAddresses @{ Add = "smtp:$DesiredAddress" }
    }
    if ((Get-EXOMailbox -Identity $LicensedId).PrimarySmtpAddress -ine $DesiredAddress) {
        Set-Mailbox -Identity $LicensedId -PrimarySmtpAddress $DesiredAddress
    }
    if (-not (Test-MailboxHasAddress -Identity $LicensedId -Address $OldAddress)) {
        Set-Mailbox -Identity $LicensedId -EmailAddresses @{ Add = "smtp:$OldAddress" }
    }
    if (-not (Wait-Until -Description "licensed primary SMTP is $DesiredAddress" -Condition {
            (Get-EXOMailbox -Identity $LicensedId).PrimarySmtpAddress -ieq $DesiredAddress })) {
        throw 'Licensed primary SMTP did not update.'
    }

    # Step 5 - licensed UPN
    Write-Section 'Step 5 - change user sign-in name'
    if ((Get-UserState $LicensedId).UserPrincipalName -ine $DesiredAddress) {
        Update-MgUser -UserId $LicensedId -UserPrincipalName $DesiredAddress
    }
    if (-not (Wait-Until -Description "licensed UPN is $DesiredAddress" -Condition {
            (Get-MgUser -UserId $LicensedId -Property UserPrincipalName).UserPrincipalName -ieq $DesiredAddress })) {
        throw 'Licensed UPN did not update.'
    }

    # Step 6 - archive access
    Write-Section 'Step 6 - ensure access to archive mailbox'
    $userIds = @($OldAddress, $DesiredAddress, $licensedUser.UserPrincipalName, $licensedUser.DisplayName)

    $hasFull = @(Get-MailboxPermission -Identity $SharedId | Where-Object {
        -not $_.IsInherited -and $_.AccessRights -contains 'FullAccess' -and $_.User.ToString() -in $userIds })
    if ($hasFull.Count -eq 0) {
        Add-MailboxPermission -Identity $SharedId -User $LicensedId -AccessRights FullAccess `
            -InheritanceType All -AutoMapping:$true -Confirm:$false | Out-Null
    }

    $hasSendAs = @(Get-RecipientPermission -Identity $SharedId | Where-Object {
        $_.AccessRights -contains 'SendAs' -and $_.Trustee.ToString() -in $userIds })
    if ($hasSendAs.Count -eq 0) {
        Add-RecipientPermission -Identity $SharedId -Trustee $LicensedId -AccessRights SendAs -Confirm:$false | Out-Null
    }
    Write-Host 'Archive access confirmed.' -ForegroundColor Green

    # Final validation
    Write-Section 'Final validation'
    $licensedAfter = Get-MailboxState $LicensedId
    $sharedAfter   = Get-MailboxState $SharedId
    $userAfter     = Get-UserState $LicensedId
    $sharedUserAfter = Get-UserState $SharedId
    $desiredOwnersAfter = Get-AddressOwner $DesiredAddress
    $oldOwnersAfter     = Get-AddressOwner $OldAddress
    $archiveOwnersAfter = Get-AddressOwner $ArchiveAddress

    [ordered]@{
        CompletedAt     = Get-Date
        LicensedMailbox = $licensedAfter
        ArchiveMailbox  = $sharedAfter
        LicensedUser    = $userAfter
        ArchiveUser     = $sharedUserAfter
    } | ConvertTo-Json -Depth 10 | Set-Content -Path $AfterPath -Encoding UTF8

    $failures = @()
    if ($userAfter.UserPrincipalName -ine $DesiredAddress)         { $failures += 'Licensed UPN incorrect.' }
    if ($licensedAfter.PrimarySmtpAddress -ine $DesiredAddress)    { $failures += 'Licensed primary SMTP incorrect.' }
    if ($sharedUserAfter.UserPrincipalName -ine $ArchiveAddress)   { $failures += 'Archive UPN incorrect.' }
    if ($sharedAfter.PrimarySmtpAddress -ine $ArchiveAddress)      { $failures += 'Archive primary SMTP incorrect.' }
    if ($licensedAfter.ExchangeGuid -ne $LicensedGuid)             { $failures += 'Licensed Exchange GUID changed.' }
    if ($sharedAfter.ExchangeGuid -ne $SharedGuid)                 { $failures += 'Archive Exchange GUID changed.' }
    if ($userAfter.LicenseCount -ne $licensedUser.LicenseCount)    { $failures += 'Licence count changed.' }
    if ($licensedAfter.ItemCount -lt $MinimumLicensedItemCount)    { $failures += 'Licensed item count below minimum.' }
    if ($sharedAfter.ItemCount -lt $MinimumArchiveItemCount)       { $failures += 'Archive item count below minimum.' }
    if ($desiredOwnersAfter.Count -ne 1 -or $desiredOwnersAfter[0].ExchangeGuid.ToString() -ne $LicensedGuid) { $failures += "$DesiredAddress not uniquely on licensed mailbox." }
    if ($oldOwnersAfter.Count -ne 1 -or $oldOwnersAfter[0].ExchangeGuid.ToString() -ne $LicensedGuid)         { $failures += "$OldAddress not uniquely on licensed mailbox." }
    if ($archiveOwnersAfter.Count -ne 1 -or $archiveOwnersAfter[0].ExchangeGuid.ToString() -ne $SharedGuid)   { $failures += "$ArchiveAddress not uniquely on archive mailbox." }

    if ($failures.Count -gt 0) {
        $failures | ForEach-Object { Write-Host "  FAILED: $_" -ForegroundColor Red }
        throw "Changes applied but validation failed. Review $AfterPath before doing anything else."
    }

    Write-Host ''
    Write-Host 'CUTOVER SUCCESSFUL' -ForegroundColor Green
    Write-Host "  Sign-in / primary : $DesiredAddress"
    Write-Host "  Alias kept        : $OldAddress"
    Write-Host "  Archive mailbox   : $ArchiveAddress"
    Write-Host "  Report            : $AfterPath"
}
catch {
    Write-Host ''
    Write-Host "STOPPED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "The script is restartable. Review $TranscriptPath, fix the cause, then re-run." -ForegroundColor Yellow
    throw
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
    try { Stop-Transcript | Out-Null } catch { }
}
