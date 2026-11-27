# M365 Admin Toolkit

PowerShell scripts for auditing and operating Microsoft 365, Entra ID, Exchange Online, Intune and Windows endpoints.

- **Audit scripts** (`scripts/`) are the checks I run at the start of a Microsoft 365 security or clean-up engagement. They **only read** tenant data. Each exports a timestamped CSV and prints a short summary, so findings are easy to hand to a client or compare before and after remediation.
- **Operations scripts** (`scripts/operations/`) make controlled changes. Each one validates first, logs everything, and refuses to act on unexpected state.

## Audit scripts (read-only)

| Script | What it answers | Module | Permissions |
|---|---|---|---|
| [`Get-MfaRegistrationReport.ps1`](scripts/Get-MfaRegistrationReport.ps1) | Who is not registered for MFA, and are any of them admins? | Microsoft.Graph | `AuditLog.Read.All`, `UserAuthenticationMethod.Read.All` |
| [`Get-InactiveUserReport.ps1`](scripts/Get-InactiveUserReport.ps1) | Which enabled accounts haven't signed in for 90+ days, and are they still licensed? | Microsoft.Graph | `User.Read.All`, `AuditLog.Read.All` |
| [`Get-LicenseUsageReport.ps1`](scripts/Get-LicenseUsageReport.ps1) | Are we paying for seats nobody uses, or over-allocated? | Microsoft.Graph | `Organization.Read.All` |
| [`Get-MailboxPermissionAudit.ps1`](scripts/Get-MailboxPermissionAudit.ps1) | Who has Full Access, Send As or Send on Behalf to which mailboxes? | ExchangeOnlineManagement | View-Only Recipients role |
| [`Test-EmailAuthentication.ps1`](scripts/Test-EmailAuthentication.ps1) | Are SPF, DKIM and DMARC set up correctly for our domains? | None (DNS only) | None |
| [`Get-IntuneComplianceReport.ps1`](scripts/Get-IntuneComplianceReport.ps1) | Which devices are non-compliant, unencrypted or not checking in? | Microsoft.Graph | `DeviceManagementManagedDevices.Read.All` |
| [`Get-MailboxConsolidationAudit.ps1`](scripts/Get-MailboxConsolidationAudit.ps1) | Before merging two identities: who owns each address, mailbox sizes, holds, rules, permissions, licences, AD/hybrid attributes, soft-deleted conflicts | ExchangeOnlineManagement, Microsoft.Graph, optional ActiveDirectory | `User.Read.All`, `Directory.Read.All`, `Organization.Read.All` |

### Network (read-only)

| Script | What it answers |
|---|---|
| [`network/Get-UniFiProtectCameraInventory.ps1`](scripts/network/Get-UniFiProtectCameraInventory.ps1) | Every UniFi Protect camera's name, IP, MAC, model, firmware, connection state and recording mode, exported to CSV/JSON. Credentials are prompted for and never stored. |

## Operations scripts

| Script | What it does | Safety controls |
|---|---|---|
| [`Invoke-MailboxAddressCutover.ps1`](scripts/operations/Invoke-MailboxAddressCutover.ps1) | Moves a primary address and sign-in name from a shared mailbox to the user's licensed mailbox, keeps the old address as an alias, and keeps the shared mailbox as an archive. Common after a rebrand or merger. | Preflight-only unless `-Execute`; typed confirmation; validates object IDs and Exchange GUIDs; blocks on directory-synced objects; restartable after a partial run; never moves or deletes mail or licences; before/after JSON |
| [`Install-Sage300CRE.ps1`](scripts/operations/Install-Sage300CRE.ps1) | Silent Sage 300 CRE workstation install or upgrade from a network share, for Intune, ConfigMgr or other RMM tools. | Skips if already current; defers with 1618 instead of killing open accounting sessions; standard exit codes; full logging |
| [`Watch-DismActivity.ps1`](scripts/operations/Watch-DismActivity.ps1) | Live console monitor for DISM / CBS servicing jobs: process load, latest log lines, CPU and disk. | Read-only |
| [`New-DriveMapGpo.ps1`](scripts/operations/New-DriveMapGpo.ps1) | Creates a security group, members, a GPO with proper security filtering, and the OU link for team-specific drive mappings. | Preview unless `-Execute`; validates domain, OUs and users; idempotent; never removes anything |
| [`Set-TeamsAnonymousJoinMeetingPolicy.ps1`](scripts/operations/Set-TeamsAnonymousJoinMeetingPolicy.ps1) | Audits Teams meeting policies and assigns one organizer a policy that lets external attendees join without lobby or email verification (onboarding, interviews, webinars). | Audit-only unless `-Apply`; `-WhatIf` support; tenant-wide change needs a separate switch; CSV audit trail |
| [`Install-AdminWorkstationToolkit.ps1`](scripts/operations/Install-AdminWorkstationToolkit.ps1) | Inventories, installs or restores a Windows admin workstation (WinGet apps, M365/Azure/SQL modules, RSAT). | Inventory mode changes nothing; installs skip what is present; full log |

## Requirements

- PowerShell 7.2+ (recommended) or Windows PowerShell 5.1
- [Microsoft Graph PowerShell SDK](https://learn.microsoft.com/powershell/microsoftgraph/installation)
- [Exchange Online PowerShell V3](https://learn.microsoft.com/powershell/exchange/exchange-online-powershell-v2) for the mailbox audit
- Entra ID P1/P2 for the MFA and sign-in activity reports

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
Install-Module ExchangeOnlineManagement -Scope CurrentUser
```

## Usage

```powershell
git clone https://github.com/Z-Rahman/m365-admin-toolkit.git
cd m365-admin-toolkit\scripts

.\Get-MfaRegistrationReport.ps1 -AdminsOnly
.\Get-InactiveUserReport.ps1 -DaysInactive 60 -IncludeGuests
.\Get-LicenseUsageReport.ps1
.\Get-MailboxPermissionAudit.ps1
.\Test-EmailAuthentication.ps1 -Domain contoso.com
.\Get-IntuneComplianceReport.ps1 -StaleDays 30
```

Reports are written to `.\output` by default. Use `-OutputPath` to change this. Run `Get-Help .\<script>.ps1 -Full` for details on any script.

## Sample output

The [`samples`](samples/) folder shows what each report looks like. **The sample data is made up** (Contoso / Fabrikam). No real tenant data is included in this repository.

## Design principles

- **Read-only by default:** audit scripts are safe to run in production during discovery. Change scripts need `-Execute` plus confirmation.
- **No environment data:** every server, domain, ID and name is a parameter or placeholder.
- **Least privilege:** each script asks only for the Graph scopes it needs.
- **Evidence you can hand over:** CSV output with risk flags, ready for a findings report.
- **No secrets in code:** interactive sign-in only, nothing stored.

## About

Built and maintained by Zeeshan Rahman, Director of IT with 15+ years in infrastructure, cybersecurity and Microsoft 365.

## License

[MIT](LICENSE)
