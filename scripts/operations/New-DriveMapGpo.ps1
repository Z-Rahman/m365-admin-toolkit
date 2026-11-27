#requires -Version 5.1
#requires -Modules ActiveDirectory, GroupPolicy
<#
.SYNOPSIS
    Creates a security-filtered Group Policy Object for drive mappings: a security
    group, its members, the GPO, security filtering and the OU link.

.DESCRIPTION
    Builds the scaffolding for a "drive maps for a specific team" GPO:
      1. Validates the domain, the target OU, the group OU and every user.
      2. Creates the security group if it does not exist and adds the users.
      3. Creates the GPO if it does not exist.
      4. Applies security filtering: Authenticated Users = Read only, group = Apply.
      5. Links the GPO to the target OU.
      6. Prints the drive mappings to configure in the GPO editor.

    The drive maps themselves are NOT written into SYSVOL. Writing Group Policy
    Preferences XML directly is unsupported. Add them in GPMC under:
        User Configuration > Preferences > Windows Settings > Drive Maps
        (Action = Update)

    Safety:
      - PREVIEW ONLY unless -Execute is supplied. Preview validates everything and
        shows exactly what would be created.
      - Idempotent: existing groups, members, GPOs and links are detected and left alone.
      - Never removes members, permissions or links.

.PARAMETER GpoName
    Name of the GPO to create, e.g. 'U-DriveMaps-Finance'.

.PARAMETER GroupName
    Security group used for filtering, e.g. 'GG-DriveMaps-Finance'.

.PARAMETER Description
    Description for the group and comment for the GPO.

.PARAMETER Members
    sAMAccountNames of users to add to the group.

.PARAMETER LinkTargetOU
    Distinguished name of the OU that contains the users (GPO link target).

.PARAMETER GroupOU
    Distinguished name of the OU where the security group is created.

.PARAMETER DriveMappings
    Array of hashtables with Letter, Path and Label. Used for the summary/checklist.

.PARAMETER ExpectedDomainDN
    Optional. Stops if the current domain does not match - protects against running
    in the wrong forest.

.PARAMETER Execute
    Make the changes.

.EXAMPLE
    $maps = @(
        @{ Letter = 'F:'; Path = '\\FILESERVER01\Finance';   Label = 'Finance' }
        @{ Letter = 'G:'; Path = '\\FILESERVER01\Payroll';   Label = 'Payroll' }
    )
    $params = @{
        GpoName          = 'U-DriveMaps-Finance'
        GroupName        = 'GG-DriveMaps-Finance'
        Description      = 'Finance drive mappings for selected users'
        Members          = 'jdoe', 'asmith'
        LinkTargetOU     = 'OU=Staff,DC=corp,DC=example,DC=com'
        GroupOU          = 'OU=Security Groups,DC=corp,DC=example,DC=com'
        DriveMappings    = $maps
        ExpectedDomainDN = 'DC=corp,DC=example,DC=com'
    }
    .\New-DriveMapGpo.ps1 @params            # preview
    .\New-DriveMapGpo.ps1 @params -Execute   # apply

.NOTES
    Run elevated on a domain-joined machine with RSAT (AD + Group Policy) as a user
    who can create groups in GroupOU, create GPOs and link to LinkTargetOU.
    Run once per GPO - for several teams, call it once per team with different parameters.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$GpoName,
    [Parameter(Mandatory)][string]$GroupName,
    [Parameter(Mandatory)][string]$Description,
    [Parameter(Mandatory)][string[]]$Members,
    [Parameter(Mandatory)][string]$LinkTargetOU,
    [Parameter(Mandatory)][string]$GroupOU,
    [Parameter(Mandatory)][hashtable[]]$DriveMappings,
    [string]$ExpectedDomainDN,
    [switch]$Execute
)

$ErrorActionPreference = 'Stop'
Import-Module ActiveDirectory, GroupPolicy

function Write-Step { param([string]$Text) Write-Host ''; Write-Host "== $Text" -ForegroundColor Cyan }
$mode = if ($Execute) { 'EXECUTE' } else { 'PREVIEW (no changes)' }
Write-Host "Mode: $mode" -ForegroundColor Yellow

# ---------------- Validation ----------------
Write-Step 'Validate domain and OUs'
$domain = Get-ADDomain
if ($ExpectedDomainDN -and $domain.DistinguishedName -ne $ExpectedDomainDN) {
    throw "Wrong domain. Expected $ExpectedDomainDN, found $($domain.DistinguishedName)."
}
Write-Host "Domain: $($domain.DNSRoot)" -ForegroundColor Green
foreach ($ou in $LinkTargetOU, $GroupOU) {
    try { Get-ADOrganizationalUnit -Identity $ou | Out-Null; Write-Host "OU found: $ou" -ForegroundColor Green }
    catch { throw "OU not found: $ou" }
}

foreach ($m in $DriveMappings) {
    foreach ($key in 'Letter', 'Path', 'Label') {
        if (-not $m.ContainsKey($key)) { throw "Each drive mapping needs Letter, Path and Label. Missing '$key'." }
    }
}

Write-Step 'Validate users'
$users = foreach ($sam in $Members) {
    $u = Get-ADUser -Identity $sam -Properties Enabled
    if (-not $u.Enabled) { throw "User '$sam' is disabled." }
    Write-Host "User OK: $($u.Name) ($($u.SamAccountName))" -ForegroundColor Green
    $u
}

# ---------------- Group ----------------
Write-Step 'Security group'
$group = Get-ADGroup -Filter "SamAccountName -eq '$GroupName'" -ErrorAction SilentlyContinue
if ($group) {
    Write-Host "Exists: $GroupName" -ForegroundColor Yellow
} elseif ($Execute) {
    $group = New-ADGroup -Name $GroupName -SamAccountName $GroupName -GroupScope Global `
        -GroupCategory Security -Path $GroupOU -Description $Description -PassThru
    Write-Host "Created: $GroupName" -ForegroundColor Green
} else {
    Write-Host "Would create: $GroupName in $GroupOU"
}

$current = if ($group) { @(Get-ADGroupMember -Identity $group | Select-Object -ExpandProperty DistinguishedName) } else { @() }
foreach ($u in $users) {
    if ($u.DistinguishedName -in $current) {
        Write-Host "Already a member: $($u.SamAccountName)" -ForegroundColor Yellow
    } elseif ($Execute) {
        Add-ADGroupMember -Identity $GroupName -Members $u
        Write-Host "Added: $($u.SamAccountName)" -ForegroundColor Green
    } else {
        Write-Host "Would add: $($u.SamAccountName)"
    }
}

# ---------------- GPO ----------------
Write-Step 'Group Policy Object'
$gpo = Get-GPO -Name $GpoName -ErrorAction SilentlyContinue
if ($gpo) {
    Write-Host "Exists: $GpoName" -ForegroundColor Yellow
} elseif ($Execute) {
    $gpo = New-GPO -Name $GpoName -Comment $Description
    Write-Host "Created: $GpoName" -ForegroundColor Green
} else {
    Write-Host "Would create: $GpoName"
}

Write-Step 'Security filtering'
if ($Execute) {
    # Authenticated Users keep Read (required since MS16-072) but lose Apply
    Set-GPPermission -Name $GpoName -TargetName 'Authenticated Users' -TargetType Group -PermissionLevel GpoRead -Replace | Out-Null
    Set-GPPermission -Name $GpoName -TargetName $GroupName -TargetType Group -PermissionLevel GpoApply | Out-Null
    Write-Host "Authenticated Users = Read; $GroupName = Apply" -ForegroundColor Green
} else {
    Write-Host "Would set: Authenticated Users = Read only; $GroupName = Read + Apply"
}

Write-Step 'Link'
$linked = $false
if ($gpo) {
    $linked = [bool]((Get-GPInheritance -Target $LinkTargetOU).GpoLinks | Where-Object DisplayName -eq $GpoName)
}
if ($linked) {
    Write-Host "Already linked to $LinkTargetOU" -ForegroundColor Yellow
} elseif ($Execute) {
    New-GPLink -Name $GpoName -Target $LinkTargetOU -LinkEnabled Yes | Out-Null
    Write-Host "Linked to $LinkTargetOU" -ForegroundColor Green
} else {
    Write-Host "Would link to $LinkTargetOU"
}

# ---------------- Checklist ----------------
Write-Step 'Drive maps to configure manually in GPMC'
$DriveMappings | ForEach-Object { [pscustomobject]@{ Drive = $_.Letter; Label = $_.Label; Path = $_.Path } } |
    Format-Table -AutoSize
Write-Host @"
Open GPMC > edit '$GpoName' > User Configuration > Preferences > Windows Settings > Drive Maps.
Add each mapping above with Action = Update, then test with: gpupdate /force and gpresult /r
"@ -ForegroundColor Yellow

if (-not $Execute) { Write-Host 'PREVIEW COMPLETE. Re-run with -Execute to apply.' -ForegroundColor Green }
