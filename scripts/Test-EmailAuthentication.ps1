<#
.SYNOPSIS
    Checks SPF, DKIM and DMARC records for one or more email domains.

.DESCRIPTION
    Read-only DNS checks - no tenant sign-in needed. Confirms each domain has a single
    valid SPF record, Microsoft 365 DKIM selectors, and a DMARC policy, and grades the
    result. Use it before and after an email-security engagement to show the change.

    Uses Resolve-DnsName, so it runs on Windows PowerShell 5.1 or PowerShell 7 on Windows.

.PARAMETER Domain
    One or more domains to check.

.PARAMETER OutputPath
    Folder for the CSV report. Defaults to .\output

.EXAMPLE
    .\Test-EmailAuthentication.ps1 -Domain contoso.com, fabrikam.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string[]]$Domain,
    [string]$OutputPath = (Join-Path -Path $PWD -ChildPath 'output')
)

function Get-TxtRecord {
    param([string]$Name)
    try {
        Resolve-DnsName -Name $Name -Type TXT -ErrorAction Stop |
            Where-Object { $_.Type -eq 'TXT' } |
            ForEach-Object { $_.Strings -join '' }
    } catch {
        @()
    }
}

function Test-DkimSelector {
    param([string]$Name)
    try {
        $r = Resolve-DnsName -Name $Name -Type CNAME -ErrorAction Stop | Where-Object { $_.Type -eq 'CNAME' }
        [bool]$r
    } catch {
        $false
    }
}

$report = foreach ($d in $Domain) {
    $d = $d.Trim().ToLower()

    # SPF
    $spf      = @(Get-TxtRecord -Name $d | Where-Object { $_ -like 'v=spf1*' })
    $spfState = switch ($spf.Count) {
        0       { 'MISSING' }
        1       { if ($spf[0] -match '[-~]all$') { 'OK' } else { 'WEAK (no -all/~all)' } }
        default { 'INVALID (multiple records)' }
    }

    # DKIM (Microsoft 365 selectors)
    $dkim1     = Test-DkimSelector -Name "selector1._domainkey.$d"
    $dkim2     = Test-DkimSelector -Name "selector2._domainkey.$d"
    $dkimState = if ($dkim1 -and $dkim2) { 'OK' } elseif ($dkim1 -or $dkim2) { 'PARTIAL' } else { 'MISSING' }

    # DMARC
    $dmarc  = @(Get-TxtRecord -Name "_dmarc.$d" | Where-Object { $_ -like 'v=DMARC1*' })
    $policy = if ($dmarc.Count -eq 1 -and $dmarc[0] -match 'p=(none|quarantine|reject)') { $Matches[1] } else { $null }
    $dmarcState = switch ($policy) {
        'reject'     { 'OK (reject)' }
        'quarantine' { 'OK (quarantine)' }
        'none'       { 'MONITOR ONLY (p=none)' }
        default      { if ($dmarc.Count -gt 1) { 'INVALID (multiple records)' } else { 'MISSING' } }
    }

    $score = 0
    if ($spfState -eq 'OK')            { $score++ }
    if ($dkimState -eq 'OK')           { $score++ }
    if ($dmarcState -like 'OK*')       { $score++ }

    [PSCustomObject]@{
        Domain     = $d
        SPF        = $spfState
        DKIM       = $dkimState
        DMARC      = $dmarcState
        Grade      = @('F', 'C', 'B', 'A')[$score]
        SpfRecord  = ($spf -join ' | ')
        DmarcRecord = ($dmarc -join ' | ')
    }
}

if (-not (Test-Path -Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory | Out-Null
}
$file = Join-Path -Path $OutputPath -ChildPath ("EmailAuth_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date))
$report | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8

$report | Format-Table Domain, SPF, DKIM, DMARC, Grade -AutoSize
Write-Host ("Report: {0}" -f $file)
