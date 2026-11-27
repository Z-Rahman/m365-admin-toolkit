#requires -Version 5.1
<#
.SYNOPSIS
    Read-only camera inventory from a UniFi Protect console (UNVR, UDM Pro, Cloud Key, etc.).

.DESCRIPTION
    READ-ONLY. Signs in to the local UniFi OS console, pulls the Protect bootstrap
    inventory, and exports every camera's name, ID, MAC, IP, model, firmware,
    adoption/connection state, last-seen time and recording mode to CSV and JSON.
    No camera or Protect settings are changed.

    Typical uses: asset register, firmware audit, renaming plan, finding offline cameras.

.PARAMETER Controller
    IP address or hostname of the UniFi OS console.

.PARAMETER OutputFolder
    Folder for the reports. Default: .\Protect-Discovery next to the script.

.PARAMETER TimeoutSeconds
    HTTP timeout per request. Default 60.

.PARAMETER IncludeRawBootstrap
    Also save the full raw bootstrap JSON (large; useful for troubleshooting).

.PARAMETER SkipCertificateCheck
    Accept the console's self-signed certificate for this PowerShell session only.
    Most consoles use a self-signed certificate, so this is usually needed.

.EXAMPLE
    .\Get-UniFiProtectCameraInventory.ps1 -Controller 192.0.2.10 -SkipCertificateCheck

.NOTES
    - Use a LOCAL UniFi OS account with Protect view access. Cloud (UI.com) accounts
      and accounts with MFA/SSO cannot sign in with username and password.
    - You are prompted for credentials; nothing is stored. The plain-text password is
      cleared from memory as soon as sign-in completes.
    - The /proxy/protect/api/bootstrap endpoint is unofficial and may change between
      Protect versions.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$Controller,

    [string]$OutputFolder = (Join-Path $PSScriptRoot 'Protect-Discovery'),

    [ValidateRange(10, 300)]
    [int]$TimeoutSeconds = 60,

    [switch]$IncludeRawBootstrap,

    [switch]$SkipCertificateCheck
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$BaseUri   = "https://$Controller"
$Timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$IsLegacyPS = $PSVersionTable.PSVersion.Major -le 5

# -------------------------------------------------------------------
# Helpers
# -------------------------------------------------------------------

function ConvertFrom-SecurePassword {
    param([Parameter(Mandatory)][Security.SecureString]$SecurePassword)
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecurePassword)
    try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
}

function Get-FirstProperty {
    # Protect field names vary between versions; return the first one present
    param($Object, [string[]]$Names)
    if ($null -eq $Object) { return $null }
    foreach ($n in $Names) {
        $p = $Object.PSObject.Properties[$n]
        if ($null -ne $p -and $null -ne $p.Value) { return $p.Value }
    }
    $null
}

function Format-MacAddress {
    param([string]$MacAddress)
    if ([string]::IsNullOrWhiteSpace($MacAddress)) { return $null }
    $clean = $MacAddress -replace '[^0-9A-Fa-f]', ''
    if ($clean.Length -ne 12) { return $MacAddress.ToLowerInvariant() }
    ((0..5 | ForEach-Object { $clean.Substring($_ * 2, 2) }) -join ':').ToLowerInvariant()
}

function ConvertFrom-UnixTime {
    param($Value)
    $n = 0L
    if ($null -eq $Value -or -not [long]::TryParse([string]$Value, [ref]$n)) { return $null }
    try {
        # Protect usually returns milliseconds
        if ($n -gt 9999999999) { [DateTimeOffset]::FromUnixTimeMilliseconds($n).LocalDateTime }
        else { [DateTimeOffset]::FromUnixTimeSeconds($n).LocalDateTime }
    } catch { $null }
}

function Invoke-UniFiRequest {
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST')][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][Microsoft.PowerShell.Commands.WebRequestSession]$WebSession,
        [string]$Body,
        [hashtable]$Headers
    )
    $p = @{ Method = $Method; Uri = $Uri; WebSession = $WebSession; TimeoutSec = $TimeoutSeconds }
    if ($IsLegacyPS) { $p.UseBasicParsing = $true }
    elseif ($SkipCertificateCheck) { $p.SkipCertificateCheck = $true }
    if ($Headers) { $p.Headers = $Headers }
    if ($Body) { $p.Body = $Body; $p.ContentType = 'application/json' }
    Invoke-WebRequest @p
}

# Windows PowerShell 5.1 has no -SkipCertificateCheck; scope a trust override to this process
$originalPolicy = $null
if ($IsLegacyPS -and $SkipCertificateCheck) {
    if (-not ('TrustAllCertsPolicy' -as [type])) {
        Add-Type @'
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class TrustAllCertsPolicy : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint sp, X509Certificate cert, WebRequest req, int problem) { return true; }
}
'@
    }
    $originalPolicy = [Net.ServicePointManager]::CertificatePolicy
    [Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicy
}

# -------------------------------------------------------------------
# Main
# -------------------------------------------------------------------

$session = New-Object Microsoft.PowerShell.Commands.WebRequestSession
$plain   = $null

try {
    if (-not (Test-Path -LiteralPath $OutputFolder)) {
        New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
    }

    Write-Host "UniFi Protect read-only discovery: $BaseUri" -ForegroundColor Cyan
    $cred  = Get-Credential -Message "Enter the LOCAL UniFi OS account for $Controller"
    $plain = ConvertFrom-SecurePassword $cred.Password
    $body  = @{ username = $cred.UserName; password = $plain; rememberMe = $false } | ConvertTo-Json -Compress

    Write-Host 'Signing in...' -ForegroundColor Yellow
    $login = Invoke-UniFiRequest -Method POST -Uri "$BaseUri/api/auth/login" -WebSession $session -Body $body
    $plain = $null; $body = $null; $cred = $null
    if ($login.StatusCode -notin 200, 201) { throw "Sign-in returned HTTP $($login.StatusCode)." }

    $headers = @{ Accept = 'application/json' }
    $csrf = $login.Headers['X-CSRF-Token']
    if ($csrf) { $headers['X-CSRF-Token'] = [string]$csrf }

    Write-Host 'Retrieving Protect inventory...' -ForegroundColor Yellow
    $bootstrap = (Invoke-UniFiRequest -Method GET -Uri "$BaseUri/proxy/protect/api/bootstrap" `
        -WebSession $session -Headers $headers).Content | ConvertFrom-Json

    if ($IncludeRawBootstrap) {
        $rawPath = Join-Path $OutputFolder "Protect-Bootstrap-$Timestamp.json"
        $bootstrap | ConvertTo-Json -Depth 100 | Set-Content -LiteralPath $rawPath -Encoding UTF8
    }

    $cameras = @(Get-FirstProperty $bootstrap @('cameras'))
    if ($cameras.Count -eq 0) { throw 'Protect returned no cameras.' }

    $inventory = foreach ($cam in $cameras) {
        $modes = @(foreach ($ch in @(Get-FirstProperty $cam @('channels'))) {
            $m = Get-FirstProperty $ch @('recordingMode', 'recordingType')
            if (-not [string]::IsNullOrWhiteSpace([string]$m)) { [string]$m }
        }) | Sort-Object -Unique

        [pscustomobject][ordered]@{
            Name          = Get-FirstProperty $cam @('name', 'displayName')
            ProtectId     = Get-FirstProperty $cam @('id', '_id')
            MacAddress    = Format-MacAddress ([string](Get-FirstProperty $cam @('mac', 'macAddress')))
            IPAddress     = Get-FirstProperty $cam @('host', 'ip', 'ipAddress', 'connectionHost')
            Model         = Get-FirstProperty $cam @('marketName', 'modelKey', 'type', 'model')
            Firmware      = Get-FirstProperty $cam @('firmwareVersion', 'firmware')
            State         = Get-FirstProperty $cam @('state', 'connectionState', 'status')
            IsConnected   = Get-FirstProperty $cam @('isConnected')
            IsAdopted     = Get-FirstProperty $cam @('isAdopted')
            LastSeen      = ConvertFrom-UnixTime (Get-FirstProperty $cam @('lastSeen', 'lastSeenAt'))
            RecordingMode = $modes -join '; '
        }
    }
    $inventory = @($inventory | Sort-Object Name, MacAddress)

    $csvPath  = Join-Path $OutputFolder "Protect-Cameras-$Timestamp.csv"
    $jsonPath = Join-Path $OutputFolder "Protect-Cameras-$Timestamp.json"
    $inventory | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
    $inventory | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
    $inventory | Format-Table Name, IPAddress, MacAddress, Model, State, IsConnected -AutoSize

    $offline = @($inventory | Where-Object { $_.IsConnected -eq $false }).Count
    Write-Host ''
    Write-Host "Cameras found : $($inventory.Count)  (offline: $offline)" -ForegroundColor Green
    Write-Host "CSV           : $csvPath"
    Write-Host "JSON          : $jsonPath"
    Write-Host 'No camera settings were changed.' -ForegroundColor Green
}
catch {
    Write-Host "Discovery failed: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Common causes: cloud-only or MFA account, missing Protect permission, console unreachable,'
    Write-Host 'self-signed certificate (add -SkipCertificateCheck), or the bootstrap endpoint changed.'
    exit 1
}
finally {
    $plain = $null
    if ($null -ne $originalPolicy) { [Net.ServicePointManager]::CertificatePolicy = $originalPolicy }
}
