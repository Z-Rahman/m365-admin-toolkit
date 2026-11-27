#requires -Version 5.1
<#
.SYNOPSIS
    Silently installs or upgrades the Sage 300 CRE workstation client from a network share.

.DESCRIPTION
    Built for unattended deployment through an RMM or endpoint tool (Intune Win32 app,
    ConfigMgr, ManageEngine, etc.). The script:
      - Confirms the installer share is reachable under the deployment account
      - Skips the install if the target version (or newer) is already present
      - Defers with exit code 1618 if any Sage process is open, so the tool retries later.
        Running accounting sessions are never killed.
      - Writes a response file and runs the WinInst bootstrapper silently
      - Logs every step and returns standard exit codes (0, 3010, 1618, 1)

.PARAMETER SourceRoot
    UNC path to the Sage WinInst folder that contains setup.exe.

.PARAMETER TargetVersion
    Version to install. If this version or newer is detected, the script exits 0.

.PARAMETER InstallDirectory
    Workstation install directory written to the response file.

.PARAMETER WorkingFolder
    Local folder for the response file and logs.

.EXAMPLE
    .\Install-Sage300CRE.ps1 -SourceRoot '\\FILESERVER\Sage\Accounting\WinInst' -TargetVersion 26.1.1

.NOTES
    Exit codes: 0 = success or already current, 3010 = success, restart required,
    1618 = Sage is open, retry later, 1 = failure (see logs).
    Confirm the silent-install switches against your Sage version's deployment guide.
#>
[CmdletBinding()]
param(
    [string]$SourceRoot       = '\\FILESERVER\SHARE\Sage\Accounting\WinInst',
    [version]$TargetVersion   = '26.1.1',
    [string]$InstallDirectory = 'C:\Program Files (x86)\Timberline Office\Shared',
    [string]$WorkingFolder    = 'C:\ProgramData\IT-Deployments\Sage300CRE'
)

$ErrorActionPreference = 'Stop'

$SetupPath     = Join-Path $SourceRoot 'setup.exe'
$ResponseFile  = Join-Path $WorkingFolder 'ClientResponse.log'
$TranscriptLog = Join-Path $WorkingFolder 'Transcript.log'
$InstallLog    = Join-Path $WorkingFolder 'Deployment.log'

# Sage desktop processes that must not be running during the install
$BlockingProcesses = @(
    'Accounting', 'Desktop', 'SageDesktop', 'AP', 'AR', 'BL', 'CM', 'CN', 'EQ',
    'GL', 'JC', 'PJ', 'PR', 'ReportDesigner', 'Splash', 'tsTasks', 'tstask'
)

function Write-DeploymentLog {
    param([Parameter(Mandatory)][string]$Message)
    $entry = "[{0:yyyy-MM-dd HH:mm:ss}] {1}" -f (Get-Date), $Message
    Write-Output $entry
    Add-Content -Path $InstallLog -Value $entry -Encoding UTF8
}

function Get-SageInstalledVersion {
    $paths = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    Get-ItemProperty -Path $paths -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -match 'Sage 300.*Construction|Sage 300 CRE|Timberline Office' } |
        Select-Object DisplayName, DisplayVersion, InstallLocation
}

function Stop-Deployment {
    param([int]$ExitCode)
    try { Stop-Transcript | Out-Null } catch { }
    exit $ExitCode
}

try {
    New-Item -Path $WorkingFolder -ItemType Directory -Force | Out-Null
    Start-Transcript -Path $TranscriptLog -Append -Force | Out-Null

    Write-DeploymentLog "Starting Sage 300 CRE $TargetVersion deployment on $env:COMPUTERNAME"
    Write-DeploymentLog "Running as: $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)"

    if (-not (Test-Path -LiteralPath $SetupPath)) {
        throw "Installer not reachable at $SetupPath (check share permissions for the deployment account)."
    }
    Write-DeploymentLog "Installer found: $SetupPath"

    # Already current?
    $installed = @(Get-SageInstalledVersion)
    foreach ($i in $installed) {
        Write-DeploymentLog ("Detected: {0} {1} at {2}" -f $i.DisplayName, $i.DisplayVersion, $i.InstallLocation)
    }
    $current = $installed | Where-Object {
        try { [version]$_.DisplayVersion -ge $TargetVersion } catch { $false }
    }
    if ($current) {
        Write-DeploymentLog "Version $TargetVersion or newer already installed. Nothing to do."
        Stop-Deployment 0
    }
    if (-not $installed) { Write-DeploymentLog 'No existing Sage installation detected.' }

    # Defer if Sage is open - never kill accounting sessions
    $running = @(Get-Process -Name $BlockingProcesses -ErrorAction SilentlyContinue | Sort-Object Id -Unique)
    if ($running.Count -gt 0) {
        foreach ($p in $running) {
            Write-DeploymentLog ("Deferred: {0} (PID {1}, session {2}) is open." -f $p.ProcessName, $p.Id, $p.SessionId)
        }
        Write-DeploymentLog 'Returning 1618 so the deployment tool retries later.'
        Stop-Deployment 1618
    }

    # Response file: first line is the workstation install directory
    Set-Content -LiteralPath $ResponseFile -Value $InstallDirectory -Encoding ASCII -Force
    Write-DeploymentLog "Response file written: $ResponseFile ($InstallDirectory)"

    Write-DeploymentLog 'Launching setup.exe silently...'
    $proc = Start-Process -FilePath $SetupPath -ArgumentList @('/silent', "RESPONSEFILE=`"$ResponseFile`"") -Wait -PassThru
    $code = $proc.ExitCode
    Write-DeploymentLog "Installer exit code: $code"

    if ($code -notin 0, 1641, 3010) {
        throw "Installation failed with exit code $code."
    }

    Start-Sleep -Seconds 10
    $after = @(Get-SageInstalledVersion)
    if ($after) {
        foreach ($i in $after) { Write-DeploymentLog ("Post-install: {0} {1}" -f $i.DisplayName, $i.DisplayVersion) }
    } else {
        Write-DeploymentLog 'Installer succeeded but no uninstall registry entry was found. Verify manually.'
    }

    if ($code -in 1641, 3010) {
        Write-DeploymentLog 'Installed. Restart required.'
        Stop-Deployment 3010
    }

    Write-DeploymentLog 'Installed successfully. A controlled restart is recommended before production use.'
    Stop-Deployment 0
}
catch {
    Write-DeploymentLog "ERROR: $($_.Exception.Message)"
    Stop-Deployment 1
}
