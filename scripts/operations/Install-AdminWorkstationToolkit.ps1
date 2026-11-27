#requires -Version 5.1
<#
.SYNOPSIS
    Inventories, installs or restores a Windows admin workstation toolkit for
    Microsoft 365, Azure, SQL / Power BI, Active Directory and general IT work.

.DESCRIPTION
    Modes:
      Inventory        Exports installed WinGet apps, PowerShell modules, registry-installed
                       programs and Windows capabilities to -InventoryPath. Changes nothing.
      InstallBaseline  Installs the baseline below (skips anything already present).
      Restore          Reinstalls apps and modules from an inventory made earlier by this
                       script - use it to rebuild a new or reimaged machine.
      All (default)    Inventory first, then InstallBaseline.

    Baseline apps (WinGet): PowerShell 7, Windows Terminal, VS Code, Git, Azure CLI,
      Terraform, SQL Server Management Studio.
    Baseline modules: ExchangeOnlineManagement, Microsoft.Graph, PnP.PowerShell, Az,
      SqlServer, PSWindowsUpdate, ImportExcel, dbatools.
    Optional: -IncludePowerBI (Power BI Desktop, DAX Studio, Tabular Editor 2,
      Report Builder), -IncludeVMware (PowerCLI), -IncludeWebTools (HTTrack).
    Windows capabilities: RSAT for AD, Group Policy, DNS, DHCP, Server Manager and
      Certificate Services (skip with -SkipWindowsFeatures).

.PARAMETER Mode
    Inventory, InstallBaseline, Restore or All.

.PARAMETER InventoryPath
    Where inventory files are written (Inventory) or read from (Restore).

.EXAMPLE
    # Snapshot the current machine only
    .\Install-AdminWorkstationToolkit.ps1 -Mode Inventory -InventoryPath D:\Backup\Toolkit

.EXAMPLE
    # Build a new workstation with Power BI tools
    .\Install-AdminWorkstationToolkit.ps1 -Mode InstallBaseline -IncludePowerBI

.EXAMPLE
    # Rebuild from a saved inventory
    .\Install-AdminWorkstationToolkit.ps1 -Mode Restore -InventoryPath D:\Backup\Toolkit

.NOTES
    Run in an elevated PowerShell session on Windows 10/11 or Windows Server with WinGet.
    Install modes set the PowerShell Gallery to Trusted and install modules for All Users.
    Logs: %ProgramData%\AdminWorkstationToolkit\Install_<timestamp>.log
#>
[CmdletBinding()]
param(
    [ValidateSet('Inventory','InstallBaseline','Restore','All')]
    [string]$Mode = 'All',

    [string]$InventoryPath = "$env:USERPROFILE\Documents\IT-Toolkit-Inventory",

    [switch]$IncludePowerBI,
    [switch]$IncludeVMware,
    [switch]$IncludeWebTools,
    [switch]$SkipWindowsFeatures
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$Timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$LogRoot = Join-Path $env:ProgramData 'AdminWorkstationToolkit'
$LogFile = Join-Path $LogRoot "Install_$Timestamp.log"
New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null
New-Item -ItemType Directory -Path $InventoryPath -Force | Out-Null

function Write-Log {
    param([string]$Message,[ValidateSet('INFO','WARN','ERROR','OK')][string]$Level='INFO')
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),$Level,$Message
    $line | Tee-Object -FilePath $LogFile -Append
}

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($id)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-WingetPath {
    $cmd = Get-Command winget.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }

    $candidate = Get-ChildItem 'C:\Program Files\WindowsApps\Microsoft.DesktopAppInstaller_*\winget.exe' -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending |
        Select-Object -First 1
    if ($candidate) { return $candidate.FullName }
    return $null
}

function Ensure-NuGetAndGallery {
    Write-Log 'Preparing PowerShell Gallery and NuGet provider.'
    try {
        if ($PSVersionTable.PSVersion.Major -le 5) {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        }
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope AllUsers -ErrorAction SilentlyContinue | Out-Null
        $repo = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
        if ($repo -and $repo.InstallationPolicy -ne 'Trusted') {
            Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
        }
    } catch {
        Write-Log "PowerShell Gallery preparation warning: $($_.Exception.Message)" 'WARN'
    }
}

function Export-ToolkitInventory {
    Write-Log "Exporting inventory to $InventoryPath"

    Get-Module -ListAvailable |
        Where-Object { $_.Name -notin @('Microsoft.PowerShell.Management','Microsoft.PowerShell.Utility','Microsoft.PowerShell.Security','Microsoft.PowerShell.Diagnostics','Microsoft.PowerShell.Host','Microsoft.PowerShell.Archive','PackageManagement','PowerShellGet') } |
        Select-Object Name,Version,ModuleBase,Guid |
        Sort-Object Name,Version -Unique |
        Export-Csv (Join-Path $InventoryPath 'PowerShellModules.csv') -NoTypeInformation -Encoding UTF8

    Get-Package -ErrorAction SilentlyContinue |
        Select-Object Name,Version,ProviderName,Source |
        Sort-Object Name -Unique |
        Export-Csv (Join-Path $InventoryPath 'PowerShellPackages.csv') -NoTypeInformation -Encoding UTF8

    $winget = Get-WingetPath
    if ($winget) {
        & $winget export --output (Join-Path $InventoryPath 'winget-apps.json') --include-versions --accept-source-agreements 2>&1 |
            Tee-Object -FilePath $LogFile -Append | Out-Null
        & $winget list --accept-source-agreements 2>&1 |
            Set-Content (Join-Path $InventoryPath 'winget-list.txt') -Encoding UTF8
    } else {
        Write-Log 'WinGet was not found. Application inventory was limited to registry entries.' 'WARN'
    }

    $uninstallKeys = @(
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    Get-ItemProperty $uninstallKeys -ErrorAction SilentlyContinue |
        Where-Object DisplayName |
        Select-Object DisplayName,DisplayVersion,Publisher,InstallLocation,UninstallString |
        Sort-Object DisplayName -Unique |
        Export-Csv (Join-Path $InventoryPath 'InstalledPrograms-Registry.csv') -NoTypeInformation -Encoding UTF8

    Get-WindowsCapability -Online -ErrorAction SilentlyContinue |
        Where-Object State -eq 'Installed' |
        Select-Object Name,State |
        Export-Csv (Join-Path $InventoryPath 'WindowsCapabilities.csv') -NoTypeInformation -Encoding UTF8

    $PSVersionTable | Out-String | Set-Content (Join-Path $InventoryPath 'PowerShell-Version.txt')
    Write-Log 'Inventory export complete.' 'OK'
}

function Install-WingetPackage {
    param([Parameter(Mandatory)][string]$Id)
    $winget = Get-WingetPath
    if (-not $winget) {
        Write-Log "Skipping $Id because WinGet is unavailable." 'WARN'
        return
    }
    Write-Log "Installing/upgrading WinGet package: $Id"
    $output = & $winget install --id $Id --exact --silent --disable-interactivity --accept-package-agreements --accept-source-agreements 2>&1 | Out-String
    $output | Add-Content $LogFile
    if ($LASTEXITCODE -eq 0 -or $output -match 'already installed|No available upgrade|No newer package') {
        Write-Log "$Id is installed." 'OK'
    } else {
        Write-Log "$Id returned exit code $LASTEXITCODE. Review $LogFile" 'WARN'
    }
}

function Install-PSModuleSafe {
    param(
        [Parameter(Mandatory)][string]$Name,
        [string]$MinimumVersion,
        [switch]$AllowClobber
    )
    try {
        $installed = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
        if ($installed -and (-not $MinimumVersion -or $installed.Version -ge [version]$MinimumVersion)) {
            Write-Log "$Name $($installed.Version) already installed." 'OK'
            return
        }
        $params = @{ Name=$Name; Scope='AllUsers'; Force=$true; ErrorAction='Stop' }
        if ($MinimumVersion) { $params.MinimumVersion = $MinimumVersion }
        if ($AllowClobber) { $params.AllowClobber = $true }
        Write-Log "Installing PowerShell module: $Name"
        Install-Module @params
        Write-Log "$Name installed." 'OK'
    } catch {
        Write-Log "Failed to install $Name : $($_.Exception.Message)" 'ERROR'
    }
}

function Install-WindowsAdminCapabilities {
    if ($SkipWindowsFeatures) {
        Write-Log 'Skipping Windows capabilities by request.' 'WARN'
        return
    }
    if (-not (Test-Admin)) {
        Write-Log 'Windows admin capabilities require elevation; skipping.' 'WARN'
        return
    }

    $patterns = @(
        'Rsat.ActiveDirectory.DS-LDS.Tools*',
        'Rsat.GroupPolicy.Management.Tools*',
        'Rsat.Dns.Tools*',
        'Rsat.DHCP.Tools*',
        'Rsat.ServerManager.Tools*',
        'Rsat.CertificateServices.Tools*'
    )
    foreach ($pattern in $patterns) {
        $caps = Get-WindowsCapability -Online -Name $pattern -ErrorAction SilentlyContinue
        foreach ($cap in $caps) {
            if ($cap.State -ne 'Installed') {
                try {
                    Write-Log "Installing Windows capability: $($cap.Name)"
                    Add-WindowsCapability -Online -Name $cap.Name | Out-Null
                    Write-Log "$($cap.Name) installed." 'OK'
                } catch {
                    Write-Log "Failed capability $($cap.Name): $($_.Exception.Message)" 'WARN'
                }
            }
        }
    }
}

function Install-Baseline {
    if (-not (Test-Admin)) {
        Write-Log 'Not running elevated. AllUsers modules, RSAT, and some applications may fail.' 'WARN'
    }

    Ensure-NuGetAndGallery

    # Core shell and administration tools.
    $coreApps = @(
        'Microsoft.PowerShell',
        'Microsoft.WindowsTerminal',
        'Microsoft.VisualStudioCode',
        'Git.Git',
        'Microsoft.AzureCLI',
        'Hashicorp.Terraform',
        'Microsoft.SQLServerManagementStudio'
    )
    foreach ($app in $coreApps) { Install-WingetPackage $app }

    # Microsoft 365, Azure, SQL, Windows Update, and general admin modules.
    $modules = @(
        @{Name='ExchangeOnlineManagement'; MinimumVersion='3.9.0'; AllowClobber=$true},
        @{Name='Microsoft.Graph'; AllowClobber=$true},
        @{Name='PnP.PowerShell'; AllowClobber=$true},
        @{Name='Az'; AllowClobber=$true},
        @{Name='SqlServer'; AllowClobber=$true},
        @{Name='PSWindowsUpdate'; AllowClobber=$true},
        @{Name='ImportExcel'; AllowClobber=$true},
        @{Name='dbatools'; AllowClobber=$true}
    )
    foreach ($m in $modules) {
        Install-PSModuleSafe -Name $m.Name -MinimumVersion $m.MinimumVersion -AllowClobber:$m.AllowClobber
    }

    if ($IncludeVMware) {
        Install-PSModuleSafe -Name 'VMware.PowerCLI' -AllowClobber
    }

    if ($IncludePowerBI) {
        @(
            'Microsoft.PowerBI',
            'DaxStudio.DaxStudio',
            'TabularEditor.TabularEditor.2',
            'Microsoft.PowerBIReportBuilder'
        ) | ForEach-Object { Install-WingetPackage $_ }
    }

    if ($IncludeWebTools) {
        Install-WingetPackage 'XavierRoche.HTTrack'
    }

    Install-WindowsAdminCapabilities
    Write-Log 'Baseline installation phase complete.' 'OK'
}

function Restore-ToolkitInventory {
    $wingetJson = Join-Path $InventoryPath 'winget-apps.json'
    $moduleCsv = Join-Path $InventoryPath 'PowerShellModules.csv'

    Ensure-NuGetAndGallery

    if (Test-Path $wingetJson) {
        $winget = Get-WingetPath
        if ($winget) {
            Write-Log "Restoring applications from $wingetJson"
            & $winget import --import-file $wingetJson --ignore-unavailable --ignore-versions --disable-interactivity --accept-package-agreements --accept-source-agreements 2>&1 |
                Tee-Object -FilePath $LogFile -Append
        } else {
            Write-Log 'Cannot restore WinGet applications because WinGet is unavailable.' 'ERROR'
        }
    } else {
        Write-Log "No WinGet inventory found at $wingetJson" 'WARN'
    }

    if (Test-Path $moduleCsv) {
        $modules = Import-Csv $moduleCsv |
            Where-Object { $_.Name -and $_.Name -notmatch '^(Microsoft.PowerShell|PackageManagement|PowerShellGet|PSReadLine)$' } |
            Group-Object Name |
            ForEach-Object { $_.Group | Sort-Object {[version]$_.Version} -Descending | Select-Object -First 1 }

        foreach ($m in $modules) {
            Install-PSModuleSafe -Name $m.Name -MinimumVersion $m.Version -AllowClobber
        }
    } else {
        Write-Log "No module inventory found at $moduleCsv" 'WARN'
    }
    Write-Log 'Inventory restore phase complete.' 'OK'
}

Write-Log "Starting mode: $Mode"
Write-Log "PowerShell: $($PSVersionTable.PSVersion); OS: $([Environment]::OSVersion.VersionString)"

switch ($Mode) {
    'Inventory'       { Export-ToolkitInventory }
    'InstallBaseline' { Install-Baseline }
    'Restore'         { Restore-ToolkitInventory }
    'All' {
        Export-ToolkitInventory
        Install-Baseline
    }
}

Write-Host "`nCompleted. Log: $LogFile" -ForegroundColor Green
Write-Host "Inventory: $InventoryPath" -ForegroundColor Cyan
