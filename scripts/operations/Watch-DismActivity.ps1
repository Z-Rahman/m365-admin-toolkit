<#
.SYNOPSIS
    Live console monitor for DISM / component-store servicing on a Windows machine.

.DESCRIPTION
    Read-only. Refreshes every few seconds to show whether DISM and TrustedInstaller
    (CBS) are running, their CPU and memory use, the latest DISM log lines, overall CPU,
    and free space on the system drive. Useful while running long jobs such as
    DISM /RestoreHealth or /StartComponentCleanup, to confirm they are still progressing.

.PARAMETER IntervalSeconds
    Refresh interval. Default 10.

.PARAMETER LogLines
    Number of DISM log lines to show. Default 10.

.EXAMPLE
    .\Watch-DismActivity.ps1 -IntervalSeconds 5

.NOTES
    Run from an elevated session so the DISM log can be read. Press Ctrl+C to stop.
#>
[CmdletBinding()]
param(
    [ValidateRange(2, 300)]
    [int]$IntervalSeconds = 10,
    [ValidateRange(1, 100)]
    [int]$LogLines = 10
)

$logPath     = Join-Path $env:windir 'Logs\DISM\dism.log'
$systemDrive = $env:SystemDrive.TrimEnd(':')

function Show-ProcessInfo {
    param([string]$Name, [string]$Label)
    $proc = Get-Process -Name $Name -ErrorAction SilentlyContinue
    if ($proc) {
        Write-Host "${Label}: RUNNING" -ForegroundColor Yellow
        $proc | Select-Object Id,
            @{ Name = 'CPU_Sec'; Expression = { [math]::Round($_.CPU, 1) } },
            @{ Name = 'RAM_MB';  Expression = { [math]::Round($_.WorkingSet64 / 1MB, 1) } },
            StartTime | Format-Table -AutoSize | Out-Host
    } else {
        Write-Host "${Label}: not running" -ForegroundColor DarkGray
    }
}

while ($true) {
    Clear-Host
    Write-Host '=== DISM / Servicing Monitor ===' -ForegroundColor Green
    Write-Host ("Time: {0}" -f (Get-Date))
    Write-Host ''

    Show-ProcessInfo -Name 'dism'             -Label 'DISM'
    Show-ProcessInfo -Name 'TrustedInstaller' -Label 'TrustedInstaller (CBS)'
    Write-Host ''

    if (Test-Path -Path $logPath) {
        Write-Host "Last $LogLines DISM log lines:" -ForegroundColor Cyan
        Get-Content -Path $logPath -Tail $LogLines | Out-Host
    } else {
        Write-Host "DISM log not found at $logPath" -ForegroundColor DarkGray
    }
    Write-Host ''

    Write-Host 'System snapshot:' -ForegroundColor Cyan
    $cpu = (Get-Counter '\Processor(_Total)\% Processor Time').CounterSamples[0].CookedValue
    $drive = Get-PSDrive -Name $systemDrive
    [pscustomobject]@{
        'CPU %'   = [math]::Round($cpu, 1)
        Drive     = "$($systemDrive):"
        'Free GB' = [math]::Round($drive.Free / 1GB, 1)
        'Used GB' = [math]::Round($drive.Used / 1GB, 1)
    } | Format-Table -AutoSize | Out-Host

    Write-Host "Refreshing every $IntervalSeconds seconds. Press Ctrl+C to stop." -ForegroundColor DarkGray
    Start-Sleep -Seconds $IntervalSeconds
}
