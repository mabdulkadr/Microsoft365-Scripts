<#
.SYNOPSIS
    Reports Microsoft 365 license usage and waste per SKU.

.DESCRIPTION
    Connects to Microsoft Graph with the Microsoft Graph PowerShell SDK and
    reads the subscribed SKUs (Get-MgSubscribedSku). For every SKU it reports:
      - Total licenses (enabled prepaid units)
      - Consumed licenses
      - Available licenses (total minus consumed)
      - Waste percentage (available as a percentage of the total)

    The report is written to the console as a table and returned as objects.
    Use -ExportCsvPath to also save it as a CSV file.

    The script is strictly read-only: it never assigns, removes, or changes
    any license. It contains no credentials; the connection is interactive
    through Connect-MgGraph with the Organization.Read.All scope (read-only).

.PARAMETER ExportCsvPath
    Optional path of a CSV file to export the report to.

.EXAMPLE
    .\Get-M365LicenseUsageReport.ps1
    Shows the license usage table in the console.

.EXAMPLE
    .\Get-M365LicenseUsageReport.ps1 -ExportCsvPath C:\Reports\LicenseUsage.csv
    Shows the table and exports it to the given CSV file.

.NOTES
    Author:  Mohammad Abdelkader Omar
    Version: 1.0.0
    Requirements: Microsoft Graph PowerShell SDK (Microsoft.Graph module),
    an account with a role that can read organization license data, and the
    Organization.Read.All permission.
    Exit codes: 0 = report completed, 1 = error (module missing, connection
    or query failure).
    Log file: C:\ProgramData\Get-M365LicenseUsageReport\Logs (when writable).
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ExportCsvPath
)

$ErrorActionPreference = 'Stop'

$ScriptName = 'Get-M365LicenseUsageReport'

# ---------------------------------------------------------------------------
# Logging: C:\ProgramData\<Script>\Logs when writable, console otherwise.
# Logging must never make the script fail.
# ---------------------------------------------------------------------------
$script:LogFile = $null
try {
    if ($env:ProgramData) {
        $logFolder = Join-Path -Path $env:ProgramData -ChildPath "$ScriptName\Logs"
        if (-not (Test-Path -Path $logFolder)) {
            New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
        }
        $script:LogFile = Join-Path -Path $logFolder -ChildPath "$ScriptName-$(Get-Date -Format 'yyyyMMdd').log"
    }
}
catch {
    $script:LogFile = $null
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [Parameter(Mandatory = $false)][string]$Level = 'INFO'
    )
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Write-Output $line
    if ($script:LogFile) {
        try { Add-Content -Path $script:LogFile -Value $line -ErrorAction Stop } catch { Write-Verbose 'Log write failed; continuing without file logging.' }
    }
}

# ---------------------------------------------------------------------------
# Main (read-only)
# ---------------------------------------------------------------------------
try {
    Write-Log "Starting $ScriptName."

    if (-not (Get-Module -ListAvailable -Name 'Microsoft.Graph')) {
        Write-Log 'The Microsoft Graph PowerShell SDK (Microsoft.Graph) is not installed. Install it with: Install-Module Microsoft.Graph -Scope CurrentUser' -Level 'ERROR'
        exit 1
    }

    Write-Log 'Connecting to Microsoft Graph (scope: Organization.Read.All)...'
    Connect-MgGraph -Scopes 'Organization.Read.All' -NoWelcome -ErrorAction Stop

    $skus = Get-MgSubscribedSku -All -ErrorAction Stop
    if (-not $skus) {
        Write-Log 'No subscribed SKUs were returned for this tenant.' -Level 'WARNING'
        exit 0
    }

    $report = foreach ($sku in $skus) {
        $total = 0
        if ($sku.PrepaidUnits -and $sku.PrepaidUnits.Enabled) { $total = [int]$sku.PrepaidUnits.Enabled }
        $consumed = [int]$sku.ConsumedUnits
        $available = $total - $consumed
        $wastePercent = 0
        if ($total -gt 0) { $wastePercent = [math]::Round(($available / $total) * 100, 1) }

        [PSCustomObject]@{
            SkuPartNumber   = $sku.SkuPartNumber
            SkuId           = $sku.SkuId
            TotalLicenses   = $total
            Consumed        = $consumed
            Available       = $available
            WastePercent    = $wastePercent
            CapabilityStatus = $sku.CapabilityStatus
        }
    }

    $report = $report | Sort-Object -Property WastePercent -Descending
    $report | Format-Table -AutoSize | Out-String | Write-Output

    if ($ExportCsvPath) {
        $report | Export-Csv -Path $ExportCsvPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        Write-Log "Report exported to $ExportCsvPath"
    }

    Write-Log "Report completed: $($report.Count) SKU(s)." -Level 'SUCCESS'
    $report | Write-Output
    exit 0
}
catch {
    Write-Log "Report failed: $($_.Exception.Message)" -Level 'ERROR'
    exit 1
}
finally {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose 'Disconnect-MgGraph failed silently.' }
}
