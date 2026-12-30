<#
.TITLE
    Add-DevicesToAzureADGroup - Bulk add devices from CSV to Azure AD group

.SYNOPSIS
    PowerShell script to add devices (from CSV file) to a Microsoft Entra ID group.

.DESCRIPTION
    PowerShell script used to bulk add devices to a group in Microsoft Entra ID, as the Entra ID bulk import functionality requires Device GUIDs rather than the Device Name.
    This script looks up the device based on its name and then adds the device to the specified group.

    Version 2.0.0 migrates the script from the deprecated AzureAD module to the Microsoft Graph
    PowerShell SDK. Behaviour differences are documented under .NOTES and in the tool README
    (section "Graph migration").

    Scope & safety:
    - Read-only lookups plus member additions only; never deletes devices or groups.
    Output contract:
    - Per-device console lines (added / already member / not found); exit 0 = success, 1 = failure.

.TAGS
    Identity,M365

.PLATFORM
    Windows 10/11/Server 2019+

.PERMISSIONS
    Microsoft Graph delegated scopes: Device.Read.All (device lookup) and
    GroupMember.ReadWrite.All (read the group, check membership, add members).
    A directory role such as Groups Administrator is recommended for the signed-in account.

.AUTHOR
    Mohammad Abdelkader Omar

.VERSION
    2.0.0

.CHANGELOG
    2.0.0 (2026-12-30) - Migrated from the deprecated AzureAD module to the Microsoft Graph PowerShell SDK (Get-MgGroup / Get-MgDevice / Get-MgGroupMember / New-MgGroupMember). Device lookup now uses a Graph displayName prefix filter; group membership is read once and checked before adding. Tenant validation pending: no live tenant run yet - first run should be supervised.
    1.0.0 (2026-09-16) - Compliance hardening: canonical rich header + ErrorActionPreference Stop

.LASTUPDATE
    2026-12-30

.EXAMPLE
    .\Add-DevicesToAzureADGroup.ps1 -GroupName "Device Test Group" -InputFile "C:\Scripts\DevicesToAdd.csv"
    Adds listed devices to the named Azure AD group.

.EXAMPLE
    .\Add-DevicesToAzureADGroup.ps1 -GroupName "Lab Devices" -InputFile ".\SampleDevicesFile.csv"
    Adds devices from the bundled sample file to the lab group.

.NOTES
    CSV input must include a DeviceName column.
    Exit codes: 0 = success, 1 = failure.
    Log path: C:\ProgramData\Microsoft365Scripts\Logs\
    Graph migration notes (v2.0.0):
    - Device lookup uses Get-MgDevice -Filter "startswith(displayName,'...')", the closest Graph
      equivalent of the old Get-AzureADDevice -SearchString; keep CSV device names exact.
    - The target group display name must be unique; the script stops if more than one group matches.
    - Already-member devices are detected by reading the group members first, instead of relying
      on a failed add attempt as the old AzureAD version did.
    - The script now runs on Windows PowerShell 5.1 and PowerShell 7 (the AzureAD module required 5.1).
    - Tenant validation pending: this migration was parse- and analyzer-verified only; run it first
      against a test group before production use.
#>

#Requires -Version 5.1
param
(
    [parameter(Mandatory=$true)]
    [string] $GroupName,
    [parameter(Mandatory=$true)]
    [string] $InputFile

)

$ErrorActionPreference = 'Stop'

# ============================================================================
# CONFIGURATION - solution identity for the embedded logging block.
# ============================================================================

$SolutionName = 'Add-DevicesToAzureADGroup'
$ScriptMode   = 'run'

# ============================================================================
# LOGGING BLOCK (embedded canonical Write-Log - General CLI, ProgramData only)
# Single source of truth: Initialize-Log / Write-Banner / Write-Log / Finish-Script.
# ============================================================================

$script:LogRoot  = $null
$script:LogFile  = $null
$script:LogReady = $false

# Creates the ProgramData log folder/file and reports readiness (Type 3 general CLI).
function Initialize-Log {
    [CmdletBinding()]
    param(
        [string]$SolutionName = 'EnterpriseAdminTool',
        [string]$ScriptMode = 'run',
        [ValidateSet('General')]
        [string]$Type = 'General'
    )

    try {
        # General CLI logs to ProgramData only (Type 2 pair folder not used here).
        $script:LogRoot = Join-Path $env:ProgramData "$SolutionName\Logs"
        $script:LogFile = Join-Path $script:LogRoot "$SolutionName`_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"

        if (-not (Test-Path -LiteralPath $script:LogRoot)) {
            $null = [System.IO.Directory]::CreateDirectory($script:LogRoot)
        }
        if (-not (Test-Path -LiteralPath $script:LogFile)) {
            $null = [System.IO.File]::Create($script:LogFile).Dispose()
        }

        $script:LogReady = $true
        return $true
    }
    catch {
        Write-Host "Log initialization failed: $($_.Exception.Message)" -ForegroundColor Red
        $script:LogReady = $false
        return $false
    }
}

# Writes the solution banner to console and log file.
function Write-Banner {
    [CmdletBinding()]
    [Alias('Show-Banner')]
    param()

    $title      = '{0} | {1} | {2}' -f $SolutionName, $ScriptMode, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    $bannerLine = '=' * 78
    $lines      = @('', $bannerLine, $title, $bannerLine)

    foreach ($line in $lines) {
        if ($line -eq $title) {
            Write-Host $line -ForegroundColor White
        } else {
            Write-Host $line -ForegroundColor DarkGray
        }

        if ($script:LogReady -and $script:LogFile) {
            Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue -WhatIf:$false
        }
    }
}

# Writes one timestamped, level-colored line to console and log file.
function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [AllowEmptyString()]
        [string]$Message = "",
        [ValidateSet("INFO", "SUCCESS", "WARNING", "ERROR", "DEBUG")]
        [string]$Level = "INFO"
    )

    if ([string]::IsNullOrEmpty($Message)) { return }

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    # Console = clean, no timestamp/level prefix - color alone conveys severity.
    # File    = detailed - keeps [timestamp] [LEVEL] for fleet troubleshooting.
    $fileLine  = "[$timestamp] [$Level] $Message"

    $color = switch ($Level) {
        "DEBUG"   { "DarkGray" }
        "INFO"    { "Cyan" }
        "SUCCESS" { "Green" }
        "WARNING" { "Yellow" }
        "ERROR"   { "Red" }
    }
    Write-Host $Message -ForegroundColor $color

    if ($script:LogReady -and $script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $fileLine -Encoding UTF8 -ErrorAction SilentlyContinue -WhatIf:$false
    }
}

# Logs the final message and terminates with the given exit code.
function Finish-Script {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$ExitCode,
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [ValidateSet("INFO", "SUCCESS", "WARNING", "ERROR", "DEBUG")]
        [string]$Level = "INFO",
        [switch]$NoExit
    )

    Write-Log -Message $Message -Level $Level
    if (-not $NoExit) {
        exit $ExitCode
    }
}

$null = Initialize-Log -SolutionName $SolutionName -ScriptMode $ScriptMode -Type 'General'
Write-Banner

# ============================================================================
# CONNECTION - ensures a live Azure AD session, prompting only when required.
# ============================================================================

# Ensures a Microsoft Graph connection carrying the required scopes; connects only when required.
function Create-GraphConnection
{
    # Reuses the current Graph session when it already carries the required scopes.
    $requiredScopes = @('Device.Read.All', 'GroupMember.ReadWrite.All')
    try
    {
        $context = Get-MgContext -ErrorAction Stop
        if (-not $context)
        {
            Connect-MgGraph -Scopes $requiredScopes -NoWelcome -ErrorAction Stop
            return
        }
        $missingScopes = @($requiredScopes | Where-Object { $context.Scopes -notcontains $_ })
        if ($missingScopes.Count -gt 0)
        {
            Connect-MgGraph -Scopes $requiredScopes -NoWelcome -ErrorAction Stop
        }
    }
    catch
    {
        Finish-Script -ExitCode 1 -Message "An exception has occurred attempting to connect to Microsoft Graph: $($_.Exception.Message)" -Level 'ERROR'
    }
}

# Microsoft Graph PowerShell SDK modules used by this script must be present.
foreach ($moduleName in @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Groups', 'Microsoft.Graph.Identity.DirectoryManagement'))
{
    if (-not (Get-Module -ListAvailable -Name $moduleName))
    {
        Finish-Script -ExitCode 1 -Message "The required Microsoft Graph module '$moduleName' is not installed. Install the SDK with: Install-Module Microsoft.Graph -Scope CurrentUser" -Level 'ERROR'
    }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Groups -ErrorAction Stop
Import-Module Microsoft.Graph.Identity.DirectoryManagement -ErrorAction Stop
Create-GraphConnection

# Get the group object from Microsoft Graph (exact display-name match)
#
$escapedGroupName = $GroupName -replace "'", "''"
$graphGroups = @(Get-MgGroup -Filter ("displayName eq '{0}'" -f $escapedGroupName) -ErrorAction Stop)
if ($graphGroups.Count -eq 0)
{
    Finish-Script -ExitCode 1 -Message ("A group with the name '{0}' was not found. No actions performed." -f $GroupName) -Level 'WARNING'
}
if ($graphGroups.Count -gt 1)
{
    Finish-Script -ExitCode 1 -Message ("More than one group with the name '{0}' was found. The group display name must be unique for this script. No actions performed." -f $GroupName) -Level 'ERROR'
}
$GraphGroup = $graphGroups[0]

# Read the current group members once, so already-member devices are skipped deterministically
#
$existingMemberIds = @{}
foreach ($member in (Get-MgGroupMember -GroupId $GraphGroup.Id -All -ErrorAction Stop))
{
    $existingMemberIds[$member.Id] = $true
}

# Get devices input file
#
$DeviceCsv = Import-Csv -Path $InputFile -ErrorAction Stop
if (-not $DeviceCsv)
{
    Finish-Script -ExitCode 1 -Message ("An error has occurred reading the device CSV file: '{0}'. No actions performed." -f $InputFile) -Level 'ERROR'
}

# Add the devices to the group retrieved from Microsoft Graph
#
$counter = 1
foreach ($DeviceInfo in $DeviceCsv)
{
    Write-Log -Message ("{0} of {1} - Processing the device '{2}'" -f $counter, $DeviceCsv.Count, $DeviceInfo.DeviceName) -Level 'INFO'

    # Get the device object(s), as the Object ID is required to add a device to a group.
    # Graph equivalent of the old AzureAD -SearchString lookup: a displayName prefix match.
    $escapedDeviceName = $DeviceInfo.DeviceName -replace "'", "''"
    $graphDevices = @(Get-MgDevice -Filter ("startswith(displayName,'{0}')" -f $escapedDeviceName) -ErrorAction Stop)

    # If device(s) were found - add them to the group
    #
    if ($graphDevices.Count -gt 0)
    {
        # Loop, as multiple devices can exist with the same name
        foreach ($Device in $graphDevices)
        {
            if ($existingMemberIds.ContainsKey($Device.Id))
            {
                Write-Log -Message ("The device '{0}' (ID: {1}) is already a member of the group. Skipped." -f $DeviceInfo.DeviceName, $Device.Id) -Level 'WARNING'
                continue
            }
            Write-Log -Message ("Adding the device '{0}' with the device ID: {1}" -f $DeviceInfo.DeviceName, $Device.Id) -Level 'INFO'
            try
            {
                New-MgGroupMember -GroupId $GraphGroup.Id -DirectoryObjectId $Device.Id -ErrorAction Stop
                $existingMemberIds[$Device.Id] = $true
                Write-Log -Message ("Added the device '{0}' to the group '{1}'." -f $DeviceInfo.DeviceName, $GroupName) -Level 'SUCCESS'
            }
            catch
            {
                Write-Log -Message "An exception occurred adding the device to the group: $($_.Exception.Message)" -Level 'WARNING'
            }
        }
    }
    else
    {
        Write-Log -Message "The device could not be found in Microsoft Entra ID" -Level 'WARNING'
    }
    $counter++
}

Finish-Script -ExitCode 0 -Message "Device processing complete." -Level 'SUCCESS'
