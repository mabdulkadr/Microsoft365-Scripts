<#
.TITLE
    Add-IntuneDevicesToStaticGroup - Manage static Azure AD groups for Intune devices

.SYNOPSIS
    Manages static Azure AD groups by adding devices from Intune to these groups.

.DESCRIPTION
    This script automatically connects to Microsoft Graph using app-based authentication with the provided Tenant ID, App ID, and App Secret.
    The script checks for existing static groups with a specified prefix, creates new groups if necessary,
    and adds devices from Intune to these groups. It ensures that no group exceeds 500 members by distributing devices across available groups
    or creating new ones as needed.

.TAGS
    Identity,M365,Intune

.PLATFORM
    Windows 10/11/Server 2019+

.PERMISSIONS
    M365 admin

.AUTHOR
    Mohammad Abdelkader Omar

.VERSION
    1.1.0

.CHANGELOG
    1.1.0 (2026-12-29) - Migrated the group operations from the deprecated AzureAD module to the Microsoft Graph PowerShell SDK (Get-MgGroup, New-MgGroup, Get-MgGroupMember, New-MgGroupMember). The old script called AzureAD cmdlets without ever importing the AzureAD module, so those calls could not run. Connect-MgGraph now also requests the Group.ReadWrite.All scope. Public parameters and behaviour are unchanged.
    1.0.0 (2026-09-16) - Compliance hardening: canonical rich header + ErrorActionPreference Stop

.LASTUPDATE
    2026-09-16

.EXAMPLE
    .\Add-IntuneDevicesToStaticGroup.ps1
    Groups Intune devices into static groups honoring the 500-member cap.

.EXAMPLE
    .\Add-IntuneDevicesToStaticGroup.ps1 -BatchSize 300 -GroupNamePrefix "CorporateDevices-" -EnableLogging
    Groups devices 300 per group with logging enabled.

.NOTES
    Manages static groups only; store the App Secret securely.
    Default log file: GroupCreationLog.txt beside the script.
    Exit codes: 0 = success, 1 = failure.
#>

#Requires -Version 5.1
# Parameters for batch processing and group management
Param (
    [int]$BatchSize = 500,
    [string]$GroupNamePrefix = "Devices-group",
    [int]$NamePadding = 2,  # Number of digits in group numbering
    [switch]$EnableLogging, # Enable logging to a file
    [string]$LogFilePath = "GroupCreationLog.txt"
)

$ErrorActionPreference = 'Stop'

# Anchor relative log paths beside the script (Law 12).
$scriptDirectory = if ($PSScriptRoot) { $PSScriptRoot } elseif ($PSCommandPath) { Split-Path -Parent $PSCommandPath } else { (Get-Location).Path }
if ($LogFilePath -and -not [System.IO.Path]::IsPathRooted($LogFilePath)) { $LogFilePath = Join-Path $scriptDirectory $LogFilePath }

# ============================================================================
# LOCAL LOGGER - timestamped, color-coded console lines with optional file log.
# why: this legacy tool predates the canonical Write-Log block; keep behavior.
# ============================================================================

# Writes one timestamped, color-coded line to console and optionally to file.
Function Log-Message {
    param (
        [string]$Message,
        [string]$MessageType = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $formattedMessage = "[$timestamp] [$MessageType] $Message"

    switch ($MessageType) {
        "INFO" { Write-Host $formattedMessage -ForegroundColor Cyan }
        "SUCCESS" { Write-Host $formattedMessage -ForegroundColor Green }
        "WARNING" { Write-Host $formattedMessage -ForegroundColor Yellow }
        "ERROR" { Write-Host $formattedMessage -ForegroundColor Red }
        default { Write-Host $formattedMessage }
    }

    if ($EnableLogging) {
        # Ensure the log directory exists
        $logDir = Split-Path -Path $LogFilePath
        if (-not (Test-Path -Path $logDir)) {
            New-Item -Path $logDir -ItemType Directory -Force | Out-Null
        }
        Add-Content -Path $LogFilePath -Value $formattedMessage
    }
}


# Install and Import Microsoft Graph Modules
Log-Message "Installing Microsoft Graph modules if required (current user scope)" -MessageType "INFO"

# Install Microsoft Graph Authentication Module if not installed
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    try {
        Install-Module -Name Microsoft.Graph.Authentication -Scope CurrentUser -Repository PSGallery -Force
        Log-Message "Microsoft Graph Authentication Module Installed Successfully" -MessageType "SUCCESS"
    } catch {
        Log-Message "Failed to Install Microsoft Graph Authentication Module: $($_.Exception.Message)" -MessageType "ERROR"
        exit
    }
} else {
    Log-Message "Microsoft Graph Authentication Module Already Installed" -MessageType "SUCCESS"
}

# Install Microsoft.Graph.Beta.DeviceManagement.Actions if not installed
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Beta.DeviceManagement.Actions)) {
    try {
        Install-Module -Name Microsoft.Graph.Beta.DeviceManagement.Actions -Scope CurrentUser -Repository PSGallery -Force
        Log-Message "Microsoft Graph Beta Device Management Module Installed Successfully" -MessageType "SUCCESS"
    } catch {
        Log-Message "Failed to Install Microsoft Graph Beta Device Management Module: $($_.Exception.Message)" -MessageType "ERROR"
        exit
    }
} else {
    Log-Message "Microsoft Graph Beta Device Management Module Already Installed" -MessageType "SUCCESS"
}

# Import necessary modules
Import-Module Microsoft.Graph.Authentication
Import-Module Microsoft.Graph.Groups
Import-Module Microsoft.Graph.Beta.DeviceManagement.Actions


# Authenticate with an MFA enabled account
Connect-MgGraph -Scopes "DeviceManagementConfiguration.ReadWrite.All", "Group.ReadWrite.All"

# Computes the next zero-padded group number from existing prefixed names.
Function Get-NextGroupNumber {
    param (
        [array]$ExistingNames,
        [string]$Prefix,
        [int]$Padding
    )

    $pattern = "^$Prefix(\d{$Padding})$"
    $numbers = foreach ($name in $ExistingNames) {
        if ($name -match $pattern) {
            [int]$matches[1]
        }
    }

    if ($numbers.Count -eq 0) {
        return 1
    } else {
        return ($numbers | Measure-Object -Maximum).Maximum + 1
    }
}

# Creates one static security group; returns the group or $null on failure.
Function Create-NewGroup {
    param (
        [string]$GroupName
    )

    try {
        $newGroup = New-MgGroup -DisplayName $GroupName `
                                     -MailEnabled $false `
                                     -SecurityEnabled $true `
                                     -MailNickname $GroupName `
                                     -Description "Static security group containing up to $BatchSize Windows devices."

        Log-Message "Created group: $GroupName (Id: $($newGroup.Id))" -MessageType "SUCCESS"
        return $newGroup
    } catch {
        Log-Message "Failed to create group $GroupName : $_" -MessageType "ERROR"
        return $null
    }
}

# Adds a device batch to one group, skipping existing members first.
Function Add-DevicesToGroup {
    param (
        [string]$GroupId,
        [array]$Devices,
        [string]$GroupName
    )

    try {
        Log-Message "Retrieving existing members of group '$GroupName'..." -MessageType "INFO"
        $existingMembers = Get-MgGroupMember -GroupId $GroupId -All | Select-Object -ExpandProperty Id
        $existingMemberSet = @{}
        foreach ($memberId in $existingMembers) {
            $existingMemberSet[$memberId] = $true
        }

        $devicesToAdd = $Devices | Where-Object { -not $existingMemberSet.ContainsKey($_.Id) }

        if ($devicesToAdd.Count -eq 0) {
            Log-Message "All devices in batch are already members of group '$GroupName'. Skipping." -MessageType "WARNING"
            return
        }

        Log-Message "Adding $($devicesToAdd.Count) devices to group '$GroupName'..." -MessageType "INFO"

        foreach ($device in $devicesToAdd) {
            try {
                New-MgGroupMember -GroupId $GroupId -DirectoryObjectId $device.Id -ErrorAction Stop
                Log-Message "Added device '$($device.DisplayName)' (Id: $($device.Id)) to group '$GroupName'." -MessageType "SUCCESS"
            } catch {
                Log-Message "Failed to add device '$($device.DisplayName)' (Id: $($device.Id)) to group '$GroupName': $_" -MessageType "ERROR"
            }
        }

        Log-Message "Completed adding devices to group '$GroupName'." -MessageType "SUCCESS"
    } catch {
        Log-Message "Error processing group '$GroupName': $_" -MessageType "ERROR"
    }
}


# ============================================================================
# MAIN - pulls Intune Windows devices and distributes them across prefixed groups.
# ============================================================================

# Retrieves all Windows devices and assigns them to groups without exceeding the cap.
Function Get-DevicesAndAssignToGroups {
    Log-Message "Retrieving all Windows PC devices from Microsoft Graph..." -MessageType "INFO"
    try {
        $allDevices = Get-MgDevice -Filter "startswith(operatingSystem,'Windows')" -All
        if ($allDevices.Count -eq 0) {
            Log-Message "No Windows PC devices found. Exiting script." -MessageType "WARNING"
            return
        }
        Log-Message "Total devices retrieved: $($allDevices.Count)" -MessageType "INFO"
    } catch {
        Log-Message "Error retrieving devices: $_" -MessageType "ERROR"
        exit
    }

    # Initialize hash table to track already assigned devices
    $assignedDevices = @{}

    Log-Message "Retrieving existing groups with prefix '$GroupNamePrefix'..." -MessageType "INFO"
    try {
        $existingGroups = Get-MgGroup -Filter "startswith(displayName,'$GroupNamePrefix')" -All
        $existingGroupNames = $existingGroups | Select-Object -ExpandProperty DisplayName
    } catch {
        Log-Message "Error retrieving existing groups: $_" -MessageType "ERROR"
        exit
    }

    $nextGroupNumber = Get-NextGroupNumber -ExistingNames $existingGroupNames -Prefix $GroupNamePrefix -Padding $NamePadding
    Log-Message "Next group number to create: $nextGroupNumber" -MessageType "INFO"

    # Split devices into batches while respecting the group member limit
    $deviceGroups = @()
    $currentBatch = @()

    foreach ($device in $allDevices) {
        if (-not $assignedDevices.ContainsKey($device.Id)) {
            $currentBatch += $device
            $assignedDevices[$device.Id] = $true

            # Start a new batch if the current batch reaches the BatchSize limit
            if ($currentBatch.Count -eq $BatchSize) {
                $deviceGroups += ,$currentBatch
                $currentBatch = @()
            }
        }
    }

    # Add the remaining devices to the final batch
    if ($currentBatch.Count -gt 0) {
        $deviceGroups += ,$currentBatch
    }

    # Iterate through each device group and assign to groups
    for ($groupIndex = 0; $groupIndex -lt $deviceGroups.Count; $groupIndex++) {
        $groupNumber = $groupIndex + 1
        $groupName = "{0}{1}" -f $GroupNamePrefix, ($groupNumber.ToString()).PadLeft($NamePadding, '0')

        $existingGroup = $existingGroups | Where-Object { $_.DisplayName -eq $groupName }

        if ($existingGroup) {
            Log-Message "Group '$groupName' already exists. Assigning devices to this group." -MessageType "INFO"
            Add-DevicesToGroup -GroupId $existingGroup.Id -Devices $deviceGroups[$groupIndex] -GroupName $groupName
        } else {
            Log-Message "Group '$groupName' does not exist. Creating new group." -MessageType "INFO"
            $newGroup = Create-NewGroup -GroupName $groupName

            if ($newGroup) {
                Add-DevicesToGroup -GroupId $newGroup.Id -Devices $deviceGroups[$groupIndex] -GroupName $groupName
            } else {
                Log-Message "Skipping device assignment for group '$groupName' due to creation failure." -MessageType "ERROR"
            }
        }

        Log-Message "--------------------------------------------------" -MessageType "DEBUG"
    }

    Log-Message "All groups processed and devices assigned successfully." -MessageType "SUCCESS"
}


# Execute the main function
Get-DevicesAndAssignToGroups


