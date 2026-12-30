<div align="center">

# 💻 Add-DevicesToAzureADGroup

**Bulk-add devices to an Entra ID group by device name.**

Resolves names to Device Object IDs first — the step Azure AD's bulk import can't do.

[![Mode](https://img.shields.io/badge/Mode-CLI-334155?style=for-the-badge)](#-usage)
[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11-0F172A?style=for-the-badge)](#%EF%B8%8F-requirements)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](#-license)
[![Version](https://img.shields.io/badge/Version-2.0.0-334155?style=for-the-badge)](#-overview)

[Overview](#-overview) • [Features](#-features) • [Usage](#-usage) • [Parameters](#%EF%B8%8F-parameters) • [License](#-license)

</div>

---

# 📖 Overview

**Add-DevicesToAzureADGroup** is a PowerShell script that bulk-adds devices to an Entra ID group from a CSV of device names. Azure AD bulk import needs Device Object IDs, so the script looks each name up dynamically, adds every match (including duplicate names), and skips devices that are missing or already members.

---

# ✨ Features

* Bulk add from a CSV of device names
* Automatic Device ID lookup per name
* Handles duplicate device names (adds all matches)
* Skips not-found / already-member devices with per-device output

---

# 📂 Project Structure

```text
Add-DevicesToAzureADGroup
│
├── Add-DevicesToAzureADGroup.ps1
├── SampleDevicesFile.csv
└── README.md
```

---

# 🚀 Usage

### Basic Usage
```powershell
.\Add-DevicesToAzureADGroup.ps1 -GroupName "Device Test Group" -InputFile "C:\Scripts\DevicesToAdd.csv"
```

### CSV Format
```csv
DeviceName
Device-01
Device-02
Device-03
```

Device names must match Entra ID exactly.

---

# ⚙️ Parameters

| Parameter | Type | Required | Default | Description |
|-----------|------|----------|---------|-------------|
| `GroupName` | String | Yes | — | Target Entra ID group name. |
| `InputFile` | String | Yes | — | CSV path with a `DeviceName` column. |

### Exit Codes
| Code | Status |
| ---- | ------ |
| 0    | Success |
| 1    | Failure |

---

# ⚙️ Requirements

### Operating System
* Windows 10 / Windows 11

### PowerShell
* PowerShell **5.1 or later** (PowerShell 7 also works since v2.0.0)
* Microsoft Graph PowerShell SDK (`Install-Module Microsoft.Graph -Scope CurrentUser`) — modules `Microsoft.Graph.Groups` and `Microsoft.Graph.Identity.DirectoryManagement`

### Permissions
* Delegated Graph scopes consented at connect: `Device.Read.All` and `GroupMember.ReadWrite.All`; a directory role such as Groups Administrator is recommended.

---

# 🛡 Operational Notes
* Connects to Microsoft Graph automatically before operating (reuses an existing session when it already carries the required scopes).
* Members already in the group are skipped, not errored.
* Sample input: `SampleDevicesFile.csv` in this folder.
* Reference: [Andrew IT Dev Lab — Add Devices to Group in Azure AD](https://github.com/andrewitdevlab/blog-content/tree/main/Azure%20AD/Scripts/Add%20Devices%20to%20Group).

---

### Graph migration (v2.0.0)

Version 2.0.0 replaces the deprecated `AzureAD` module with the Microsoft Graph PowerShell SDK (`Get-MgGroup`, `Get-MgDevice`, `Get-MgGroupMember`, `New-MgGroupMember`). Public parameters (`-GroupName`, `-InputFile`) and the per-device output contract (added / already member / not found, exit 0/1) are unchanged. Documented differences:

* **Device lookup:** the old `Get-AzureADDevice -SearchString` is replaced by the closest Graph equivalent, a `displayName` prefix filter (`startswith(displayName, '...')`). Keep CSV device names exact; every prefix match is processed, as before.
* **Group lookup:** exact display-name match, and the name must now be unique — the script stops with an error if more than one group shares the name (the AzureAD version behaved ambiguously in that case).
* **Already-member handling:** group members are read once up front and membership is checked before adding, instead of relying on a failed add attempt.
* **Platform:** the tool now runs on Windows PowerShell 5.1 and PowerShell 7 (the AzureAD module required 5.1).
* **Permissions:** delegated Graph scopes `Device.Read.All` + `GroupMember.ReadWrite.All`, consented via `Connect-MgGraph` at runtime.

> **Tenant validation pending:** the migration is parse- and analyzer-verified, but has not yet had a live run against a tenant. First run by the owner should be supervised, against a test group.
