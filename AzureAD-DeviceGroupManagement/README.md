<div align="center">

# 💻 AzureAD-DeviceGroupManagement

**Group Intune devices into static Entra ID groups (interactive flow).**

Prefix-based discovery, overflow groups, batched assignment — with manual sign-in.

[![Mode](https://img.shields.io/badge/Mode-CLI-334155?style=for-the-badge)](#-usage)
[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11-0F172A?style=for-the-badge)](#%EF%B8%8F-requirements)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](#-license)
[![Version](https://img.shields.io/badge/Version-1.0.0-334155?style=for-the-badge)](#-overview)

[Overview](#-overview) • [Features](#-features) • [Usage](#-usage) • [Parameters](#%EF%B8%8F-parameters) • [License](#-license)

</div>

---

# 📖 Overview

**AzureAD-DeviceGroupManagement** is a PowerShell script that manages static Entra ID groups for Intune devices. It connects to Microsoft Graph, finds or creates prefix-matched groups, and distributes devices so no group exceeds the member limit.

---

# ✨ Features

* Prefix-based static group discovery with automatic overflow creation
* Intune Windows-device retrieval with batched assignment
* Configurable batch size and zero-padded group numbering
* Optional file logging for auditing and troubleshooting

---

# 📂 Project Structure

```text
AzureAD-DeviceGroupManagement
│
├── Add-IntuneDevicesToStaticGroup.ps1
└── README.md
```

---

# 🚀 Usage

### Basic Usage
```powershell
.\Add-IntuneDevicesToStaticGroup.ps1
```

### With Parameters
```powershell
.\Add-IntuneDevicesToStaticGroup.ps1 -BatchSize 300 -GroupNamePrefix "CorporateDevices-" -NamePadding 3 -EnableLogging -LogFilePath "D:\Logs\AzureADGroupManagement.log"
```

---

# ⚙️ Parameters

| Parameter | Type | Required | Default | Description |
|-----------|------|----------|---------|-------------|
| `BatchSize` | Int | No | `500` | Max devices per group before a new overflow group is created. |
| `GroupNamePrefix` | String | No | `Devices-group` | Prefix for discovered/created static groups. |
| `NamePadding` | Int | No | `2` | Zero-padded digits in group numbering (`01`, `02`, …). |
| `EnableLogging` | Switch | No | off | Writes operations to the log file. |
| `LogFilePath` | String | No | `GroupCreationLog.txt` (beside the script) | Log file path (used with `-EnableLogging`). |

### Log Format
```
[2024-11-10 14:23:45] [INFO] Retrieving all Windows PC devices from Microsoft Graph...
[2024-11-10 14:23:50] [SUCCESS] Total devices retrieved: 1500
```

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
* PowerShell **5.1 or later**
* Microsoft Graph modules (auto-installed if missing): `Microsoft.Graph.Authentication`, `Microsoft.Graph.Groups`, `Microsoft.Graph.Beta.DeviceManagement.Actions`
* Sign-in requests the `DeviceManagementConfiguration.ReadWrite.All` and `Group.ReadWrite.All` scopes
* Version 1.1.0 (2026-12-29) migrated the group operations from the deprecated AzureAD module to the Microsoft Graph PowerShell SDK. The old script called AzureAD cmdlets without importing the AzureAD module, so those calls could not run.

### Permissions
* Entra ID admin able to create groups and manage memberships; Intune device read.

---

# 🛡 Operational Notes
* Manages **static** memberships only, with no dynamic rules.
* Store the App Secret securely; avoid hardcoding sensitive data and prefer Key Vault or Secret Store.
* Unattended app-only variant: [`AzureAD-DeviceGroupManagement-AppAuth`](../AzureAD-DeviceGroupManagement-AppAuth/README.md).

---

## 👤 Author

**Mohammad Abdelkader Omar**
GitHub: [@mabdulkadr](https://github.com/mabdulkadr)
Website: [momar.tech](https://momar.tech)

---

## 📜 License
This project is licensed under the [MIT License](https://opensource.org/licenses/MIT).

---

## ⚠ Disclaimer

This skill and every script it generates are provided as-is with no warranty of any kind. Test generated tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.

---
<div align="center">

⭐ **If this skill saves you time, star the repo — it helps others find it.**

[Report an Issue](../../issues) · [momar.tech](https://momar.tech)

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-FFDD00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://www.buymeacoffee.com/mabdulkadrx)

</div>
