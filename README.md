<div align="center">

# 📦 Microsoft365-Scripts

**PowerShell toolkit for Microsoft 365 and Entra ID administration**

28 tools across 6 domains — every tool lives in its own folder with its script and README.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=flat-square&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Windows](https://img.shields.io/badge/Windows-10%2F11-0F172A?style=flat-square)](#️-requirements)
[![Tools](https://img.shields.io/badge/Tools-28-10B981?style=flat-square)](#-index)
[![CI](https://github.com/mabdulkadr/Microsoft365-Scripts/actions/workflows/ci.yml/badge.svg)](https://github.com/mabdulkadr/Microsoft365-Scripts/actions)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square)](#-license)

</div>

---

## 📋 Overview

Microsoft365-Scripts is a set of 28 PowerShell tools for Microsoft 365 and Entra ID work: reporting, auditing, group management, guest lifecycle, licensing, and bulk administration. Each tool has its own folder with a script and README, and all of them use the same header, logging, and report layout. They run on PowerShell 5.1.

## ✨ Features

- 28 self-contained CLI (command-line) tools across six Microsoft 365 and Entra ID domains
- A canonical header, structured logging, and reports written beside the script in every tool
- Shared conventions across the collection keep behavior consistent between tools

## ⚙️ Requirements

- Windows 10 / Windows 11 with PowerShell **5.1 or later**
- Per-tool modules and Graph permissions are listed in each tool's README
- Logs: `C:\ProgramData\<ToolName>\Logs\` (general CLI tools)

## 🚀 Installation

Download or clone the repository, then run any tool from its own folder:

```powershell
git clone https://github.com/mabdulkadr/Microsoft365-Scripts.git
cd Microsoft365-Scripts
```

## 💻 Usage

Open a tool's folder and run its script. Each tool's README documents its parameters, exit codes, requirements, and operational notes.

```powershell
cd Get-EntraLicenseReport
.\Get-EntraLicenseReport.ps1
```

## 📚 Index

### 📊 Reporting & Audit (Entra ID)

| Tool | What it does |
|------|--------------|
| [Get-EntraAdminRoleReport](Get-EntraAdminRoleReport/README.md) | Admin role assignments and privileged-access posture |
| [Get-EntraAppRegistrationAudit](Get-EntraAppRegistrationAudit/README.md) | App registration and credential hygiene audit |
| [Get-EntraCAReport](Get-EntraCAReport/README.md) | Conditional Access policy coverage report |
| [Get-EntraDirectoryAudit](Get-EntraDirectoryAudit/README.md) | Directory audit log review with sensitive-operation flags |
| [Get-EntraGroupAudit](Get-EntraGroupAudit/README.md) | Group inventory with optional member export |
| [Get-EntraGuestUserAudit](Get-EntraGuestUserAudit/README.md) | Guest user posture audit |
| [Get-EntraLicenseReport](Get-EntraLicenseReport/README.md) | Per-user license assignment matrix + waste spotlight |
| [Get-M365LicenseUsageReport](Get-M365LicenseUsageReport/README.md) | Tenant-level license usage per SKU: total, consumed, available, waste % (Graph) |
| [Get-EntraRiskyUsers](Get-EntraRiskyUsers/README.md) | Risky users + 14-day risk detections |
| [Get-EntraSignInReport](Get-EntraSignInReport/README.md) | Sign-in log analysis (failures, MFA, legacy auth, risk) |

### 📊 Reporting (Exchange / Mailbox)

| Tool | What it does |
|------|--------------|
| [Get-GroupMailboxActivityReport](Get-GroupMailboxActivityReport/README.md) | Per-group mailbox activity (7/30/90d) with HTML dashboard + email |
| [Get-MailboxForwardingAudit](Get-MailboxForwardingAudit/README.md) | Mailbox forwarding and inbox-rule audit with external-target flags (EXO) |
| [Get-M365UserActivityReport](Get-M365UserActivityReport/README.md) | Exchange Online last-logon per mailbox |
| [Get-M365UserLastActivityReport](Get-M365UserLastActivityReport/README.md) | Real last-logon report with inactivity filters |
| [Get-PasswordExpiryReport](Get-PasswordExpiryReport/README.md) | Password change/expiry reports, six angles |
| [GetM365InactiveUserReport](GetM365InactiveUserReport/README.md) | Inactive users from Graph sign-in activity |
| [HybridUserAudit](HybridUserAudit/README.md) | Merged on-prem AD + Entra ID user report |
| [Invoke-M365LicenseReport](Invoke-M365LicenseReport/README.md) | License allocation and usage (SKU-level) |

### 👥 Group Management

| Tool | What it does |
|------|--------------|
| [Add-DevicesToAzureADGroup](Add-DevicesToAzureADGroup/README.md) | Bulk-add devices to a group by device name |
| [Add-UsersToAzureADGroup](Add-UsersToAzureADGroup/README.md) | Bulk-add users to a security group from CSV |
| [AzureAD-DeviceGroupManagement](AzureAD-DeviceGroupManagement/README.md) | Static Intune device groups (interactive flow) |
| [AzureAD-DeviceGroupManagement-AppAuth](AzureAD-DeviceGroupManagement-AppAuth/README.md) | Static Intune device groups (app-only, unattended) |
| [New-DynamicGroupFromCsv](New-DynamicGroupFromCsv/README.md) | Bulk dynamic groups from CSV |
| [New-DynamicGroupByKeyword](New-DynamicGroupByKeyword/README.md) | One dynamic group by device-name keyword |
| [New-DynamicGroupFromAdOu](New-DynamicGroupFromAdOu/README.md) | Mirror on-prem OUs as dynamic device groups |
| [Add-ExchangeOnlineUsersToDistributionGroup](Add-ExchangeOnlineUsersToDistributionGroup/README.md) | Bulk-add users to an EXO distribution group |

### 🧑‍💼 Guest Lifecycle

| Tool | What it does |
|------|--------------|
| [Get-GuestUserReport](Get-GuestUserReport/README.md) | Guest inventory export (audit first) |
| [Remove-GuestUsersFromCsv](Remove-GuestUsersFromCsv/README.md) | Bulk guest removal with safety checks (remove second) |

### 🛡️ Bulk Administration

| Tool | What it does |
|------|--------------|
| [BulkUserResetTool](BulkUserResetTool/README.md) | Bulk password reset, session revoke, sign-in block, device disable |

### 📝 Documentation

| Tool | What it does |
|------|--------------|
| [Invoke-M365Documentation](Invoke-M365Documentation/README.md) | Word documentation for Intune + Entra ID via menu picker |

## 🗂️ Project Structure

```text
Microsoft365-Scripts
├── README.md                          ← this catalog
├── Get-EntraAdminRoleReport/
│   ├── Get-EntraAdminRoleReport.ps1
│   └── README.md
├── Remove-GuestUsersFromCsv/
│   ├── Remove-GuestUsersFromCsv.ps1
│   ├── sample-guests.csv
│   └── README.md
└── … (one folder per tool, same shape)
```

Every tool folder contains its script plus its own README with parameters, exit codes, requirements, and operational notes.

## 🛡️ Safety

- Test every tool in staging before production, as described in each README's Disclaimer
- Guest lifecycle order: `Get-GuestUserReport` (audit), then `Remove-GuestUsersFromCsv` (remove)
- Dynamic-group variants: CSV bulk, single keyword, or on-prem OU mirror. Pick the one that fits the task

## 📊 Logging & Exit Codes

Logs are written to `C:\ProgramData\<ToolName>\Logs\` for the general CLI tools. Each tool's README documents its own exit codes.

## 📜 Changelog

See [CHANGELOG.md](CHANGELOG.md) for the full release history.

## 🤝 Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for how to propose changes.

## 👤 Author

**Mohammad Abdelkader Omar**
GitHub: [@mabdulkadr](https://github.com/mabdulkadr)
Website: [momar.tech](https://momar.tech)

Tool page: [Microsoft 365 Scripts on momar.tech](https://www.momar.tech/p/microsoft-365-scripts-tool.html)

## 📄 License

This project is licensed under the [MIT License](LICENSE).

## ⚠️ Disclaimer

These tools are provided as-is with no warranty of any kind. Test generated tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.

---

<div align="center">

⭐ **If these tools save you time, star the repo — it helps others find it.**

[Report an Issue](https://github.com/mabdulkadr/Microsoft365-Scripts/issues) · [momar.tech](https://momar.tech)

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-FFDD00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://www.buymeacoffee.com/mabdulkadrx)

</div>
