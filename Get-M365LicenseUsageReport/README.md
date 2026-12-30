<div align="center">

# 💻 Get-M365LicenseUsageReport

**Read-only Microsoft Graph report that shows total, consumed, and available licenses per SKU, with the waste percentage.**

Built on the Microsoft Graph PowerShell SDK (Get-MgSubscribedSku). Nothing is assigned or changed.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-SDK-00B7C3?style=for-the-badge)](#%EF%B8%8F-requirements)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](#-license)
[![Version](https://img.shields.io/badge/Version-1.0.0-334155?style=for-the-badge)](#-overview)

</div>

---

# 📖 Overview

**Get-M365LicenseUsageReport** gives a tenant-wide, SKU-level view of license position in one run: how many licenses you own, how many are consumed, how many are sitting unused, and what percentage of each SKU is waste. SKUs are sorted by waste percentage so the biggest savings surface first.

It complements `Get-EntraLicenseReport` (per-user assignment matrix) and `Invoke-M365LicenseReport` (allocation report): this tool is the quick tenant-level summary.

---

# ✨ Features

* One row per subscribed SKU: SkuPartNumber, SkuId, total, consumed, available, waste %, capability status
* Sorted by waste percentage, descending
* Console table plus pipeline objects; optional CSV export with `-ExportCsvPath`
* Strictly read-only — connects with the read-only `Organization.Read.All` scope

---

# 📂 Project Structure

```text
Get-M365LicenseUsageReport
│
├── Get-M365LicenseUsageReport.ps1
└── README.md
```

---

# 🚀 Usage

### Basic Usage

```powershell
.\Get-M365LicenseUsageReport.ps1
```

### With Parameters

```powershell
.\Get-M365LicenseUsageReport.ps1 -ExportCsvPath C:\Reports\LicenseUsage.csv
```

# ⚙️ Parameters

| Parameter | Default | Description |
| --- | --- | --- |
| `-ExportCsvPath` | none | Optional path of a CSV file to export the report to |

### Exit Codes

* `0` = report completed
* `1` = error (module missing, connection or query failure)

# ⚙️ Requirements

### PowerShell
* Windows PowerShell 5.1 or PowerShell 7

### Modules and Permissions
* Microsoft Graph PowerShell SDK (`Microsoft.Graph`) installed
* Interactive sign-in via `Connect-MgGraph` with the `Organization.Read.All` scope, and an account whose role can read organization license data

### Logging
* `C:\ProgramData\Get-M365LicenseUsageReport\Logs\` (when writable)

---

# 🛡 Operational Notes

* "Total" counts the enabled prepaid units of each SKU; suspended or warning units are not counted as usable licenses.
* Available licenses are a point-in-time figure — check again after large joiner/leaver waves before reducing a subscription.

---

## 👤 Author
**Mohammad Abdelkader Omar**
GitHub: [@mabdulkadr](https://github.com/mabdulkadr)
Website: [momar.tech](https://momar.tech)

## 📜 License
This project is licensed under the [MIT License](https://opensource.org/licenses/MIT).

---

## ⚠ Disclaimer

These tools are provided as-is with no warranty of any kind. Test generated tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.
