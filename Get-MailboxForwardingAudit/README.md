<div align="center">

# 💻 Get-MailboxForwardingAudit

**Read-only Exchange Online audit that finds mailbox forwarding settings and inbox rules that forward or redirect mail, and flags external targets.**

Mailbox-level forwarding properties and per-mailbox inbox rules are checked; every target is compared with the tenant accepted domains.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Exchange Online](https://img.shields.io/badge/Exchange%20Online-PowerShell-0078D4?style=for-the-badge)](#%EF%B8%8F-requirements)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](#-license)
[![Version](https://img.shields.io/badge/Version-1.0.0-334155?style=for-the-badge)](#-overview)

</div>

---

# 📖 Overview

**Get-MailboxForwardingAudit** hunts one of the most common mailbox-compromise patterns: silent forwarding. Attackers (and occasionally users) set a forwarding address or a hidden inbox rule that copies mail to an external mailbox. This audit enumerates both mechanisms across all user and shared mailboxes and marks every target as internal or external, so external findings can be reviewed first.

The script never changes a mailbox or a rule.

---

# ✨ Features

* Mailbox-level: `ForwardingAddress`, `ForwardingSmtpAddress`, and `DeliverToMailboxAndForward` for every user and shared mailbox
* Rule-level: inbox rules with `ForwardTo`, `ForwardAsAttachmentTo`, or `RedirectTo` (skippable with `-SkipInboxRules` on large tenants)
* External flag computed against `Get-AcceptedDomain`
* Console table plus pipeline objects; optional CSV export with `-ExportCsvPath`
* Strictly read-only

---

# 📂 Project Structure

```text
Get-MailboxForwardingAudit
│
├── Get-MailboxForwardingAudit.ps1
└── README.md
```

---

# 🚀 Usage

### Basic Usage

```powershell
.\Get-MailboxForwardingAudit.ps1
```

### With Parameters

```powershell
.\Get-MailboxForwardingAudit.ps1 -ExportCsvPath C:\Reports\ForwardingAudit.csv -SkipInboxRules
```

# ⚙️ Parameters

| Parameter | Default | Description |
| --- | --- | --- |
| `-ExportCsvPath` | none | Optional path of a CSV file to export the findings to |
| `-SkipInboxRules` | off | Skips the per-mailbox inbox rule scan (faster on large tenants) |

### Exit Codes

* `0` = audit completed
* `1` = error (module missing, connection or query failure)

# ⚙️ Requirements

### PowerShell
* Windows PowerShell 5.1 or PowerShell 7

### Modules and Permissions
* Exchange Online PowerShell module (`ExchangeOnlineManagement`) installed
* Interactive sign-in via `Connect-ExchangeOnline`, with a role that can read mailbox and rule configuration (for example Global Reader or Exchange Administrator)

### Logging
* `C:\ProgramData\Get-MailboxForwardingAudit\Logs\` (when writable)

---

# 🛡 Operational Notes

* A finding is not automatically malicious: helpdesk forwarding, ticketing systems, and shared-mailbox workflows are legitimate. Review external findings with the mailbox owner before removing anything.
* The rule scan reads rules mailbox by mailbox; on tenants with thousands of mailboxes, run with `-SkipInboxRules` first for the quick mailbox-level pass, then run the full audit off-hours.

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
