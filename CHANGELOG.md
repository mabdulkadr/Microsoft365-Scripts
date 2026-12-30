# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `Add-DevicesToAzureADGroup` 2.0.0: migrated from the deprecated AzureAD module to the Microsoft Graph PowerShell SDK (`Get-MgGroup` / `Get-MgDevice` / `Get-MgGroupMember` / `New-MgGroupMember`; delegated scopes `Device.Read.All`, `GroupMember.ReadWrite.All`). Device lookup now uses a Graph `displayName` prefix filter, group display name must be unique, and membership is checked before adding. Parameters and exit-code contract unchanged. Tenant validation pending — no live tenant run yet.

- `Get-M365LicenseUsageReport`: tenant-level license usage per SKU (total, consumed, available, waste percentage) using the Microsoft Graph PowerShell SDK (`Get-MgSubscribedSku`, read-only `Organization.Read.All` scope), with optional CSV export.
- `Get-MailboxForwardingAudit`: read-only Exchange Online audit of mailbox forwarding properties and forwarding/redirect inbox rules, flagging targets outside the tenant accepted domains, with optional CSV export.

- SECURITY.md, GitHub issue templates, and a pull request template (community health files, unified across the author's repositories).
- Documented known-limitation notes in the `Add-DevicesToAzureADGroup` and `Get-GroupMailboxActivityReport` READMEs (AzureAD module dependency; Graph migration deferred with the technical reason recorded).

### Changed

- `Add-IntuneDevicesToStaticGroup` 1.1.0: group operations migrated from the deprecated AzureAD module to the Microsoft Graph PowerShell SDK (the old script called AzureAD cmdlets without importing the module). `Connect-MgGraph` now also requests the `Group.ReadWrite.All` scope. Public parameters and behaviour are unchanged.
- Root README: added the live CI status badge and the momar.tech tool-page link.


### Changed

- Documentation standardised to the unified layout: README restructured (Overview / Features / Requirements / Installation / Usage / Examples / Safety / Logging & Exit Codes), badge row reduced to the standard set, and this CHANGELOG plus CONTRIBUTING.md introduced. (2026-12-29)
- Emoji removed from log/host messages in 4 scripts (Get-GuestUserReport, Get-M365InactiveUserReport, Get-HybridUserAuditReport, Remove-GuestUsersFromCsv) — character removal only, no logic change; verified with pwsh ParseFile and PSScriptAnalyzer (0 errors). (2026-12-29)
- Get-M365UserLastActivityReport: documented the known MSOnline limitation in the script header and its README (no forced Microsoft Graph migration — the Graph signInActivity equivalent needs Entra ID P1/P2 and has different semantics). No behaviour change. (2026-12-29)

> For the project history before this file was introduced, see the Git commit history.
