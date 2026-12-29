# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed

- Documentation standardised to the unified layout: README restructured (Overview / Features / Requirements / Installation / Usage / Examples / Safety / Logging & Exit Codes), badge row reduced to the standard set, and this CHANGELOG plus CONTRIBUTING.md introduced. (2026-12-29)
- Emoji removed from log/host messages in 4 scripts (Get-GuestUserReport, Get-M365InactiveUserReport, Get-HybridUserAuditReport, Remove-GuestUsersFromCsv) — character removal only, no logic change; verified with pwsh ParseFile and PSScriptAnalyzer (0 errors). (2026-12-29)
- Get-M365UserLastActivityReport: documented the known MSOnline limitation in the script header and its README (no forced Microsoft Graph migration — the Graph signInActivity equivalent needs Entra ID P1/P2 and has different semantics). No behaviour change. (2026-12-29)

> For the project history before this file was introduced, see the Git commit history.
