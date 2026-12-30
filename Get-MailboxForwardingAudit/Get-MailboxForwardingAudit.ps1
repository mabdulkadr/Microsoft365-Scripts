<#
.SYNOPSIS
    Audits mailbox forwarding settings and inbox rules in Exchange Online.

.DESCRIPTION
    Read-only security audit that looks for mail forwarding, a common data
    exfiltration and persistence technique:
      - Mailbox-level forwarding: ForwardingAddress, ForwardingSmtpAddress,
        and DeliverToMailboxAndForward on every user and shared mailbox.
      - Inbox rules (Get-InboxRule) that forward, forward as attachment, or
        redirect messages to another address.

    Every finding is flagged as internal or external by comparing the target
    domain against the tenant accepted domains (Get-AcceptedDomain). External
    findings deserve immediate review.

    Results are written to the console as a table and returned as objects.
    Use -ExportCsvPath to also save them as a CSV file. The script never
    changes any mailbox or rule, and it contains no credentials; the
    connection is interactive through Connect-ExchangeOnline.

.PARAMETER ExportCsvPath
    Optional path of a CSV file to export the findings to.

.PARAMETER SkipInboxRules
    Skips the per-mailbox inbox rule scan (faster; mailbox-level forwarding
    is still audited). Rule scans are slow on large tenants.

.EXAMPLE
    .\Get-MailboxForwardingAudit.ps1
    Audits mailbox forwarding and inbox rules and shows the findings.

.EXAMPLE
    .\Get-MailboxForwardingAudit.ps1 -ExportCsvPath C:\Reports\ForwardingAudit.csv -SkipInboxRules
    Audits mailbox-level forwarding only and exports the findings to CSV.

.NOTES
    Author:  Mohammad Abdelkader Omar
    Version: 1.0.0
    Requirements: Exchange Online PowerShell module (ExchangeOnlineManagement)
    and an account with a role that can read mailbox and rule configuration
    (for example Global Reader or Exchange Administrator).
    Exit codes: 0 = audit completed, 1 = error (module missing, connection
    or query failure).
    Log file: C:\ProgramData\Get-MailboxForwardingAudit\Logs (when writable).
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ExportCsvPath,

    [Parameter(Mandatory = $false)]
    [switch]$SkipInboxRules
)

$ErrorActionPreference = 'Stop'

$ScriptName = 'Get-MailboxForwardingAudit'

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

function Get-TargetDomain {
    param([Parameter(Mandatory = $false)][string]$Address)
    if ([string]::IsNullOrWhiteSpace($Address)) { return $null }
    $clean = $Address.Trim()
    if ($clean -match '@(.+)$') { return $Matches[1].TrimEnd(']').TrimEnd('>').ToLower() }
    return $null
}

function Test-ExternalAddress {
    param(
        [Parameter(Mandatory = $false)][string]$Address,
        [Parameter(Mandatory = $true)][string[]]$AcceptedDomains
    )
    $domain = Get-TargetDomain -Address $Address
    if (-not $domain) { return $false }
    return ($AcceptedDomains -notcontains $domain)
}

# ---------------------------------------------------------------------------
# Main (read-only)
# ---------------------------------------------------------------------------
try {
    Write-Log "Starting $ScriptName."

    if (-not (Get-Module -ListAvailable -Name 'ExchangeOnlineManagement')) {
        Write-Log 'The Exchange Online PowerShell module (ExchangeOnlineManagement) is not installed. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser' -Level 'ERROR'
        exit 1
    }

    Write-Log 'Connecting to Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop

    $acceptedDomains = @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object { $_.DomainName.ToLower() })
    Write-Log "Accepted domains loaded: $($acceptedDomains.Count)."

    $findings = New-Object System.Collections.ArrayList

    $mailboxes = Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox -ErrorAction Stop
    Write-Log "Auditing $($mailboxes.Count) mailbox(es)."

    foreach ($mailbox in $mailboxes) {
        $upn = $mailbox.UserPrincipalName

        # Mailbox-level forwarding properties.
        if ($mailbox.ForwardingAddress) {
            $target = "$($mailbox.ForwardingAddress)"
            [void]$findings.Add([PSCustomObject]@{
                Mailbox    = $upn
                Source     = 'Mailbox forwarding'
                Setting    = 'ForwardingAddress'
                Target     = $target
                IsExternal = (Test-ExternalAddress -Address $target -AcceptedDomains $acceptedDomains)
                Detail     = "DeliverToMailboxAndForward: $($mailbox.DeliverToMailboxAndForward)"
            })
        }
        if ($mailbox.ForwardingSmtpAddress) {
            $target = "$($mailbox.ForwardingSmtpAddress)" -replace '^smtp:', ''
            [void]$findings.Add([PSCustomObject]@{
                Mailbox    = $upn
                Source     = 'Mailbox forwarding'
                Setting    = 'ForwardingSmtpAddress'
                Target     = $target
                IsExternal = (Test-ExternalAddress -Address $target -AcceptedDomains $acceptedDomains)
                Detail     = "DeliverToMailboxAndForward: $($mailbox.DeliverToMailboxAndForward)"
            })
        }

        # Inbox rules that move mail to another address.
        if (-not $SkipInboxRules) {
            try {
                $rules = Get-InboxRule -Mailbox $upn -ErrorAction Stop
                foreach ($rule in $rules) {
                    $targets = @()
                    if ($rule.ForwardTo)            { $targets += @($rule.ForwardTo) }
                    if ($rule.ForwardAsAttachmentTo) { $targets += @($rule.ForwardAsAttachmentTo) }
                    if ($rule.RedirectTo)           { $targets += @($rule.RedirectTo) }
                    foreach ($target in $targets) {
                        $targetText = "$target"
                        [void]$findings.Add([PSCustomObject]@{
                            Mailbox    = $upn
                            Source     = 'Inbox rule'
                            Setting    = $rule.Name
                            Target     = $targetText
                            IsExternal = (Test-ExternalAddress -Address $targetText -AcceptedDomains $acceptedDomains)
                            Detail     = "Rule enabled: $($rule.Enabled)"
                        })
                    }
                }
            }
            catch {
                Write-Log "Could not read inbox rules for $upn : $($_.Exception.Message)" -Level 'WARNING'
            }
        }
    }

    if ($findings.Count -eq 0) {
        Write-Log 'No forwarding settings or forwarding rules were found.' -Level 'SUCCESS'
    }
    else {
        $findings | Format-Table -AutoSize | Out-String | Write-Output
        $external = @($findings | Where-Object { $_.IsExternal }).Count
        Write-Log "Audit completed: $($findings.Count) finding(s), $external external." -Level 'WARNING'
    }

    if ($ExportCsvPath -and $findings.Count -gt 0) {
        $findings | Export-Csv -Path $ExportCsvPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        Write-Log "Findings exported to $ExportCsvPath"
    }

    $findings | Write-Output
    exit 0
}
catch {
    Write-Log "Audit failed: $($_.Exception.Message)" -Level 'ERROR'
    exit 1
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose 'Disconnect-ExchangeOnline failed silently.' }
}
