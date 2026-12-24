#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    Proteus Internet Access Blocker

.DESCRIPTION
    Blocks Proteus (Labcenter Electronics) with Windows Firewall rules, hosts file entries and IP
    range rules.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\ProteusBlocker.ps1 -Mode DryRun

.NOTES
    Author:  Bugra
    License: MIT. For legal use only; you are responsible for complying with software licenses and local laws.
#>

[CmdletBinding()]
param(
    [ValidateSet('Block', 'DryRun', 'Unblock', 'Rollback')][string]$Mode,
    [switch]$Force
)

$tool = @{
    Name       = 'Proteus'
    Title      = 'Proteus Internet Access Blocker'
    Slug       = 'ProteusBlocker'
    RulePrefix = 'ProteusBlocker'
    RuleGroup  = 'ProteusBlocker'
    AskConsent = $true

    Summary = @(
        'Blocks all Proteus .exe files, inbound and outbound'
    )

    Paths = @(
        'C:\Program Files\Labcenter Electronics\Proteus*',
        'C:\Program Files (x86)\Labcenter Electronics',
        'C:\ProgramData\Labcenter Electronics',
        "$env:LOCALAPPDATA\Labcenter Electronics",
        "$env:APPDATA\Labcenter Electronics",
        'C:\Proteus\Proteus*',
        'C:\Program Files\Proteus\Proteus*',
        'C:\Program Files (x86)\Proteus\Proteus*'
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'Proteus Blocker Entries'
    Domains = @(
        # Main Domains
        'labcenter.com',
        'www.labcenter.com',
        'labcenter.co.uk',
        'www.labcenter.co.uk',

        # License & Activation
        'license.labcenter.com',
        'licensing.labcenter.com',
        'activate.labcenter.com',
        'activation.labcenter.com',
        'licensing-services.labcenter.com',
        'lic.labcenter.com',

        # Update & Download
        'update.labcenter.com',
        'updates.labcenter.com',
        'download.labcenter.com',
        'downloads.labcenter.com',
        'updatecheck.labcenter.com',
        'autoupdate.labcenter.com',

        # Analytics & Telemetry
        'analytics.labcenter.com',
        'telemetry.labcenter.com',
        'metrics.labcenter.com',
        'stats.labcenter.com',
        'diagnostic.labcenter.com',
        'diagnostics.labcenter.com',

        # Account & Auth
        'login.labcenter.com',
        'account.labcenter.com',
        'accounts.labcenter.com',
        'auth.labcenter.com',
        'authentication.labcenter.com',
        'myaccount.labcenter.com',

        # Support & Documentation
        'support.labcenter.com',
        'help.labcenter.com',
        'docs.labcenter.com',
        'documentation.labcenter.com',

        # API & Services
        'api.labcenter.com',
        'services.labcenter.com',
        'webservices.labcenter.com',
        'webservice.labcenter.com',

        # CDN & Assets
        'cdn.labcenter.com',
        'assets.labcenter.com',
        'static.labcenter.com',
        'media.labcenter.com',

        # Cloud Services
        'cloud.labcenter.com',
        'online.labcenter.com',

        # Additional Services
        'feedback.labcenter.com',
        'survey.labcenter.com',
        'forum.labcenter.com',
        'forums.labcenter.com',

        # Regional Sites
        'eu.labcenter.com',
        'us.labcenter.com',
        'asia.labcenter.com',

        # Alternative domains
        'proteussoftware.com',
        'www.proteussoftware.com'
    )

    # These ranges are blocked for the whole computer, not only for this program.
    # Registry entries looked up in December 2026: see "IP ranges" in the README.
    IPRanges = @('195.8.215.0/24', '213.249.225.0/24', '82.132.0.0/16')

    Services = @('*Proteus*', '*Labcenter*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
