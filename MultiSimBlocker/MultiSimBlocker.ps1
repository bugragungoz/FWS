#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    MultiSim Internet Access Blocker

.DESCRIPTION
    Blocks NI MultiSim and the Circuit Design Suite with Windows Firewall rules, hosts file entries and
    IP range rules.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\MultiSimBlocker.ps1 -Mode DryRun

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
    Name       = 'MultiSim'
    Title      = 'MultiSim Internet Access Blocker'
    Slug       = 'MultiSimBlocker'
    RulePrefix = 'MultiSimBlocker'
    RuleGroup  = 'MultiSimBlocker'

    Summary = @(
        'Blocks all National Instruments .exe files, inbound and outbound'
    )

    Paths = @(
        'C:\Program Files (x86)\National Instruments',
        'C:\Program Files\National Instruments',
        'C:\ProgramData\National Instruments',
        "$env:LOCALAPPDATA\National Instruments",
        "$env:APPDATA\National Instruments",
        'C:\National Instruments',
        'C:\Multisim'
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'MultiSim Blocker Entries'
    Domains = @(
        'ni.com',
        'www.ni.com',
        'nationalinstruments.com',
        'www.nationalinstruments.com',

        'license.ni.com',
        'licensing.ni.com',
        'activate.ni.com',
        'activation.ni.com',
        'licensekey.ni.com',

        'update.ni.com',
        'updates.ni.com',
        'download.ni.com',
        'downloads.ni.com',
        'software.ni.com',

        'analytics.ni.com',
        'telemetry.ni.com',
        'metrics.ni.com',
        'stats.ni.com',

        'login.ni.com',
        'account.ni.com',
        'my.ni.com',

        'api.ni.com',
        'services.ni.com',

        'support.ni.com',
        'knowledge.ni.com',

        'cloud.ni.com',
        'online.ni.com',

        'forums.ni.com',
        'digital.ni.com'
    )

    # These ranges are blocked for the whole computer, not only for this program.
    # Registry entries looked up in December 2026: see "IP ranges" in the README.
    IPRanges = @('129.170.0.0/16', '129.171.0.0/16')

    Services = @('*National Instruments*', 'NI *', '*Multisim*')
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
