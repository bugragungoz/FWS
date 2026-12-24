#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    MATLAB Internet Access Blocker

.DESCRIPTION
    Blocks MATLAB (every installed release) with Windows Firewall rules, hosts file entries and IP
    range rules.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\MatlabBlocker.ps1 -Mode DryRun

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
    Name       = 'MATLAB'
    Title      = 'MATLAB Internet Access Blocker'
    Slug       = 'MatlabBlocker'
    RulePrefix = 'MatlabBlocker'
    RuleGroup  = 'MatlabBlocker'
    AskConsent = $true

    Summary = @(
        'Blocks all MATLAB .exe files, inbound and outbound'
    )

    Paths = @(
        'C:\Program Files\MATLAB\R*',
        'C:\Program Files (x86)\MATLAB',
        'C:\ProgramData\MATLAB',
        "$env:LOCALAPPDATA\MATLAB",
        "$env:APPDATA\MathWorks"
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'MATLAB Blocker Entries'
    Domains = @(
        # License Servers
        'license.mathworks.com',
        'activate.mathworks.com',
        'licensing.mathworks.com',
        'licensing-services.mathworks.com',

        # Update Servers
        'update.mathworks.com',
        'updates.mathworks.com',
        'updatecheck.mathworks.com',

        # Main Domains
        'mathworks.com',
        'www.mathworks.com',

        # Analytics & Telemetry
        'analytics.mathworks.com',
        'metrics.mathworks.com',
        'telemetry.mathworks.com',
        'diagnostic.mathworks.com',
        'diagnostics.mathworks.com',

        # Account & Auth
        'login.mathworks.com',
        'account.mathworks.com',
        'auth.mathworks.com',
        'accounts.mathworks.com',

        # Cloud Services
        'cloud.mathworks.com',
        'matlabdrive.mathworks.com',
        'matlab-drive.mathworks.com',

        # Support & Documentation
        'support.mathworks.com',
        'help.mathworks.com',
        'docs.mathworks.com',

        # Download & Install
        'download.mathworks.com',
        'downloads.mathworks.com',
        'install.mathworks.com',
        'installer.mathworks.com',

        # CDN & Assets
        'cdn.mathworks.com',
        'assets.mathworks.com',
        'static.mathworks.com',

        # API & Services
        'api.mathworks.com',
        'services.mathworks.com',
        'webservices.mathworks.com',

        # Additional Services
        'feedback.mathworks.com',
        'survey.mathworks.com',
        'matlab-online.mathworks.com',
        'matlab.mathworks.com',

        # Regional Servers
        'eu.mathworks.com',
        'asia.mathworks.com',
        'cn.mathworks.com',
        'jp.mathworks.com'
    )

    # These ranges are blocked for the whole computer, not only for this program.
    # Registry entries looked up in December 2026: see "IP ranges" in the README.
    IPRanges = @('144.212.0.0/16', '18.101.0.0/16', '199.115.0.0/16')

    Services = @('*MATLAB*', '*MathWorks*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
