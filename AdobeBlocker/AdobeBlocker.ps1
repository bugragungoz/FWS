#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    Adobe Internet Access Blocker

.DESCRIPTION
    Blocks Adobe applications with Windows Firewall rules, hosts file entries and IP range rules.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\AdobeBlocker.ps1 -Mode DryRun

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
    Name       = 'Adobe'
    Title      = 'Adobe Internet Access Blocker'
    Slug       = 'AdobeBlocker'
    RulePrefix = 'AdobeBlocker'
    RuleGroup  = 'AdobeBlocker'
    AskConsent = $true

    Summary = @(
        'Blocks all Adobe .exe files, inbound and outbound'
    )

    Paths = @(
        'C:\Program Files\Adobe',
        'C:\Program Files (x86)\Adobe',
        'C:\Program Files\Common Files\Adobe',
        'C:\Program Files (x86)\Common Files\Adobe',
        'C:\ProgramData\Adobe',
        "$env:LOCALAPPDATA\Adobe",
        "$env:APPDATA\Adobe"
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'Adobe Blocker Entries'
    Domains = @(
        'activate.adobe.com',
        'practivate.adobe.com',
        'lm.licenses.adobe.com',
        'na1r.services.adobe.com',
        'na2m-pr.licenses.adobe.com',
        'hlrcv.stage.adobe.com',
        'lmlicenses.wip4.adobe.com',
        'lm.licenses.adobe.com',
        'activate.wip3.adobe.com',
        '3dns-3.adobe.com',
        '3dns-2.adobe.com',
        'adobe-dns.adobe.com',
        'adobe-dns-2.adobe.com',
        'adobe-dns-3.adobe.com',
        'ereg.wip3.adobe.com',
        'activate-sea.adobe.com',
        'wip3.adobe.com',
        'activate-sjc0.adobe.com',
        'wwis-dubc1-vip60.adobe.com',
        'activate.adobe.com',
        'prod.adobegenuine.com',
        'genuine.adobe.com',
        'adobeereg.com',
        'cc-api-data.adobe.io',
        'assets.adobe.com',
        'cc-cdn.adobe.com',
        'assets.adobedtm.com',
        'adobeid-na1.services.adobe.com',
        'auth.services.adobe.com',
        'ims-na1.adobelogin.com'
    )

    # These ranges are blocked for the whole computer, not only for this program.
    # Registry entries looked up in December 2026: see "IP ranges" in the README.
    IPRanges = @('130.248.0.0/16', '192.150.0.0/16', '193.104.215.0/24')

    Services = @('*Adobe*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
