#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    Altium Designer Internet Access Blocker (selective)

.DESCRIPTION
    Blocks Altium Designer selectively: Component Search, Manufacturer Part Search, the online libraries
    and the login keep working.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\AltiumDesignerBlocker.ps1 -Mode DryRun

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
    Name       = 'Altium Designer'
    Title      = 'Altium Designer Internet Access Blocker (selective)'
    Slug       = 'AltiumBlocker'
    RulePrefix = 'AltiumBlocker'
    RuleGroup  = 'AltiumBlocker'
    AskConsent = $true

    Summary = @(
        'Blocks Altium .exe files, inbound and outbound, except the ones on the allow list',
        'Component Search, part search, libraries and login are preserved'
    )

    Paths = @(
        'C:\Program Files\Altium\AD*',
        'C:\Program Files (x86)\Altium\AD*',
        'C:\ProgramData\Altium',
        "$env:LOCALAPPDATA\Altium",
        "$env:APPDATA\Altium"
    )

    # A file with one of these texts in its name is never blocked.
    AllowedNames = @(
        # Component Search & Part Search
        'ComponentSearch', 'Octopart', 'PartQuest', 'AltiumLive', 'Portal',
        'Component', 'Library', 'LibraryLoader', 'VaultQuery', 'Manufacturer',
        'PartSearch', 'MPSe', 'Supplier', 'PartChoose', 'ActiveBOM', 'Search',
        'Query', 'Nexus', 'Cloud', 'Concord', 'DataManager', 'ContentStore',
        'Provider', 'PCBLibrary', 'SchLibrary', 'IntLibrary',

        # Authentication & Login
        'Login', 'Auth', 'Authentication', 'Session', 'Identity', 'Token',
        'OAuth', 'SSO', 'Account', 'User',

        # Main executables (MUST work)
        'X2.exe', 'DXP.exe', 'Altium Designer.exe', 'Altium.exe',
        'Designer.exe', 'PCB.exe', 'Schematic.exe',

        # Online databases
        'Database', 'DB', 'WebService', 'API', 'REST', 'HTTP'
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'Altium Designer Blocker Entries (Selective)'
    Domains = @(
        # License & Activation (BLOCK)
        'license.altium.com',
        'licensing.altium.com',
        'activate.altium.com',
        'activation.altium.com',

        # Telemetry & Analytics (BLOCK)
        'telemetry.altium.com',
        'analytics.altium.com',
        'tracking.altium.com',
        'metrics.altium.com',

        # Update Servers (BLOCK)
        'update.altium.com',
        'updates.altium.com',
        'autoupdate.altium.com'
    )

    Services = @('*Altium*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
