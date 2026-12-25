#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    SketchUp Internet Access Blocker (full block)

.DESCRIPTION
    Blocks SketchUp completely with Windows Firewall rules and hosts file entries, without exceptions.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\SketchUpBlocker.ps1 -Mode DryRun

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
    Name       = 'SketchUp'
    Title      = 'SketchUp Internet Access Blocker (full block)'
    Slug       = 'SketchUpBlocker'
    RulePrefix = 'SketchUpBlocker'
    RuleGroup  = 'SketchUpBlocker'
    AskConsent = $true

    Summary = @(
        'Blocks all SketchUp .exe files, inbound and outbound, without exceptions',
        'Extension Warehouse, 3D Warehouse and Trimble Connect stop working'
    )

    Paths = @(
        'C:\Program Files\SketchUp\*',
        'C:\Program Files (x86)\SketchUp\*',
        'C:\ProgramData\SketchUp',
        "$env:LOCALAPPDATA\SketchUp",
        "$env:APPDATA\SketchUp"
    )

    # The comment line above the entries. Unblock finds them by it: do not change it.
    HostsLabel = 'SketchUp 2025 Blocker - FULL BLOCK MODE'
    Domains = @(
        # Main SketchUp Domains
        'sketchup.com',
        'www.sketchup.com',
        'app.sketchup.com',
        'my.sketchup.com',

        # License & Activation
        'license.sketchup.com',
        'licensing.sketchup.com',
        'activate.sketchup.com',
        'activation.sketchup.com',
        'auth.sketchup.com',
        'identity.sketchup.com',
        'services.sketchup.com',

        # Extension Warehouse & 3D Warehouse (BLOCKED)
        'extensions.sketchup.com',
        'extensionwarehouse.sketchup.com',
        '3dwarehouse.sketchup.com',
        'warehouse.sketchup.com',

        # Telemetry & Analytics
        'telemetry.sketchup.com',
        'analytics.sketchup.com',
        'tracking.sketchup.com',
        'metrics.sketchup.com',
        'stats.sketchup.com',
        'crashreport.sketchup.com',
        'feedback.sketchup.com',

        # Update Servers
        'update.sketchup.com',
        'updates.sketchup.com',
        'autoupdate.sketchup.com',
        'download.sketchup.com',
        'downloads.sketchup.com',

        # API & Services
        'api.sketchup.com',
        'connect-api.sketchup.com',
        'assets.sketchup.com',
        'content.sketchup.com',

        # Trimble Domains
        'trimble.com',
        'www.trimble.com',
        'license.trimble.com',
        'licensing.trimble.com',
        'identity.trimble.com',
        'id.trimble.com',
        'connect.trimble.com',
        'cloud.trimble.com',
        'api.trimble.com',
        'telemetry.trimble.com',
        'analytics.trimble.com',

        # Trimble Connect
        'trimbleconnect.com',
        'app.connect.trimble.com',
        'sync.trimbleconnect.com',

        # CDN & Assets
        'cdn.sketchup.com',
        'static.sketchup.com',
        'assets-prod.sketchup.com',

        # Legacy & Alternative Domains
        'su-cdn.azureedge.net',
        'sketchup.azureedge.net',
        'sketchuphelp.com',
        'help.sketchup.com',
        'forums.sketchup.com',
        'community.sketchup.com'
    )

    Services = @('*SketchUp*', '*Trimble*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
