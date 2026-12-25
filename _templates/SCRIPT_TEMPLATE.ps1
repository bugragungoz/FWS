#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    <Program> Internet Access Blocker

.DESCRIPTION
    <What is blocked and what stays reachable.>

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\<Tool>Blocker.ps1 -Mode DryRun

.NOTES
    Author:  Bugra
    License: MIT. For legal use only; you are responsible for complying with software licenses and local laws.
#>

[CmdletBinding()]
param(
    [ValidateSet('Block', 'DryRun', 'Unblock', 'Rollback')][string]$Mode,
    [switch]$Force
)

# Copy this file to <Tool>Blocker/<Tool>Blocker.ps1, fill in the settings, and add the tool to FWS.ps1 and
# README.md. Leave out every setting marked "optional" that the tool does not need.
$tool = @{
    Name       = '<Program>'
    Title      = '<Program> Internet Access Blocker'
    # Names the log and backup folders.
    Slug       = '<Tool>Blocker'
    # Unblock removes every rule whose name starts with this. Never change it once the tool is in use.
    RulePrefix = '<Tool>Blocker'
    RuleGroup  = '<Tool>Blocker'
    # Optional: asks for 'I ACCEPT' before each mode.
    AskConsent = $true

    # Shown in the menu, before blocking and in the help.
    Summary = @(
        'Blocks all <Program> .exe files, inbound and outbound'
    )

    # Scanned with everything below them. The last part may hold a wildcard.
    Paths = @(
        'C:\Program Files\<Vendor>\<Program>*',
        "$env:LOCALAPPDATA\<Vendor>"
    )

    # Optional: every directory below KeywordRoots with one of these words in its name is scanned too.
    Keywords = @('<Program>')
    KeywordRoots = @('C:\Program Files', 'C:\Program Files (x86)', 'C:\ProgramData', $env:LOCALAPPDATA, $env:APPDATA)

    # Optional: a file with one of these texts in its name is never blocked.
    AllowedNames = @()

    # Optional: the default is both directions and every address.
    Directions = @('Outbound', 'Inbound')
    RemoteAddress = @('0.0.0.0-127.0.0.0', '127.0.0.2-255.255.255.255')

    # Optional: hosts file entries. The label is the comment line above them, by which Unblock finds them.
    HostsLabel = '<Program> Blocker Entries'
    Domains = @('telemetry.example.com')

    # Optional: blocked for the whole computer. Look up the owner of a range before adding it.
    IPRanges = @('192.0.2.0/24')

    # Optional: services to list, and whether to offer stopping them.
    Services = @('*<Program>*')
    ManageServices = $true
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
