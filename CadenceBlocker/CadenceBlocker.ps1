#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    Cadence Internet Access Blocker

.DESCRIPTION
    Blocks Cadence SPB 24.1 (OrCAD, PSpice) with outbound Windows Firewall rules for every address
    except 127.0.0.1, so the local license server (port 5280) stays reachable.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\CadenceBlocker.ps1 -Mode DryRun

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
    Name       = 'Cadence'
    Title      = 'Cadence Internet Access Blocker'
    Slug       = 'CadenceBlocker'
    RulePrefix = 'App Internet Blocker - Cadence'
    RuleGroup  = 'Cadence Internet Blocker'

    Summary = @(
        'Blocks all Cadence, OrCAD and PSpice .exe files, outbound only',
        '127.0.0.1 stays open for the local license server (port 5280)'
    )

    Paths = @(
        'C:\Cadence\SPB_24.1',
        "$env:USERPROFILE\cdssetup"
    )

    # Every directory below KeywordRoots with one of these words in its name is scanned too.
    Keywords = @('Cadence', 'OrCAD', 'PSpice')
    KeywordRoots = @('C:\Program Files', 'C:\Program Files (x86)', 'C:\ProgramData', $env:LOCALAPPDATA, $env:APPDATA)

    # Everything except 127.0.0.1, where the local license server answers.
    RemoteAddress = @('0.0.0.0-127.0.0.0', '127.0.0.2-255.255.255.255')

    Directions = @('Outbound')
    RuleName = { param($File) "App Internet Blocker - Cadence - $($File.BaseName)" }
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
