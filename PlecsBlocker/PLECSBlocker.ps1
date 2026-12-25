#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    PLECS Internet Access Blocker (full block)

.DESCRIPTION
    Blocks Plexim PLECS completely with Windows Firewall rules. There is no exception for a license
    server, so it suits a local license file only.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\PLECSBlocker.ps1 -Mode DryRun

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
    Name       = 'PLECS'
    Title      = 'PLECS Internet Access Blocker (full block)'
    Slug       = 'PLECSBlocker'
    RulePrefix = 'App Internet Blocker - PLECS'
    RuleGroup  = 'PLECS Internet Blocker'

    Summary = @(
        'Blocks all PLECS .exe files, inbound and outbound, without exceptions',
        'For use with a local license file, not with a network license'
    )

    Paths = @(
        'C:\Program Files\Plexim',
        'C:\Program Files (x86)\Plexim',
        "$env:LOCALAPPDATA\Plexim",
        'C:\ProgramData\Plexim'
    )

    # Every directory below KeywordRoots with one of these words in its name is scanned too.
    Keywords = @('Plexim', 'PLECS')
    KeywordRoots = @('C:\Program Files', 'C:\Program Files (x86)', 'C:\ProgramData', $env:LOCALAPPDATA, $env:APPDATA)
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
