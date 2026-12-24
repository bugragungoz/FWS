#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    ANSYS Internet Access Blocker

.DESCRIPTION
    Blocks ANSYS (written for Electronics Suite 2024 R1) with Windows Firewall rules for every address
    except 127.0.0.1, so the local license server (1055@localhost) stays reachable.

    Run without parameters for the menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: runs this mode without showing the menu.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\ANSYSBlocker.ps1 -Mode DryRun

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
    Name       = 'ANSYS'
    Title      = 'ANSYS Internet Access Blocker'
    Slug       = 'ANSYSBlocker'
    RulePrefix = 'App Internet Blocker - ANSYS'
    RuleGroup  = 'ANSYS Internet Blocker'

    Summary = @(
        'Blocks all ANSYS .exe files, inbound and outbound',
        '127.0.0.1 stays open for the local license server (1055@localhost)'
    )

    Paths = @(
        'C:\Program Files\AnsysEM',
        'C:\Program Files\ANSYS Inc',
        'C:\Program Files (x86)\AnsysEM',
        'C:\Program Files (x86)\ANSYS Inc',
        'C:\AnsysEM',
        'C:\ANSYS Inc',
        'C:\ProgramData\Ansys',
        'C:\ProgramData\ANSYS Inc',
        "$env:LOCALAPPDATA\Ansys",
        "$env:LOCALAPPDATA\ANSYS Inc",
        "$env:APPDATA\Ansys",
        "$env:APPDATA\ANSYS Inc",
        'D:\Program Files\AnsysEM',
        'D:\Program Files\ANSYS Inc',
        'D:\AnsysEM'
    )

    # Every directory below KeywordRoots with one of these words in its name is scanned too.
    Keywords = @('ANSYS', 'AnsysEM', 'HFSS', 'Maxwell', 'Q3D')
    KeywordRoots = @('C:\Program Files', 'C:\Program Files (x86)', 'C:\ProgramData', $env:LOCALAPPDATA, $env:APPDATA)

    # Everything except 127.0.0.1, where the local license server answers.
    RemoteAddress = @('0.0.0.0-127.0.0.0', '127.0.0.2-255.255.255.255')
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
