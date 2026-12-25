#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    PSIM Internet Access Blocker

.DESCRIPTION
    Blocks Altair PSIM with Windows Firewall rules. Each run replaces the rules of the last one, so
    running it again after an update is enough.

    Without parameters it blocks at once, without a menu.

.PARAMETER Mode
    Block, DryRun, Unblock or Rollback: the default is Block.

.PARAMETER Force
    Asks nothing: keeps existing rules and leaves services alone. Use it for scheduled or scripted runs.

.EXAMPLE
    .\PSIMBlocker.ps1 -Mode DryRun

.NOTES
    Author:  Bugra
    License: MIT. For legal use only; you are responsible for complying with software licenses and local laws.
#>

[CmdletBinding()]
param(
    [ValidateSet('Block', 'DryRun', 'Unblock', 'Rollback')][string]$Mode,
    [switch]$Force
)

# This tool has always run without a menu.
if (-not $Mode) { $Mode = 'Block' }

# The main program gets the short rule name, every other one the hash of its path.
$installPath = 'C:\Altair\Altair_PSIM_2025'
$primary = @("$installPath\bin\psim.exe", "$installPath\PSIM.exe") | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if (-not $primary -and (Test-Path -LiteralPath $installPath)) {
    $primary = Get-ChildItem -LiteralPath $installPath -Filter 'psim.exe' -Recurse -File -ErrorAction SilentlyContinue |
        Select-Object -First 1 -ExpandProperty FullName
}

$tool = @{
    Name       = 'PSIM'
    Title      = 'PSIM Internet Access Blocker'
    Slug       = 'PSIMBlocker'
    RulePrefix = 'Altair_PSIM_Privacy_Block'
    RuleGroup  = 'Altair PSIM Privacy Block'

    Summary = @(
        'Blocks all Altair and PSIM .exe files, inbound and outbound',
        'Replaces the rules of the last run'
    )

    Paths = @(
        'C:\Altair',
        'C:\Program Files\Altair',
        'C:\Program Files\Altair Engineering',
        'C:\Program Files (x86)\Altair',
        'C:\Program Files (x86)\Altair Engineering',
        'C:\ProgramData\Altair',
        "$env:LOCALAPPDATA\Altair",
        "$env:APPDATA\Altair",
        'D:\Altair',
        'D:\Program Files\Altair',
        'D:\Program Files (x86)\Altair'
    )

    # Every directory below KeywordRoots with one of these words in its name is scanned too.
    Keywords = @('altair', 'psim')
    KeywordRoots = @('C:\Program Files', 'C:\Program Files (x86)', 'C:\ProgramData', $env:LOCALAPPDATA, $env:APPDATA, 'D:\Program Files', 'D:\Program Files (x86)', 'D:\ProgramData')

    ReplaceRules = $true
    RuleName = {
        param($File, $Direction)
        $name = 'Altair_PSIM_Privacy_Block_' + $(if ($Direction -eq 'Inbound') { 'In' } else { 'Out' })
        if ($File.FullName -eq $primary) { $name } else { "${name}_$(Get-FwsShortHash -Text $File.FullName)" }
    }
}

$core = Join-Path $PSScriptRoot '..\_shared\FwsCore.psm1'
if (-not (Test-Path -LiteralPath $core)) {
    Write-Host '  [ERROR] _shared\FwsCore.psm1 not found. Download the whole FWS folder, not only this script.' -ForegroundColor Red
    exit 1
}
Import-Module $core -Force
exit (Start-FwsTool -Tool $tool -ScriptRoot $PSScriptRoot -Mode "$Mode" -Force:$Force)
