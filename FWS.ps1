#Requires -Version 5.1
#Requires -RunAsAdministrator

<#
.SYNOPSIS
    FWS launcher: every tool of this folder in one menu

.DESCRIPTION
    Shows how many firewall rules each tool has on this computer and starts the one you choose.

.PARAMETER List
    Prints the tools with their rule counts and exits.

.NOTES
    Author:  Bugra
    License: MIT. For legal use only; you are responsible for complying with software licenses and local laws.
#>

[CmdletBinding()]
param([switch]$List)

$tools = @(
    @{ Name = 'Adobe'; Script = 'AdobeBlocker\AdobeBlocker.ps1'; Prefix = 'AdobeBlocker' }
    @{ Name = 'Altium Designer (selective)'; Script = 'AltiumBlocker\AltiumDesignerBlocker.ps1'; Prefix = 'AltiumBlocker' }
    @{ Name = 'ANSYS'; Script = 'AnsysBlocker\ANSYSBlocker.ps1'; Prefix = 'App Internet Blocker - ANSYS' }
    @{ Name = 'Cadence, OrCAD, PSpice'; Script = 'CadenceBlocker\CadenceBlocker.ps1'; Prefix = 'App Internet Blocker - Cadence' }
    @{ Name = 'MATLAB'; Script = 'MatlabBlocker\MatlabBlocker.ps1'; Prefix = 'MatlabBlocker' }
    @{ Name = 'NI MultiSim'; Script = 'MultiSimBlocker\MultiSimBlocker.ps1'; Prefix = 'MultiSimBlocker' }
    @{ Name = 'PLECS'; Script = 'PlecsBlocker\PLECSBlocker.ps1'; Prefix = 'App Internet Blocker - PLECS' }
    @{ Name = 'Proteus'; Script = 'ProteusBlocker\ProteusBlocker.ps1'; Prefix = 'ProteusBlocker' }
    @{ Name = 'PSIM (blocks at once, no menu)'; Script = 'PsimBlocker\PSIMBlocker.ps1'; Prefix = 'Altair_PSIM_Privacy_Block' }
    @{ Name = 'SketchUp'; Script = 'SketchUpBlocker\SketchUpBlocker.ps1'; Prefix = 'SketchUpBlocker' }
    @{ Name = 'Any other program'; Script = 'AppInternetBlocker\AppIntBlockerEnhanced.ps1'; Prefix = 'AppBlocker Rule -' }
)

while ($true) {
    # Read once per screen: asking the firewall for each tool would be slow.
    $names = @(Get-NetFirewallRule | ForEach-Object { $_.DisplayName } | Where-Object { $_ })

    Write-Host ''
    Write-Host '  FWS - firewall scripts' -ForegroundColor Cyan
    Write-Host ''
    for ($i = 0; $i -lt $tools.Count; $i++) {
        $prefix = $tools[$i].Prefix
        $count = @($names | Where-Object { $_.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) }).Count
        $state = if ($count -gt 0) { "$count rules" } else { '-' }
        $color = if ($count -gt 0) { 'Green' } else { 'Gray' }
        Write-Host ('  [{0,2}] {1,-32} {2}' -f ($i + 1), $tools[$i].Name, $state) -ForegroundColor $color
    }
    if ($List) { exit 0 }

    Write-Host '  [ 0] Exit' -ForegroundColor Gray
    Write-Host ''
    $answer = "$(Read-Host "  Select a tool [0-$($tools.Count)]")".Trim()
    if ($answer -eq '0' -or $answer -eq '') { exit 0 }

    $number = 0
    if (-not [int]::TryParse($answer, [ref]$number) -or $number -lt 1 -or $number -gt $tools.Count) {
        Write-Host '  [ERROR] Invalid selection' -ForegroundColor Red
        continue
    }
    & (Join-Path $PSScriptRoot $tools[$number - 1].Script)
    Read-Host '  Press Enter to return to the list' | Out-Null
}
