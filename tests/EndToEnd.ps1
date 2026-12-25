<#
    Runs every tool script the way a user does, against the real firewall and hosts file of a throwaway
    Windows machine. It writes to C:\Program Files and to the hosts file, so it only starts in CI.

    -Baseline: folder with an older version of the repository. Its scripts run first with typed answers,
    and the new ones have to create the same rules and hosts entries.
    -Only: the start of the folder names to test, and Menus. CI uses it to run the parts side by side.
#>
param([string]$Shell = 'powershell', [string]$Baseline, [string[]]$Only)

$ErrorActionPreference = 'Stop'
if (-not $env:CI) { throw 'This script changes the system and only runs in CI.' }

$root = Split-Path $PSScriptRoot -Parent
$hostsPath = "$env:SystemRoot\System32\drivers\etc\hosts"
$full = @('1', 'I ACCEPT', 'yes')
$light = @('1', 'n')
$tools = @(
    @{ Script = 'AdobeBlocker\AdobeBlocker.ps1'; Prefix = 'AdobeBlocker'; Answers = $full; Domain = 'cc-cdn.adobe.com'; Dirs = 'C:\Program Files\Adobe\App 1', 'C:\Program Files (x86)\Common Files\Adobe\App 2' }
    @{ Script = 'AltiumBlocker\AltiumDesignerBlocker.ps1'; Prefix = 'AltiumBlocker'; Answers = $full; Domain = 'telemetry.altium.com'; Dirs = 'C:\Program Files\Altium\AD24', 'C:\ProgramData\Altium\Tools'; Allowed = 'X2.exe' }
    @{ Script = 'AnsysBlocker\ANSYSBlocker.ps1'; Prefix = 'App Internet Blocker - ANSYS'; Answers = $light; Dirs = 'C:\Program Files\AnsysEM\v241', 'C:\ProgramData\Vendor\Maxwell'; Address = $true }
    @{ Script = 'CadenceBlocker\CadenceBlocker.ps1'; Prefix = 'App Internet Blocker - Cadence'; Answers = $light; Dirs = 'C:\Cadence\SPB_24.1\tools\bin', 'C:\Program Files\OrCAD Tools'; Address = $true; Directions = @('Outbound') }
    @{ Script = 'MatlabBlocker\MatlabBlocker.ps1'; Prefix = 'MatlabBlocker'; Answers = $full; Domain = 'telemetry.mathworks.com'; Dirs = 'C:\Program Files\MATLAB\R2024a\bin', 'C:\Program Files\MATLAB\R2024a\bin\win64' }
    @{ Script = 'MultiSimBlocker\MultiSimBlocker.ps1'; Prefix = 'MultiSimBlocker'; Answers = $light; Domain = 'telemetry.ni.com'; Dirs = 'C:\Program Files (x86)\National Instruments\Circuit Design Suite 14.3', 'C:\Multisim' }
    @{ Script = 'PlecsBlocker\PLECSBlocker.ps1'; Prefix = 'App Internet Blocker - PLECS'; Answers = $light; Dirs = 'C:\Program Files\Plexim\PLECS 4.8', "$env:LOCALAPPDATA\Vendor\PLECS" }
    @{ Script = 'ProteusBlocker\ProteusBlocker.ps1'; Prefix = 'ProteusBlocker'; Answers = $full; Domain = 'telemetry.labcenter.com'; Dirs = 'C:\Program Files (x86)\Labcenter Electronics\Proteus 8 Professional\BIN', 'C:\Proteus\Proteus 9' }
    @{ Script = 'PsimBlocker\PSIMBlocker.ps1'; Prefix = 'Altair_PSIM_Privacy_Block'; Answers = @(); Dirs = 'C:\Altair\Altair_PSIM_2025\bin', 'C:\ProgramData\Vendor\psim tools'; Main = 'psim.exe' }
    @{ Script = 'SketchUpBlocker\SketchUpBlocker.ps1'; Prefix = 'SketchUpBlocker'; Answers = $full; Domain = 'telemetry.sketchup.com'; Dirs = 'C:\Program Files\SketchUp\SketchUp 2025', "$env:APPDATA\SketchUp\Helper" }
)

function Assert([bool]$Condition, [string]$Text) {
    if ($Condition) { Write-Host "    ok  $Text"; return }
    Write-Host "    FAILED  $Text" -ForegroundColor Red
    $script:Failed++
}

function Invoke-Script([string]$Path, [string[]]$Arguments = @(), [string[]]$Answers = @()) {
    # Continue: Windows PowerShell turns lines on stderr into errors otherwise.
    $ErrorActionPreference = 'Continue'
    $script:Output = $Answers | & $Shell -NoProfile -ExecutionPolicy Bypass -File $Path @Arguments 2>&1 | Out-String
    $script:ExitCode = $LASTEXITCODE
}

function Get-State([string]$Prefix) {
    $programs = @{}; $addresses = @{}
    Get-NetFirewallApplicationFilter | ForEach-Object { $programs[$_.InstanceID] = $_.Program }
    Get-NetFirewallAddressFilter | ForEach-Object { $addresses[$_.InstanceID] = $_.RemoteAddress -join ',' }
    Get-NetFirewallRule | Where-Object { $_.DisplayName -like "$Prefix*" } | ForEach-Object {
        "$($_.DisplayName)|$($_.Direction)|$($_.Action)|$($_.Enabled)|$($_.Profile)|$($_.Group)|$($programs[$_.Name])|$($addresses[$_.Name])"
    } | Sort-Object
}
function Get-HostsEntry { Get-Content $hostsPath | Where-Object { $_ -match '^0\.0\.0\.0 ' } | Sort-Object -Unique }
function Clear-State([string]$Prefix) {
    Get-NetFirewallRule | Where-Object { $_.DisplayName -like "$Prefix*" } | Remove-NetFirewallRule
    [System.IO.File]::WriteAllBytes($hostsPath, $hostsBytes)
}
$hostsBytes = [System.IO.File]::ReadAllBytes($hostsPath)
$script:Failed = 0

if ($Only) {
    $tools = @($tools | Where-Object { $folder = $_.Script; @($Only | Where-Object { $folder -like "$_*" }).Count -gt 0 })
    if ($tools.Count -ne @($Only -ne 'Menus').Count) { throw "Unknown tool in -Only $Only" }
}

foreach ($tool in $tools) {
    Write-Host "`n$($tool.Script)"
    $files = @(foreach ($dir in $tool.Dirs) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            # The same name in both folders on purpose.
            foreach ($name in @('same.exe', "$((Split-Path $dir -Leaf) -replace '\W').exe", $tool.Main, $tool.Allowed) | Where-Object { $_ }) {
                $file = Join-Path $dir $name
                Set-Content -LiteralPath $file -Value 'x'
                if ($name -ne $tool.Allowed) { $file }
            }
        })
    $directions = if ($tool.Directions) { $tool.Directions } else { @('Inbound', 'Outbound') }
    $path = Join-Path $root $tool.Script

    if ($Baseline) {
        Invoke-Script -Path (Join-Path $Baseline $tool.Script) -Answers $tool.Answers
        $old = @(Get-State $tool.Prefix)
        $oldHosts = @(Get-HostsEntry)
        if ($old.Count -eq 0) { Write-Host $script:Output }
        Assert ($old.Count -gt 0) "old version: $($old.Count) rules, $($oldHosts.Count) hosts entries"
        Clear-State $tool.Prefix
    }

    Invoke-Script -Path $path -Arguments '-Mode', 'DryRun', '-Force'
    Assert ($script:ExitCode -eq 0 -and @(Get-State $tool.Prefix).Count -eq 0) 'dry run changes nothing'

    Invoke-Script -Path $path -Arguments '-Mode', 'Block', '-Force'
    if ($script:ExitCode -ne 0) { Write-Host $script:Output }
    Assert ($script:ExitCode -eq 0) 'block'
    $state = @(Get-State $tool.Prefix)
    $missing = @(foreach ($file in $files) { foreach ($d in $directions) { if (-not ($state | Where-Object { $_.Contains("|$d|Block|True|Any|") -and $_.Contains("|$file|") })) { "$d $file" } } })
    Assert ($missing.Count -eq 0) "every program is blocked $($missing -join '; ')"
    if ($tool.Allowed) { Assert (-not ($state -match [regex]::Escape($tool.Allowed))) "$($tool.Allowed) stays open" }
    if ($tool.Address) { Assert (@($state | Where-Object { $_ -notmatch '0\.0\.0\.0-127\.0\.0\.0,127\.0\.0\.2-255\.255\.255\.255$' }).Count -eq 0) '127.0.0.1 stays open' }
    if ($tool.Domain) { Assert (@(Get-HostsEntry) -contains "0.0.0.0 $($tool.Domain)") 'domains are in the hosts file' }

    if ($Baseline) {
        # Which of the two same.exe gets the plain rule name depends on the scan order, so their names are left out.
        $oldRules = @($old -replace '^[^|]*(?=\|.*\\same\.exe\|)')
        $newRules = @($state -replace '^[^|]*(?=\|.*\\same\.exe\|)')
        # The IP ranges are left out too: version 2 dropped those that do not belong to the vendor.
        $lost = @($oldRules | Where-Object { $_ -notin $newRules -and $_ -notmatch ' - IP Block - ' })
        $added = @($newRules | Where-Object { $_ -notin $oldRules -and $_ -notmatch ' - IP Block - ' })
        $lost | ForEach-Object { Write-Host "    only old: $_" }
        $added | ForEach-Object { Write-Host "    only new: $_" }
        Assert ($lost.Count -eq 0) 'all program rules of the old version are there, unchanged'
        Assert (@($added | Where-Object { $_ -notmatch '\\same\.exe\|' }).Count -eq 0) "the $($added.Count) additional rules are programs the old version skipped"
        Assert (-not (Compare-Object @($oldHosts + 'x') @(@(Get-HostsEntry) + 'x'))) 'the hosts entries are the same'
    }

    Start-Sleep -Seconds 1
    $extra = Join-Path $tool.Dirs[0] 'later.exe'
    Set-Content -LiteralPath $extra -Value 'x'
    Invoke-Script -Path $path -Arguments '-Mode', 'Block', '-Force'
    Assert ((@(Get-State $tool.Prefix) -match 'later\.exe').Count -eq $directions.Count) 'a second run adds the new program'
    Invoke-Script -Path $path -Arguments '-Mode', 'Rollback', '-Force'
    Assert ($script:ExitCode -eq 0 -and -not (Compare-Object $state @(Get-State $tool.Prefix))) 'rollback returns to the first run'

    Invoke-Script -Path $path -Arguments '-Mode', 'Unblock', '-Force'
    Assert ($script:ExitCode -eq 0 -and @(Get-State $tool.Prefix).Count -eq 0) 'unblock removes every rule'
    Assert ([Convert]::ToBase64String([System.IO.File]::ReadAllBytes($hostsPath)) -eq [Convert]::ToBase64String($hostsBytes)) 'the hosts file is byte for byte the original'
}

if (-not $Only -or 'Menus' -in $Only) {
    Write-Host "`nMenus"
    $adobe = Join-Path $root 'AdobeBlocker\AdobeBlocker.ps1'
    Invoke-Script -Path $adobe -Answers '6', '', '1', 'no'
    Assert (@(Get-State 'AdobeBlocker').Count -eq 0 -and $script:Output -match 'cancelled') 'without I ACCEPT nothing happens'
    Invoke-Script -Path $adobe -Answers '1', 'I ACCEPT', 'yes', '3'
    $count = @(Get-State 'AdobeBlocker').Count
    Assert ($count -gt 0) 'block from the menu'
    Invoke-Script -Path $adobe -Answers '1', 'I ACCEPT', 'yes', '2', '3'
    Assert (@(Get-State 'AdobeBlocker').Count -eq $count) 'start fresh from the menu'

    $app = 'C:\Fws Test [app]'
    New-Item -ItemType Directory -Path "$app\a", "$app\b" -Force | Out-Null
    'a\tool.exe', 'b\tool.exe', 'b\skip me.exe' | ForEach-Object { Set-Content -LiteralPath (Join-Path $app $_) -Value 'x' }
    $general = Join-Path $root 'AppInternetBlocker\AppIntBlockerEnhanced.ps1'
    Invoke-Script -Path $general -Answers 'n', '1', 'My App', "`"$app`"", '', 'y', 'skip', '', '', '4', ''
    $state = @(Get-State 'AppBlocker Rule -')
    if ($state.Count -ne 4) { Write-Host $script:Output }
    Assert ($state.Count -eq 4) 'any program: two files with the same name, four rules'
    Invoke-Script -Path (Join-Path $root 'FWS.ps1') -Arguments '-List'
    Assert ($script:Output -match "Adobe\s+$count rules" -and $script:Output -match 'Any other program\s+4 rules') 'the launcher counts the rules'
    Invoke-Script -Path $general -Answers 'n', '2', 'S', 'x', '', '2', 'S', '1', '', '4', ''
    Assert (@(Get-State 'AppBlocker Rule -').Count -eq 0) 'any program: rules removed from the menu'
    Invoke-Script -Path (Join-Path $root 'FWS.ps1') -Answers '1', '3', 'I ACCEPT', '', '0'
    Assert (@(Get-State 'AdobeBlocker').Count -eq 0) 'unblock through the launcher'
}

if ($script:Failed -gt 0) { throw "$script:Failed end-to-end checks failed ($Shell)." }
Write-Host "`nAll end-to-end checks passed ($Shell)."
