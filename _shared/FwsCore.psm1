<#
    Shared engine of the FWS tools.

    A tool script holds only its settings (paths, domains, exceptions) in a hashtable and hands it to
    Start-FwsTool. Everything that touches the system lives here: scan, firewall rules, hosts file,
    services, backups and reports. _templates/SCRIPT_TEMPLATE.ps1 lists the settings.

    Works in Windows PowerShell 5.1 and PowerShell 7. Keep this file ASCII: 5.1 reads files without a
    BOM in the ANSI code page.
#>

$ErrorActionPreference = 'Stop'

$script:HostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
# Latin-1 maps every byte to one character and back, so lines of other programs survive unchanged.
$script:HostsEncoding = [System.Text.Encoding]::GetEncoding(28591)
$script:LogFile = $null

# ---------------------------------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------------------------------

function Write-FwsLog {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'WARNING', 'ERROR', 'SUCCESS', 'DEBUG')][string]$Level = 'INFO'
    )

    if (-not $script:LogFile) { return }
    $entry = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -LiteralPath $script:LogFile -Value $entry -ErrorAction SilentlyContinue
}

# One line on the screen and the same line in the log.
function Write-FwsStatus {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('OK', 'INFO', 'WARNING', 'ERROR', 'CANCELLED', 'DRY RUN')][string]$Tag = 'INFO'
    )

    $color = @{ 'OK' = 'Green'; 'INFO' = 'Cyan'; 'WARNING' = 'Yellow'; 'ERROR' = 'Red'; 'CANCELLED' = 'Yellow'; 'DRY RUN' = 'DarkGray' }[$Tag]
    $level = @{ 'OK' = 'SUCCESS'; 'INFO' = 'INFO'; 'WARNING' = 'WARNING'; 'ERROR' = 'ERROR'; 'CANCELLED' = 'INFO'; 'DRY RUN' = 'DEBUG' }[$Tag]
    Write-Host "  [$Tag] $Message" -ForegroundColor $color
    Write-FwsLog -Message $Message -Level $level
}

function Write-FwsHeading {
    param([Parameter(Mandatory = $true)][string]$Text, [string]$Color = 'Cyan')

    $line = '=' * 80
    Write-Host ''
    Write-Host $line -ForegroundColor $Color
    Write-Host ((' ' * [math]::Max(0, [math]::Floor((80 - $Text.Length) / 2))) + $Text) -ForegroundColor $Color
    Write-Host $line -ForegroundColor $Color
}

function Write-FwsStep {
    param([Parameter(Mandatory = $true)][string]$Text)

    $script:StepNumber++
    Write-Host ''
    Write-Host "[Step $($script:StepNumber)] $Text" -ForegroundColor Cyan
}

function Test-FwsYes {
    param([AllowNull()][AllowEmptyString()][string]$Answer)
    return ($Answer -match '^\s*(yes|y)\s*$')
}

# ---------------------------------------------------------------------------------------------------
# Scan
# ---------------------------------------------------------------------------------------------------

# Directories named by the settings. The last part of a path may hold a wildcard ("C:\...\MATLAB\R*").
# KeywordRoots are searched for directories whose name contains one of the Keywords.
function Get-FwsScanDirectory {
    param([string[]]$Paths = @(), [string[]]$Keywords = @(), [string[]]$KeywordRoots = @())

    $found = New-Object System.Collections.Generic.List[string]

    foreach ($path in $Paths) {
        if ([string]::IsNullOrWhiteSpace($path)) { continue }
        # Not Split-Path: it fails on a drive that does not exist.
        $leaf = [System.IO.Path]::GetFileName($path)
        if ($leaf.Contains('*')) {
            $parent = [System.IO.Path]::GetDirectoryName($path)
            if (Test-Path -LiteralPath $parent -PathType Container) {
                Get-ChildItem -LiteralPath $parent -Directory -Filter $leaf -ErrorAction SilentlyContinue |
                    ForEach-Object { $found.Add($_.FullName) }
            }
        }
        elseif (Test-Path -LiteralPath $path -PathType Container) {
            $found.Add((Get-Item -LiteralPath $path -Force).FullName)
        }
    }

    if ($Keywords.Count -gt 0) {
        foreach ($root in $KeywordRoots) {
            if ([string]::IsNullOrWhiteSpace($root) -or -not (Test-Path -LiteralPath $root -PathType Container)) { continue }
            foreach ($dir in (Get-ChildItem -LiteralPath $root -Directory -Recurse -ErrorAction SilentlyContinue)) {
                foreach ($keyword in $Keywords) {
                    if ($dir.Name.IndexOf($keyword, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                        $found.Add($dir.FullName)
                        break
                    }
                }
            }
        }
    }

    # A directory below an earlier one is scanned with it, so it is left out here. The order stays as found:
    # of two programs with the same file name, the first one gets the plain rule name.
    $separator = [string][System.IO.Path]::DirectorySeparatorChar
    $kept = New-Object System.Collections.Generic.List[string]
    foreach ($dir in $found) {
        $inside = $false
        foreach ($parent in $kept) {
            if ($dir.StartsWith($parent.TrimEnd($separator) + $separator, [StringComparison]::OrdinalIgnoreCase) -or $dir -eq $parent) {
                $inside = $true
                break
            }
        }
        if (-not $inside) { $kept.Add($dir) }
    }
    return $kept.ToArray()
}

function Get-FwsExecutable {
    param([string[]]$Directories = @())

    $seen = @{}
    foreach ($dir in $Directories) {
        # -Filter alone also matches longer extensions through the 8.3 names.
        Get-ChildItem -LiteralPath $dir -Filter '*.exe' -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -eq '.exe' -and -not $seen.ContainsKey($_.FullName) } |
            ForEach-Object { $seen[$_.FullName] = $true; $_ }
    }
}

# ---------------------------------------------------------------------------------------------------
# Firewall rules
# ---------------------------------------------------------------------------------------------------

function Get-FwsRule {
    param([Parameter(Mandatory = $true)][string]$Prefix)

    Get-NetFirewallRule | Where-Object { $_.DisplayName -and $_.DisplayName.StartsWith($Prefix, [StringComparison]::OrdinalIgnoreCase) }
}

function Remove-FwsRule {
    param([object[]]$Rules = @())

    $done = 0
    foreach ($rule in $Rules) {
        $done++
        $percent = [math]::Round(($done / $Rules.Count) * 100)
        Write-Progress -Activity 'Removing firewall rules' -Status "$percent% complete" -PercentComplete $percent
        Remove-NetFirewallRule -Name $rule.Name
    }
    Write-Progress -Activity 'Removing firewall rules' -Completed
    return $done
}

function Get-FwsShortHash {
    param([Parameter(Mandatory = $true)][string]$Text)

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha256.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text.ToLowerInvariant()))
        return ([System.BitConverter]::ToString($bytes) -replace '-', '').Substring(0, 12)
    }
    finally { $sha256.Dispose() }
}

function Get-FwsRuleKey {
    param([string]$Direction, [string]$Program)
    return ('{0}|{1}' -f $Direction, [Environment]::ExpandEnvironmentVariables($Program)).ToLowerInvariant()
}

# What the existing rules of a tool already cover, read once instead of once per file.
function Get-FwsRuleIndex {
    param([Parameter(Mandatory = $true)][string]$Prefix)

    $index = @{ Names = @{}; Programs = @{} }
    $rules = @(Get-FwsRule -Prefix $Prefix)
    if ($rules.Count -eq 0) { return $index }

    $programs = @{}
    foreach ($filter in (Get-NetFirewallApplicationFilter)) { $programs[$filter.InstanceID] = $filter.Program }
    foreach ($rule in $rules) {
        $index.Names[$rule.DisplayName] = $true
        if ($programs[$rule.Name]) { $index.Programs[(Get-FwsRuleKey -Direction $rule.Direction -Program $programs[$rule.Name])] = $true }
    }
    return $index
}

# Creates one block rule and returns 'Created', 'Exists' or 'Failed'. Two programs with the same file
# name in different folders both get a rule: the second one carries a short hash of its path.
function New-FwsProgramRule {
    param(
        [Parameter(Mandatory = $true)][string]$DisplayName,
        [Parameter(Mandatory = $true)][string]$Program,
        [Parameter(Mandatory = $true)][ValidateSet('Inbound', 'Outbound')][string]$Direction,
        [Parameter(Mandatory = $true)][hashtable]$Index,
        [string]$Group,
        [string[]]$RemoteAddress,
        [switch]$DryRun
    )

    $key = Get-FwsRuleKey -Direction $Direction -Program $Program
    if ($Index.Programs.ContainsKey($key)) { return 'Exists' }
    if ($Index.Names.ContainsKey($DisplayName)) { $DisplayName = "$DisplayName [$(Get-FwsShortHash -Text $Program)]" }

    if (-not $DryRun) {
        $rule = @{
            DisplayName = $DisplayName
            Direction   = $Direction
            Program     = $Program
            Action      = 'Block'
            Profile     = 'Any'
            Enabled     = 'True'
            ErrorAction = 'Stop'
        }
        if ($Group) { $rule['Group'] = $Group }
        if ($RemoteAddress) { $rule['RemoteAddress'] = $RemoteAddress }
        try { New-NetFirewallRule @rule | Out-Null }
        catch {
            Write-FwsLog -Message "Failed to create rule '$DisplayName' for ${Program}: $_" -Level ERROR
            return 'Failed'
        }
        Write-FwsLog -Message "Created rule: $DisplayName" -Level SUCCESS
    }

    $Index.Names[$DisplayName] = $true
    $Index.Programs[$key] = $true
    return 'Created'
}

# ---------------------------------------------------------------------------------------------------
# Backup and rollback of the rules
# ---------------------------------------------------------------------------------------------------

function Save-FwsBackup {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Prefix,
        [string[]]$HostsDomains = @()
    )

    $entries = @()
    $rules = @(Get-FwsRule -Prefix $Prefix)
    if ($rules.Count -gt 0) {
        $programs = @{}
        $addresses = @{}
        foreach ($filter in (Get-NetFirewallApplicationFilter)) { $programs[$filter.InstanceID] = $filter.Program }
        foreach ($filter in (Get-NetFirewallAddressFilter)) { $addresses[$filter.InstanceID] = @($filter.RemoteAddress) }

        $entries = @(foreach ($rule in $rules) {
                [ordered]@{
                    DisplayName   = $rule.DisplayName
                    Direction     = "$($rule.Direction)"
                    Action        = "$($rule.Action)"
                    Enabled       = "$($rule.Enabled)"
                    Profile       = "$($rule.Profile)"
                    Group         = $rule.Group
                    Program       = $programs[$rule.Name]
                    RemoteAddress = @($addresses[$rule.Name])
                }
            })
    }

    $backup = [ordered]@{ Version = 2; Rules = $entries; HostsDomains = @($HostsDomains) }
    ConvertTo-Json -InputObject $backup -Depth 6 | Out-File -LiteralPath $Path -Encoding UTF8
    return $entries.Count
}

# Turns one saved rule into parameters for New-NetFirewallRule. Returns nothing when the entry names
# neither a program nor an address: restoring that would block every program on the computer.
function ConvertTo-FwsRuleParameter {
    param([Parameter(Mandatory = $true)][object]$Entry)

    $program = "$($Entry.Program)"
    if ($program -eq 'Any') { $program = '' }
    $address = @($Entry.RemoteAddress | Where-Object { $_ -and $_ -ne 'Any' })

    # Backups of older versions left the address out, but the name of an IP rule holds it.
    if (-not $program -and $address.Count -eq 0 -and $Entry.DisplayName -match ' - IP Block - (\S+)') { $address = @($Matches[1]) }
    if (-not $Entry.DisplayName -or (-not $program -and $address.Count -eq 0)) { return $null }

    # Older versions also saved the numbers behind these words.
    $direction = switch ("$($Entry.Direction)") { '1' { 'Inbound' } '2' { 'Outbound' } default { $_ } }
    $action = switch ("$($Entry.Action)") { '' { 'Block' } '2' { 'Allow' } '4' { 'Block' } default { $_ } }
    $enabled = switch ("$($Entry.Enabled)") { '' { 'True' } '1' { 'True' } '2' { 'False' } default { $_ } }

    $rule = @{ DisplayName = $Entry.DisplayName; Direction = $direction; Action = $action; Enabled = $enabled }
    if ($Entry.Profile -and "$($Entry.Profile)" -notmatch '^\d+$') { $rule['Profile'] = @("$($Entry.Profile)" -split '\s*,\s*') }
    if ($Entry.Group) { $rule['Group'] = $Entry.Group }
    if ($program) { $rule['Program'] = $program }
    if ($address.Count -gt 0) { $rule['RemoteAddress'] = $address }
    return $rule
}

function Read-FwsBackup {
    param([Parameter(Mandatory = $true)][string]$Path)

    $data = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
    $isCurrent = ($data -isnot [array]) -and ($data.PSObject.Properties.Name -contains 'Version')
    $entries = if ($isCurrent) { @($data.Rules) } else { @($data) }

    $rules = @()
    $unusable = 0
    foreach ($entry in ($entries | Where-Object { $null -ne $_ })) {
        $rule = ConvertTo-FwsRuleParameter -Entry $entry
        if ($rule) { $rules += $rule } else { $unusable++ }
    }
    return @{
        Rules        = $rules
        Unusable     = $unusable
        # $null: a backup of an older version, which says nothing about the hosts file.
        HostsDomains = $(if ($isCurrent) { , @($data.HostsDomains | Where-Object { $_ }) } else { $null })
    }
}

# ---------------------------------------------------------------------------------------------------
# Hosts file
# ---------------------------------------------------------------------------------------------------

function Read-FwsHostsText {
    if (-not (Test-Path -LiteralPath $script:HostsPath)) { return '' }
    return $script:HostsEncoding.GetString([System.IO.File]::ReadAllBytes($script:HostsPath))
}

function Write-FwsHostsText {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text)

    [System.IO.File]::WriteAllBytes($script:HostsPath, $script:HostsEncoding.GetBytes($Text))
    if (Get-Command -Name Clear-DnsClientCache -ErrorAction SilentlyContinue) { Clear-DnsClientCache -ErrorAction SilentlyContinue }
}

function Copy-FwsHostsBackup {
    param([Parameter(Mandatory = $true)][string]$SessionId)

    if (-not (Test-Path -LiteralPath $script:HostsPath)) { return $null }
    $target = "$($script:HostsPath).backup_$SessionId"
    Copy-Item -LiteralPath $script:HostsPath -Destination $target -Force
    return $target
}

# Host names that have an entry; comments do not count.
function Get-FwsHostsName {
    param([AllowEmptyString()][string]$Text)

    $names = @{}
    foreach ($line in ($Text -split '\r?\n')) {
        $parts = @(($line -replace '#.*$', '').Trim() -split '\s+' | Where-Object { $_ })
        for ($i = 1; $i -lt $parts.Count; $i++) { $names[$parts[$i]] = $true }
    }
    return $names
}

# Splits the hosts file into the entries a tool wrote and everything else. The entries are found by the
# comment line above them, so those of the user and of the other tools stay where they are.
function Split-FwsHostsText {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text,
        [Parameter(Mandatory = $true)][string]$Label,
        [string[]]$Domains = @()
    )

    $own = @{}
    foreach ($domain in $Domains) { $own[$domain] = $true }
    $rest = New-Object System.Collections.Generic.List[string]
    $removed = New-Object System.Collections.Generic.List[string]
    $inSection = $false

    # Each element keeps its line ending, so the rest is put together again byte for byte.
    foreach ($line in [regex]::Matches($Text, '[^\n]*\n|[^\n]+$')) {
        $content = $line.Value.Trim()
        if ($content.StartsWith("# $Label", [StringComparison]::OrdinalIgnoreCase)) {
            $inSection = $true
            # The empty line above the comment was written with it.
            if ($rest.Count -gt 0 -and $rest[$rest.Count - 1].Trim() -eq '') { $rest.RemoveAt($rest.Count - 1) }
            continue
        }
        if ($inSection -and $content -match '^0\.0\.0\.0\s+(\S+)$' -and $own.ContainsKey($Matches[1])) {
            $removed.Add($Matches[1])
            continue
        }
        $inSection = $false
        $rest.Add($line.Value)
    }
    return @{ Text = ($rest -join ''); Domains = $removed.ToArray() }
}

function Add-FwsHostsText {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text,
        [Parameter(Mandatory = $true)][string]$Label,
        [Parameter(Mandatory = $true)][string[]]$Domains
    )

    $newLine = "`r`n"
    if ($Text -and -not $Text.EndsWith("`n")) { $Text += $newLine }
    $lines = @('', "# $Label - Added $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')") + @($Domains | ForEach-Object { "0.0.0.0 $_" })
    return $Text + ($lines -join $newLine) + $newLine
}

# ---------------------------------------------------------------------------------------------------
# Steps of the four modes
# ---------------------------------------------------------------------------------------------------

function Initialize-FwsSession {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][string]$ScriptRoot)

    $id = Get-Date -Format 'yyyyMMdd_HHmmss'
    $logs = Join-Path $ScriptRoot "$($Tool.Slug)_Logs"
    $backups = Join-Path $ScriptRoot "$($Tool.Slug)_Backups"
    foreach ($dir in @($logs, $backups)) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }

    $script:LogFile = Join-Path $logs "$($Tool.Slug)_$id.log"
    $script:StepNumber = 0
    return @{
        Id           = $id
        LogFile      = $script:LogFile
        BackupDir    = $backups
        BackupFile   = Join-Path $backups "FirewallRules_$id.json"
        ReportFile   = Join-Path $logs "$($Tool.Slug)_Report_$id.txt"
        ServicesFile = Join-Path $backups 'DisabledServices.json'
        Started      = Get-Date
        DryRun       = $false
        Force        = $false
        Scanned      = 0
        Blocked      = 0
        Allowed      = 0
        Failed       = 0
        Rules        = 0
        Domains      = 0
        IPRules      = 0
        Services     = 0
    }
}

function Confirm-FwsConsent {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session, [Parameter(Mandatory = $true)][string]$Mode)

    if ($Session.Force -or -not $Tool.AskConsent) { return $true }
    Write-Host ''
    Write-Host "  Type 'I ACCEPT' to proceed or 'CANCEL' to abort: " -ForegroundColor Yellow -NoNewline
    if ((Read-Host) -eq 'I ACCEPT') {
        Write-FwsLog -Message "User accepted $Mode"
        return $true
    }
    Write-FwsStatus -Tag CANCELLED -Message 'Operation cancelled by user'
    return $false
}

function Confirm-FwsRestorePoint {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    if ($Session.Force -or $Tool.ReplaceRules) { return $true }
    Write-Host ''
    if ($Tool.AskConsent) {
        Write-Host '  A system restore point is recommended before the first run.' -ForegroundColor Yellow
        if (Test-FwsYes (Read-Host '  Have you created a system restore point? (yes/no)')) { return $true }
    }
    elseif (-not (Test-FwsYes (Read-Host '  Create system restore point first? (y/n, default n)'))) { return $true }

    Write-Host '  Win + R > SystemPropertiesProtection > Create' -ForegroundColor Gray
    if (Test-FwsYes (Read-Host '  Continue without restore point? (yes/no)')) { return $true }
    Write-FwsStatus -Tag CANCELLED -Message 'Operation cancelled by user'
    return $false
}

function Confirm-FwsExistingRule {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $rules = @(Get-FwsRule -Prefix $Tool.RulePrefix)
    if ($rules.Count -eq 0) {
        Write-FwsStatus -Tag OK -Message 'No existing rules found'
        return $true
    }

    Write-FwsStatus -Tag INFO -Message "Found $($rules.Count) existing rules with prefix: $($Tool.RulePrefix)"
    if ($Session.Force) { return $true }
    Write-Host '    [1] Keep existing rules and add new ones' -ForegroundColor White
    Write-Host '    [2] Remove all existing rules and start fresh' -ForegroundColor White
    Write-Host '    [3] Cancel operation' -ForegroundColor White
    switch (Read-Host '  Select option [1-3]') {
        '1' { Write-FwsStatus -Tag OK -Message 'Keeping existing rules'; return $true }
        '2' { Write-FwsStatus -Tag OK -Message "Removed $(Remove-FwsRule -Rules $rules) existing rules"; return $true }
        '3' { Write-FwsStatus -Tag CANCELLED -Message 'Operation cancelled by user'; return $false }
        default { Write-FwsStatus -Tag ERROR -Message 'Invalid choice. Operation cancelled'; return $false }
    }
}

function Find-FwsTarget {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $directories = @(Get-FwsScanDirectory -Paths $Tool.Paths -Keywords @($Tool.Keywords | Where-Object { $_ }) -KeywordRoots @($Tool.KeywordRoots | Where-Object { $_ }))
    foreach ($dir in $directories) { Write-FwsStatus -Tag INFO -Message "Scanning: $dir" }
    $files = @(Get-FwsExecutable -Directories $directories)

    if ($files.Count -eq 0) {
        Write-FwsStatus -Tag WARNING -Message "No $($Tool.Name) .exe files found in the known locations"
        if (-not $Session.Force -and -not $Tool.ReplaceRules -and (Test-FwsYes (Read-Host "  Specify a custom $($Tool.Name) directory? (yes/no)"))) {
            $custom = "$(Read-Host '  Enter path')".Trim().Trim('"')
            if ($custom -and (Test-Path -LiteralPath $custom -PathType Container)) { $files = @(Get-FwsExecutable -Directories @($custom)) }
            else { Write-FwsStatus -Tag ERROR -Message "Invalid path: $custom" }
        }
    }
    Write-FwsStatus -Tag INFO -Message "Found $($files.Count) .exe files"
    return $files
}

function Block-FwsFile {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session, [object[]]$Files = @())

    $index = if ($Tool.ReplaceRules) { @{ Names = @{}; Programs = @{} } } else { Get-FwsRuleIndex -Prefix $Tool.RulePrefix }
    $directions = if ($Tool.Directions) { $Tool.Directions } else { @('Outbound', 'Inbound') }

    foreach ($file in $Files) {
        $Session.Scanned++
        $percent = [math]::Round(($Session.Scanned / $Files.Count) * 100)
        Write-Progress -Activity "Processing $($Tool.Name) files" -Status "$percent% complete" -PercentComplete $percent -CurrentOperation $file.Name

        $allowed = $false
        foreach ($word in $Tool.AllowedNames) {
            if ($file.Name.IndexOf($word, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $allowed = $true; break }
        }
        if ($allowed) {
            $Session.Allowed++
            Write-Host "    [ALLOWED] $($file.FullName)" -ForegroundColor Green
            Write-FwsLog -Message "Allowed: $($file.FullName)" -Level DEBUG
            continue
        }

        $failed = $false
        foreach ($direction in $directions) {
            $name = if ($Tool.RuleName) { & $Tool.RuleName $file $direction }
            else { "$($Tool.RulePrefix) - $($file.BaseName) - $($file.Extension) ($direction)" }
            $result = New-FwsProgramRule -DisplayName $name -Program $file.FullName -Direction $direction -Index $index `
                -Group $Tool.RuleGroup -RemoteAddress $Tool.RemoteAddress -DryRun:$Session.DryRun
            if ($result -eq 'Created') { $Session.Rules++ }
            if ($result -eq 'Failed') { $failed = $true }
        }

        if ($failed) {
            $Session.Failed++
            Write-Host "    [FAILED] $($file.FullName)" -ForegroundColor Red
        }
        else {
            $Session.Blocked++
            if ($Session.DryRun) { Write-Host "    [DRY RUN] Would block: $($file.FullName)" -ForegroundColor DarkGray }
            else { Write-Host "    [BLOCKED] $($file.FullName)" -ForegroundColor Gray }
        }
    }
    Write-Progress -Activity "Processing $($Tool.Name) files" -Completed

    $summary = "Files blocked: $($Session.Blocked), allowed: $($Session.Allowed), failed: $($Session.Failed)"
    Write-FwsStatus -Tag $(if ($Session.Failed) { 'WARNING' } else { 'OK' }) -Message $summary
}

function Block-FwsDomain {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $domains = @($Tool.Domains | Select-Object -Unique)
    if ($Session.DryRun) {
        foreach ($domain in $domains) { Write-Host "    [DRY RUN] Would block: $domain" -ForegroundColor DarkGray }
        $Session.Domains = $domains.Count
        Write-FwsStatus -Tag 'DRY RUN' -Message "Would block $($domains.Count) domains"
        return
    }

    try {
        $text = Read-FwsHostsText
        $present = Get-FwsHostsName -Text $text
        $new = @($domains | Where-Object { -not $present.ContainsKey($_) })
        if ($new.Count -eq 0) {
            Write-FwsStatus -Tag INFO -Message 'All domains are already in the hosts file'
            return
        }
        $copy = Copy-FwsHostsBackup -SessionId $Session.Id
        if ($copy) { Write-FwsStatus -Tag OK -Message "Hosts file backed up to: $copy" }
        Write-FwsHostsText -Text (Add-FwsHostsText -Text $text -Label $Tool.HostsLabel -Domains $new)
        $Session.Domains = $new.Count
        Write-FwsStatus -Tag OK -Message "Added $($new.Count) of $($domains.Count) domains, the others were already there"
    }
    catch {
        $Session.Failed++
        Write-FwsStatus -Tag ERROR -Message "Failed to modify the hosts file: $_"
    }
}

# IP rules of an earlier version or of a range that was taken out of the settings.
function Remove-FwsOldAddressRule {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $pattern = '^{0} - IP Block - ([0-9a-f.:/-]+)( \(Inbound\))?$' -f [regex]::Escape($Tool.RulePrefix)
    $old = @(Get-FwsRule -Prefix $Tool.RulePrefix | Where-Object { $_.DisplayName -match $pattern -and $Matches[1] -notin $Tool.IPRanges })
    if ($old.Count -eq 0) { return }

    Write-FwsStep 'Removing IP ranges that are no longer blocked'
    if ($Session.DryRun) {
        foreach ($rule in $old) { Write-Host "    [DRY RUN] Would remove: $($rule.DisplayName)" -ForegroundColor DarkGray }
        return
    }
    try { Write-FwsStatus -Tag OK -Message "Removed $(Remove-FwsRule -Rules $old) old IP rules" }
    catch {
        $Session.Failed++
        Write-FwsStatus -Tag ERROR -Message "Failed to remove old IP rules: $_"
    }
}

function Block-FwsAddressRange {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    if ($Session.DryRun) {
        foreach ($range in $Tool.IPRanges) { Write-Host "    [DRY RUN] Would block: $range" -ForegroundColor DarkGray }
        $Session.IPRules = $Tool.IPRanges.Count * 2
        return
    }

    $names = (Get-FwsRuleIndex -Prefix $Tool.RulePrefix).Names
    foreach ($range in $Tool.IPRanges) {
        $base = "$($Tool.RulePrefix) - IP Block - $range"
        try {
            foreach ($rule in @(@{ DisplayName = $base; Direction = 'Outbound' }, @{ DisplayName = "$base (Inbound)"; Direction = 'Inbound' })) {
                if ($names.ContainsKey($rule.DisplayName)) { continue }
                New-NetFirewallRule @rule -Group $Tool.RuleGroup -Action Block -RemoteAddress $range -Enabled True -ErrorAction Stop | Out-Null
                $Session.IPRules++
            }
            Write-FwsStatus -Tag OK -Message "Blocked IP range: $range"
        }
        catch {
            $Session.Failed++
            Write-FwsStatus -Tag ERROR -Message "Failed to block IP range ${range}: $_"
        }
    }
}

function Find-FwsService {
    param([Parameter(Mandatory = $true)][string[]]$Patterns)

    Get-Service -ErrorAction SilentlyContinue | Where-Object {
        $name = $_.DisplayName
        @($Patterns | Where-Object { $name -like $_ }).Count -gt 0
    }
}

function Show-FwsService {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $services = @(Find-FwsService -Patterns $Tool.Services)
    $Session.Services = $services.Count
    if ($services.Count -eq 0) {
        Write-FwsStatus -Tag INFO -Message "No $($Tool.Name) services detected"
        return
    }
    foreach ($service in $services) { Write-FwsStatus -Tag INFO -Message "$($service.DisplayName) [$($service.Status)]" }

    $running = @($services | Where-Object { "$($_.Status)" -eq 'Running' })
    if (-not $Tool.ManageServices -or $running.Count -eq 0 -or $Session.DryRun -or $Session.Force) { return }

    Write-Host ''
    Write-Host "  $($running.Count) of them are running:" -ForegroundColor Cyan
    Write-Host '    [1] Stop them (they start again with Windows)' -ForegroundColor White
    Write-Host '    [2] Stop and disable them (UNBLOCK MODE enables them again)' -ForegroundColor White
    Write-Host '    [3] Skip' -ForegroundColor White
    $choice = Read-Host '  Select option [1-3]'
    if ($choice -notin @('1', '2')) { Write-FwsStatus -Tag INFO -Message 'Services left as they are'; return }
    if ($choice -eq '2' -and (Read-Host "  Type 'CONFIRM' to disable them") -ne 'CONFIRM') {
        Write-FwsStatus -Tag CANCELLED -Message 'Services left as they are'
        return
    }

    $disabled = @(Read-FwsDisabledService -Path $Session.ServicesFile)
    foreach ($service in $running) {
        try {
            $startType = "$($service.StartType)"
            if ($choice -eq '2') {
                Set-Service -Name $service.Name -StartupType Disabled -ErrorAction Stop
                $disabled += @{ Name = $service.Name; StartType = $startType }
                ConvertTo-Json -InputObject @($disabled) | Out-File -LiteralPath $Session.ServicesFile -Encoding UTF8
            }
            Stop-Service -Name $service.Name -Force -ErrorAction Stop
            Write-FwsStatus -Tag OK -Message "Stopped: $($service.DisplayName)"
        }
        catch { Write-FwsStatus -Tag ERROR -Message "Failed: $($service.DisplayName): $_" }
    }
}

function Read-FwsDisabledService {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) { return }
    $data = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
    foreach ($entry in $data) { @{ Name = $entry.Name; StartType = $entry.StartType } }
}

function Restore-FwsService {
    param([Parameter(Mandatory = $true)][hashtable]$Session)

    $left = @()
    foreach ($entry in @(Read-FwsDisabledService -Path $Session.ServicesFile)) {
        try {
            Set-Service -Name $entry.Name -StartupType $entry.StartType -ErrorAction Stop
            Write-FwsStatus -Tag OK -Message "Service enabled again: $($entry.Name) ($($entry.StartType))"
        }
        catch {
            $left += $entry
            Write-FwsStatus -Tag WARNING -Message "Could not enable the service $($entry.Name): $_"
        }
    }
    if ($left.Count -gt 0) { ConvertTo-Json -InputObject $left | Out-File -LiteralPath $Session.ServicesFile -Encoding UTF8 }
    elseif (Test-Path -LiteralPath $Session.ServicesFile) { Remove-Item -LiteralPath $Session.ServicesFile -Force }
}

function Write-FwsReport {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    $line = '=' * 80
    $rows = [ordered]@{
        'Session ID'     = $Session.Id
        'Mode'           = $(if ($Session.DryRun) { 'DRY RUN' } else { 'LIVE' })
        'Duration'       = ((Get-Date) - $Session.Started).ToString('hh\:mm\:ss')
        'Files scanned'  = $Session.Scanned
        'Files blocked'  = $Session.Blocked
        'Files allowed'  = $Session.Allowed
        'Failures'       = $Session.Failed
        'Firewall rules' = $Session.Rules
        'Domains'        = $Session.Domains
        'IP range rules' = $Session.IPRules
        'Services found' = $Session.Services
        'Rule prefix'    = $Tool.RulePrefix
        'Log file'       = $Session.LogFile
        'Backup folder'  = $Session.BackupDir
    }
    $report = @($line, "  $($Tool.Title): execution report", $line, '') +
        @($rows.Keys | ForEach-Object { '{0,-16} {1}' -f "${_}:", $rows[$_] }) + @('', $line)
    $report | Out-File -LiteralPath $Session.ReportFile -Encoding UTF8
    $report | ForEach-Object { Write-Host $_ -ForegroundColor White }
    Write-FwsStatus -Tag OK -Message "Report saved to: $($Session.ReportFile)"
}

function Test-FwsFirewallEnabled {
    try {
        $off = @(Get-NetFirewallProfile | Where-Object { "$($_.Enabled)" -ne 'True' })
        if ($off.Count -gt 0) {
            Write-FwsStatus -Tag WARNING -Message "Windows Firewall is off for: $(($off | ForEach-Object { $_.Name }) -join ', '). Rules have no effect there."
        }
    }
    catch { Write-FwsLog -Message "Could not read the firewall profiles: $_" -Level WARNING }
}

# ---------------------------------------------------------------------------------------------------
# Modes. Each returns the exit code of the script.
# ---------------------------------------------------------------------------------------------------

function Invoke-FwsBlock {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    Write-FwsHeading -Text $(if ($Session.DryRun) { 'DRY RUN MODE' } else { 'BLOCK MODE' }) -Color Yellow
    if ($Session.DryRun) { Write-Host '  Scan and report only. Nothing on the system is changed.' -ForegroundColor White }
    else {
        foreach ($text in $Tool.Summary) { Write-Host "  - $text" -ForegroundColor White }
        if ($Tool.Domains) { Write-Host "  - Adds $(@($Tool.Domains | Select-Object -Unique).Count) domains to the hosts file, after a backup" -ForegroundColor White }
        if ($Tool.IPRanges) { Write-Host "  - Blocks IP ranges for the whole computer: $($Tool.IPRanges -join ', ')" -ForegroundColor White }
    }
    if (-not (Confirm-FwsConsent -Tool $Tool -Session $Session -Mode 'BLOCK')) { return 0 }

    if (-not $Session.DryRun) {
        if (-not (Confirm-FwsRestorePoint -Tool $Tool -Session $Session)) { return 0 }
        Test-FwsFirewallEnabled

        Write-FwsStep 'Backing up the current state'
        $domains = @(if ($Tool.Domains) { (Split-FwsHostsText -Text (Read-FwsHostsText) -Label $Tool.HostsLabel -Domains $Tool.Domains).Domains })
        $count = Save-FwsBackup -Path $Session.BackupFile -Prefix $Tool.RulePrefix -HostsDomains $domains
        Write-FwsStatus -Tag OK -Message "Backed up $count rules to: $($Session.BackupFile)"

        if (-not $Tool.ReplaceRules) {
            Write-FwsStep 'Checking for existing rules'
            if (-not (Confirm-FwsExistingRule -Tool $Tool -Session $Session)) { return 0 }
        }
    }

    Write-FwsStep "Scanning for $($Tool.Name) files"
    $files = @(Find-FwsTarget -Tool $Tool -Session $Session)
    if ($files.Count -gt 0) {
        if ($Tool.ReplaceRules -and -not $Session.DryRun) {
            Write-FwsStatus -Tag OK -Message "Removed $(Remove-FwsRule -Rules @(Get-FwsRule -Prefix $Tool.RulePrefix)) rules of the last run"
        }
        Block-FwsFile -Tool $Tool -Session $Session -Files $files
    }
    if ($Tool.Domains) {
        Write-FwsStep 'Blocking domains via the hosts file'
        Block-FwsDomain -Tool $Tool -Session $Session
    }
    Remove-FwsOldAddressRule -Tool $Tool -Session $Session
    if ($Tool.IPRanges) {
        Write-FwsStep 'Blocking IP ranges'
        Block-FwsAddressRange -Tool $Tool -Session $Session
    }
    if ($Tool.Services) {
        Write-FwsStep 'Detecting services'
        Show-FwsService -Tool $Tool -Session $Session
    }

    Write-Host ''
    Write-FwsReport -Tool $Tool -Session $Session
    if ($Session.DryRun) { Write-FwsStatus -Tag OK -Message 'Dry run complete. No changes were made.' }
    elseif ($Session.Failed -gt 0) { Write-FwsStatus -Tag WARNING -Message 'Finished with failures, see the log.' }
    elseif ($files.Count -eq 0) { Write-FwsStatus -Tag WARNING -Message 'No program was blocked because none was found.' }
    else { Write-FwsStatus -Tag OK -Message "$($Tool.Name) blocking complete." }

    if ($Session.Failed -gt 0 -or $files.Count -eq 0) { return 1 }
    return 0
}

function Remove-FwsHostsSection {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session, [string[]]$KeepDomains = @())

    $text = Read-FwsHostsText
    $split = Split-FwsHostsText -Text $text -Label $Tool.HostsLabel -Domains $Tool.Domains
    $result = $split.Text
    if ($KeepDomains.Count -gt 0) {
        $present = Get-FwsHostsName -Text $result
        $add = @($KeepDomains | Where-Object { -not $present.ContainsKey($_) })
        if ($add.Count -gt 0) { $result = Add-FwsHostsText -Text $result -Label $Tool.HostsLabel -Domains $add }
    }

    if ($split.Domains.Count -eq 0 -and $result -eq $text) { Write-FwsStatus -Tag INFO -Message "The hosts file has no $($Tool.Name) entries of this tool" }
    else {
        Copy-FwsHostsBackup -SessionId $Session.Id | Out-Null
        Write-FwsHostsText -Text $result
        Write-FwsStatus -Tag OK -Message "Hosts file: $($split.Domains.Count) entries removed, $($KeepDomains.Count) kept from the backup"
    }

    $names = Get-FwsHostsName -Text $result
    $left = @($Tool.Domains | Select-Object -Unique | Where-Object { $names.ContainsKey($_) -and $_ -notin $KeepDomains })
    if ($left.Count -gt 0) {
        Write-FwsStatus -Tag WARNING -Message "Still in the hosts file, but not written by this tool: $($left -join ', ')"
    }
}

function Invoke-FwsUnblock {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    Write-FwsHeading -Text 'UNBLOCK MODE' -Color Red
    Write-Host "  Removes the $($Tool.Name) firewall rules and hosts entries of this tool." -ForegroundColor White
    if (-not (Confirm-FwsConsent -Tool $Tool -Session $Session -Mode 'UNBLOCK')) { return 0 }

    $code = 0
    Write-FwsStep 'Removing firewall rules'
    try { Write-FwsStatus -Tag OK -Message "Removed $(Remove-FwsRule -Rules @(Get-FwsRule -Prefix $Tool.RulePrefix)) firewall rules" }
    catch { $code = 1; Write-FwsStatus -Tag ERROR -Message "Failed to remove rules: $_" }

    if ($Tool.Domains) {
        Write-FwsStep 'Cleaning the hosts file'
        try { Remove-FwsHostsSection -Tool $Tool -Session $Session }
        catch { $code = 1; Write-FwsStatus -Tag ERROR -Message "Failed to clean the hosts file: $_" }
    }
    Restore-FwsService -Session $Session
    Write-Host ''
    if ($code -eq 0) { Write-FwsStatus -Tag OK -Message "$($Tool.Name) internet access has been restored." }
    return $code
}

function Invoke-FwsRollback {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    Write-FwsHeading -Text 'ROLLBACK MODE' -Color Magenta
    Write-Host '  Returns to the state before the last BLOCK run, from its backup.' -ForegroundColor White
    if (-not (Confirm-FwsConsent -Tool $Tool -Session $Session -Mode 'ROLLBACK')) { return 0 }

    Write-FwsStep 'Reading the most recent backup'
    # The file name holds the time, so the order does not depend on the file system.
    $latest = Get-ChildItem -LiteralPath $Session.BackupDir -Filter 'FirewallRules_*.json' -File | Sort-Object -Property Name -Descending | Select-Object -First 1
    if (-not $latest) {
        Write-FwsStatus -Tag ERROR -Message 'No backup found. Use UNBLOCK MODE instead.'
        return 1
    }
    $backup = Read-FwsBackup -Path $latest.FullName
    Write-FwsStatus -Tag OK -Message "$($latest.Name): $($backup.Rules.Count) rules"
    if ($backup.Unusable -gt 0) {
        # Checked before anything is removed.
        Write-FwsStatus -Tag WARNING -Message "$($backup.Unusable) rules were saved by an older version without their program and cannot be restored"
        if ($backup.Rules.Count -eq 0) {
            Write-FwsStatus -Tag ERROR -Message 'Nothing was changed. Use UNBLOCK MODE, or BLOCK MODE to create the rules again.'
            return 1
        }
    }

    Write-FwsStep 'Restoring firewall rules'
    Write-FwsStatus -Tag INFO -Message "Removed $(Remove-FwsRule -Rules @(Get-FwsRule -Prefix $Tool.RulePrefix)) current rules"
    $failed = 0
    foreach ($rule in $backup.Rules) {
        if (-not $rule.ContainsKey('Group')) { $rule['Group'] = $Tool.RuleGroup }
        try { New-NetFirewallRule @rule -ErrorAction Stop | Out-Null }
        catch { $failed++; Write-FwsLog -Message "Failed to restore '$($rule.DisplayName)': $_" -Level ERROR }
    }
    Write-FwsStatus -Tag $(if ($failed) { 'WARNING' } else { 'OK' }) -Message "Restored $($backup.Rules.Count - $failed) rules, $failed failed"

    if ($Tool.Domains) {
        Write-FwsStep 'Restoring the hosts entries'
        if ($null -eq $backup.HostsDomains) { Write-FwsStatus -Tag INFO -Message 'This backup is from an older version and does not cover the hosts file, which was left as it is' }
        else { Remove-FwsHostsSection -Tool $Tool -Session $Session -KeepDomains $backup.HostsDomains }
    }
    if ($backup.Rules.Count -eq 0) { Restore-FwsService -Session $Session }
    if ($failed -gt 0) { return 1 }
    return 0
}

# ---------------------------------------------------------------------------------------------------
# Menu
# ---------------------------------------------------------------------------------------------------

function Show-FwsBanner {
    param([Parameter(Mandatory = $true)][hashtable]$Tool)

    Write-FwsHeading -Text $Tool.Title
    Write-Host @'
     ######  ########   #######  ##     ## ########
    ##    ## ##     ## ##     ##  ##   ##       ##
    ##       ##     ## ##     ##   ## ##       ##
    ##       ########  ##     ##    ###       ##
    ##       ##   ##   ##     ##   ## ##     ##
    ##    ## ##    ##  ##     ##  ##   ##   ##
     ######  ##     ##  #######  ##     ## ########
'@ -ForegroundColor Cyan
    Write-Host ''
    Write-Host "  Rule prefix: $($Tool.RulePrefix)" -ForegroundColor Gray
    foreach ($text in $Tool.Summary) { Write-Host "  [*] $text" -ForegroundColor Yellow }
}

function Read-FwsMenu {
    Write-FwsHeading -Text 'OPERATION MODE'
    Write-Host '  [1] BLOCK MODE         - Apply the blocking' -ForegroundColor Green
    Write-Host '  [2] DRY RUN MODE       - Analyze and report without making changes' -ForegroundColor Yellow
    Write-Host '  [3] UNBLOCK MODE       - Remove everything this tool added' -ForegroundColor Red
    Write-Host '  [4] ROLLBACK MODE      - Return to the state before the last block' -ForegroundColor Magenta
    Write-Host '  [5] EXIT               - Exit script' -ForegroundColor Gray
    Write-Host '  [6] DISCLAIMER & HELP  - Legal info and documentation' -ForegroundColor Cyan
    Write-Host ''
    return (Read-Host '  Select operation mode [1-6]')
}

function Show-FwsHelp {
    param([Parameter(Mandatory = $true)][hashtable]$Tool, [Parameter(Mandatory = $true)][hashtable]$Session)

    Write-FwsHeading -Text "$($Tool.Title): disclaimer and help"
    Write-Host @"

  LEGAL DISCLAIMER
    For legal use only: network security, privacy and testing on your own computer.
    Not intended for software piracy or license circumvention.
    You are responsible for complying with software licenses and local laws.
    Blocking may violate the vendor's terms of service. No warranty, no liability.

  WHAT IT DOES
$(($Tool.Summary | ForEach-Object { "    - $_" }) -join "`n")

  MANUAL CLEANUP
    Get-NetFirewallRule -DisplayName '$($Tool.RulePrefix)*' | Remove-NetFirewallRule
$(if ($Tool.Domains) { "    Hosts entries: the lines below '# $($Tool.HostsLabel)' in $($script:HostsPath)" })

  FILES
    Log:     $($Session.LogFile)
    Backups: $($Session.BackupDir)
"@ -ForegroundColor White
    Write-Host ''
    Read-Host '  Press Enter to return to the menu' | Out-Null
}

function Start-FwsTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][hashtable]$Tool,
        [Parameter(Mandatory = $true)][string]$ScriptRoot,
        [ValidateSet('', 'Block', 'DryRun', 'Unblock', 'Rollback')][string]$Mode = '',
        [switch]$Force
    )

    $code = 1
    try {
        Show-FwsBanner -Tool $Tool
        $session = Initialize-FwsSession -Tool $Tool -ScriptRoot $ScriptRoot
        $session.Force = [bool]$Force
        Write-FwsLog -Message 'Script execution started'

        while (-not $Mode) {
            switch (Read-FwsMenu) {
                '1' { $Mode = 'Block' }
                '2' { $Mode = 'DryRun' }
                '3' { $Mode = 'Unblock' }
                '4' { $Mode = 'Rollback' }
                '5' { $Mode = 'Exit' }
                '6' { Show-FwsHelp -Tool $Tool -Session $session }
                default { Write-FwsStatus -Tag ERROR -Message 'Invalid selection'; return 1 }
            }
        }

        $code = switch ($Mode) {
            'Block' { Invoke-FwsBlock -Tool $Tool -Session $session }
            'DryRun' { $session.DryRun = $true; Invoke-FwsBlock -Tool $Tool -Session $session }
            'Unblock' { Invoke-FwsUnblock -Tool $Tool -Session $session }
            'Rollback' { Invoke-FwsRollback -Tool $Tool -Session $session }
            default { 0 }
        }
    }
    catch {
        $code = 1
        Write-Host ''
        Write-FwsStatus -Tag ERROR -Message "Critical error: $_"
        Write-FwsLog -Message $_.ScriptStackTrace -Level ERROR
    }
    finally {
        Write-Host ''
        if ($script:LogFile) { Write-Host "  Log: $($script:LogFile)" -ForegroundColor Gray }
        Write-Host ''
        $script:LogFile = $null
    }
    return $code
}

Export-ModuleMember -Function Start-FwsTool, Get-FwsRule, Remove-FwsRule, Get-FwsRuleIndex, New-FwsProgramRule, Get-FwsShortHash
