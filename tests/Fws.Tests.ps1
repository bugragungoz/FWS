# Pester 5 tests. On Windows they use the real firewall and need an elevated PowerShell; every rule they
# create starts with "FwsTest" and is removed again. The hosts file is always a temporary copy.
#   Invoke-Pester ./tests

BeforeDiscovery {
    $root = Split-Path $PSScriptRoot -Parent
    $toolScripts = Get-ChildItem -Path (Join-Path $root '*Blocker') -Filter '*.ps1' -Recurse |
        Where-Object { $_.Name -ne 'AppIntBlockerEnhanced.ps1' } | ForEach-Object { @{ Name = $_.Name; Path = $_.FullName } }
    $allScripts = Get-ChildItem -Path $root -Include '*.ps1', '*.psm1' -Recurse | ForEach-Object { @{ Name = $_.Name; Path = $_.FullName } }
}

BeforeAll {
    $root = Split-Path $PSScriptRoot -Parent
    if (-not $env:SystemRoot) { $env:SystemRoot = [System.IO.Path]::GetTempPath() }
    if ([Environment]::OSVersion.Platform -ne 'Win32NT') { Import-Module (Join-Path $PSScriptRoot 'FakeFirewall.psm1') -Force -Global }
    Import-Module (Join-Path $root '_shared/FwsCore.psm1') -Force

    function Get-TestRule { @(Get-NetFirewallRule | Where-Object { $_.DisplayName -like 'FwsTest*' }) }
    function Get-RuleState {
        $programs = @{}; $addresses = @{}
        Get-NetFirewallApplicationFilter | ForEach-Object { $programs[$_.InstanceID] = $_.Program }
        Get-NetFirewallAddressFilter | ForEach-Object { $addresses[$_.InstanceID] = $_.RemoteAddress -join ',' }
        @(Get-TestRule | ForEach-Object { "$($_.DisplayName)|$($_.Direction)|$($_.Action)|$($_.Enabled)|$($_.Profile)|$($_.Group)|$($programs[$_.Name])|$($addresses[$_.Name])" } | Sort-Object)
    }
    function Invoke-Tool([hashtable]$Tool, [string]$Mode) { Start-FwsTool -Tool $Tool -ScriptRoot $script:Work -Mode $Mode -Force 6>$null }
}

Describe 'engine' {
    BeforeEach {
        $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ([guid]::NewGuid())
        foreach ($file in 'app/v1/main.exe', 'app/v2/main.exe', 'app/v2/Search.exe', 'app/v2/readme.txt', 'app/odd [x]/tool.exe') {
            New-Item -ItemType File -Path (Join-Path $script:Work $file) -Force | Out-Null
        }
        $script:Hosts = Join-Path $script:Work 'hosts'
        # Not valid UTF-8, Unix and Windows line ends, an own entry and a comment about a blocked domain.
        $script:HostsBytes = [System.Text.Encoding]::GetEncoding(28591).GetBytes("# caf$([char]0xE9)`n127.0.0.1 mine.test`r`n#0.0.0.0 a.vendor.test`r`n")
        [System.IO.File]::WriteAllBytes($script:Hosts, $script:HostsBytes)
        InModuleScope FwsCore -Parameters @{ Path = $script:Hosts } { param($Path) $script:HostsPath = $Path }

        $script:Tool = @{
            Name = 'Test'; Title = 'Test'; Slug = 'Test'; RulePrefix = 'FwsTest'; RuleGroup = 'FwsTest'; Summary = @('x')
            Paths = @((Join-Path $script:Work 'app')); HostsLabel = 'Test Entries'
            Domains = @('a.vendor.test', 'vendor.test', 'a.vendor.test'); IPRanges = @('192.0.2.0/24')
        }
    }
    AfterEach {
        Get-TestRule | ForEach-Object { Remove-NetFirewallRule -Name $_.Name }
        Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'blocks every program in both directions, also two with the same name' {
        Invoke-Tool $script:Tool 'Block' | Should -Be 0
        $state = @(Get-RuleState)
        $state.Count | Should -Be 10
        foreach ($file in 'app/v1/main.exe', 'app/v2/main.exe', 'app/v2/Search.exe', 'app/odd [x]/tool.exe') {
            $path = (Get-Item -LiteralPath (Join-Path $script:Work $file)).FullName
            foreach ($direction in 'Inbound', 'Outbound') {
                @($state | Where-Object { $_.Contains("|$direction|Block|True|Any|FwsTest|$path|") }).Count | Should -Be 1
            }
        }
    }

    It 'adds nothing on a second run' {
        Invoke-Tool $script:Tool 'Block' | Out-Null
        $rules = Get-RuleState
        $text = [System.IO.File]::ReadAllText($script:Hosts)
        Invoke-Tool $script:Tool 'Block' | Should -Be 0
        Get-RuleState | Should -Be $rules
        [System.IO.File]::ReadAllText($script:Hosts) | Should -Be $text
    }

    It 'changes nothing in a dry run' {
        Invoke-Tool $script:Tool 'DryRun' | Should -Be 0
        (Get-TestRule).Count | Should -Be 0
        [System.IO.File]::ReadAllBytes($script:Hosts) | Should -Be $script:HostsBytes
        @(Get-ChildItem -LiteralPath $script:Work -Filter 'hosts.backup_*').Count | Should -Be 0
    }

    It 'keeps allowed programs open and leaves the license server address out' {
        $script:Tool.AllowedNames = @('search')
        $script:Tool.RemoteAddress = @('0.0.0.0-127.0.0.0', '127.0.0.2-255.255.255.255')
        $script:Tool.Directions = @('Outbound')
        $script:Tool.Remove('IPRanges')
        Invoke-Tool $script:Tool 'Block' | Out-Null
        $state = @(Get-RuleState)
        $state.Count | Should -Be 3
        $state -match 'Search' | Should -BeNullOrEmpty
        $state | ForEach-Object { $_ | Should -Match '\|Outbound\|.*0\.0\.0\.0-127\.0\.0\.0,127\.0\.0\.2-255\.255\.255\.255$' }
    }

    It 'unblocks completely and gives the hosts file back byte for byte' {
        Invoke-Tool $script:Tool 'Block' | Out-Null
        [System.IO.File]::ReadAllText($script:Hosts) | Should -Match '0\.0\.0\.0 a\.vendor\.test\r\n0\.0\.0\.0 vendor\.test'
        Invoke-Tool $script:Tool 'Unblock' | Should -Be 0
        (Get-TestRule).Count | Should -Be 0
        [System.IO.File]::ReadAllBytes($script:Hosts) | Should -Be $script:HostsBytes
    }

    It 'unblocks one tool without touching the hosts entries of another or later ones of the user' {
        $other = $script:Tool.Clone()
        $other.RulePrefix = 'FwsTestOther'; $other.HostsLabel = 'Other Entries'; $other.Domains = @('other.test'); $other.Slug = 'Other'
        Invoke-Tool $script:Tool 'Block' | Out-Null
        Invoke-Tool $other 'Block' | Out-Null
        [System.IO.File]::AppendAllText($script:Hosts, "10.0.0.5 nas.test`r`n")
        $script:Tool.RulePrefix = 'FwsTest - '
        Invoke-Tool $script:Tool 'Unblock' | Out-Null
        $text = [System.IO.File]::ReadAllText($script:Hosts)
        $text | Should -Match '0\.0\.0\.0 other\.test'
        $text | Should -Match '10\.0\.0\.5 nas\.test'
        $text | Should -Not -Match '(?m)^0\.0\.0\.0 (a\.)?vendor\.test'
        @(Get-TestRule).Count | Should -Be 10
    }

    It 'rolls back to exactly the rules and hosts entries before the last block' {
        Invoke-Tool $script:Tool 'Block' | Out-Null
        $rules = Get-RuleState
        Start-Sleep -Seconds 1
        New-Item -ItemType File -Path (Join-Path $script:Work 'app/new.exe') | Out-Null
        $script:Tool.Domains += 'new.vendor.test'
        Invoke-Tool $script:Tool 'Block' | Out-Null
        (Get-TestRule).Count | Should -Be 12
        Invoke-Tool $script:Tool 'Rollback' | Should -Be 0
        Get-RuleState | Should -Be $rules
        $text = [System.IO.File]::ReadAllText($script:Hosts)
        $text | Should -Match '(?m)^0\.0\.0\.0 vendor\.test'
        $text | Should -Not -Match 'new\.vendor\.test'
    }

    It 'rolls the first block back to nothing' {
        Invoke-Tool $script:Tool 'Block' | Out-Null
        Invoke-Tool $script:Tool 'Rollback' | Should -Be 0
        (Get-TestRule).Count | Should -Be 0
        [System.IO.File]::ReadAllBytes($script:Hosts) | Should -Be $script:HostsBytes
    }

    It 'keeps the current rules when an old backup does not name the programs' {
        Invoke-Tool $script:Tool 'Block' | Out-Null
        $rules = Get-RuleState
        '[{"DisplayName":"FwsTest - main - .exe (Outbound)","Direction":2,"Action":4,"Enabled":1}]' |
            Out-File -LiteralPath (Join-Path $script:Work 'Test_Backups/FirewallRules_99990101_000000.json') -Encoding UTF8
        Invoke-Tool $script:Tool 'Rollback' | Should -Be 1
        Get-RuleState | Should -Be $rules
    }

    It 'never restores an IP rule of an old backup as a rule for every address' {
        New-Item -ItemType Directory -Path (Join-Path $script:Work 'Test_Backups') -Force | Out-Null
        '[{"DisplayName":"FwsTest - IP Block - 192.0.2.0/24","Direction":2,"Action":4,"Enabled":1,"Program":"Any"},{"DisplayName":"FwsTest - lost","Direction":1,"Action":4,"Enabled":1,"Program":"Any"}]' |
            Out-File -LiteralPath (Join-Path $script:Work 'Test_Backups/FirewallRules_20250101_000000.json') -Encoding UTF8
        Invoke-Tool $script:Tool 'Rollback' | Should -Be 0
        $state = @(Get-RuleState)
        $state.Count | Should -Be 1
        $state[0] | Should -Match '^FwsTest - IP Block - 192\.0\.2\.0/24\|Outbound\|Block\|True\|.*192\.0\.2\.0/(24|255\.255\.255\.0)$'
    }

    It 'takes over from a version with other IP ranges' {
        $script:Tool.IPRanges = @('192.0.2.0/24', '198.51.100.0/24', '203.0.113.0/24')
        Invoke-Tool $script:Tool 'Block' | Out-Null
        $before = Get-RuleState
        $before.Count | Should -Be 14
        Start-Sleep -Seconds 1

        $script:Tool.IPRanges = @('192.0.2.0/24', '203.0.113.1-203.0.113.9')
        Invoke-Tool $script:Tool 'DryRun' | Out-Null
        Get-RuleState | Should -Be $before
        Invoke-Tool $script:Tool 'Block' | Should -Be 0
        $state = @(Get-RuleState)
        $state.Count | Should -Be 12
        @($state -match 'IP Block - 192\.0\.2\.0/24').Count | Should -Be 2
        @($state -match 'IP Block - 203\.0\.113\.1-203\.0\.113\.9.*\|203\.0\.113\.1-203\.0\.113\.9$').Count | Should -Be 2

        Invoke-Tool $script:Tool 'Rollback' | Should -Be 0
        Get-RuleState | Should -Be $before
        $script:Tool.Remove('IPRanges')
        Invoke-Tool $script:Tool 'Unblock' | Should -Be 0
        (Get-TestRule).Count | Should -Be 0
    }

    It 'replaces the rules of the last run when the tool asks for it' {
        $script:Tool.ReplaceRules = $true
        Invoke-Tool $script:Tool 'Block' | Out-Null
        Remove-Item -LiteralPath (Join-Path $script:Work 'app/v1') -Recurse
        Invoke-Tool $script:Tool 'Block' | Should -Be 0
        (Get-TestRule).Count | Should -Be 8
    }

    It 'finds directories by keyword and by wildcard, without scanning one twice' {
        InModuleScope FwsCore -Parameters @{ Work = $script:Work } {
            param($Work)
            @(Get-FwsScanDirectory -Paths @((Join-Path $Work 'app/v*'), (Join-Path $Work 'none'), 'Q:\none\x*')).Count | Should -Be 2
            @(Get-FwsScanDirectory -Paths @((Join-Path $Work 'app')) -Keywords @('ODD') -KeywordRoots @($Work, $null)).Count | Should -Be 1
            # The order of the list stays, also when a later path is shorter.
            New-Item -ItemType Directory -Path (Join-Path $Work 'a long name/sub'), (Join-Path $Work 'zz') -Force | Out-Null
            $paths = @((Join-Path $Work 'a long name'), (Join-Path $Work 'zz'), (Join-Path $Work 'a long name/sub'))
            @(Get-FwsScanDirectory -Paths $paths | ForEach-Object { Split-Path $_ -Leaf }) -join ',' | Should -Be 'a long name,zz'
        }
    }
}

Describe 'tool scripts' {
    It '<Name> parses and is plain ASCII' -ForEach $allScripts {
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$errors)
        $errors | Should -BeNullOrEmpty
        [System.IO.File]::ReadAllBytes($Path) | Where-Object { $_ -gt 127 } | Should -BeNullOrEmpty
    }

    It '<Name> is in the launcher with its rule prefix' -ForEach $toolScripts {
        $prefix = [regex]::Match([System.IO.File]::ReadAllText($Path), "RulePrefix = '([^']+)'").Groups[1].Value
        $prefix | Should -Not -BeNullOrEmpty
        [System.IO.File]::ReadAllText((Join-Path $root 'FWS.ps1')) | Should -Match "\\$([regex]::Escape($Name))'; Prefix = '$([regex]::Escape($prefix))'"
    }
}
