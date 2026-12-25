# Stand-ins for the Windows-only commands, so that the tests also run on Linux and macOS.
# On Windows the tests use the real firewall instead.

$script:Rules = New-Object System.Collections.ArrayList

function New-NetFirewallRule {
    [CmdletBinding()]
    param($DisplayName, $Group, $Direction, $Program = 'Any', $Action, $Profile = 'Any', $Enabled, $RemoteAddress = 'Any')

    $rule = [pscustomobject]@{
        Name = [guid]::NewGuid().ToString(); DisplayName = $DisplayName; Group = $Group; Direction = $Direction
        Action = $Action; Profile = $Profile -join ', '; Enabled = $Enabled; Program = $Program; RemoteAddress = $RemoteAddress
    }
    [void]$script:Rules.Add($rule)
    $rule
}
function Get-NetFirewallRule { [CmdletBinding()] param() $script:Rules.ToArray() }
function Remove-NetFirewallRule {
    [CmdletBinding()] param($Name)
    $script:Rules = [System.Collections.ArrayList]@($script:Rules | Where-Object { $_.Name -ne $Name })
}
function Get-NetFirewallApplicationFilter { [CmdletBinding()] param() $script:Rules | ForEach-Object { [pscustomobject]@{ InstanceID = $_.Name; Program = $_.Program } } }
function Get-NetFirewallAddressFilter { [CmdletBinding()] param() $script:Rules | ForEach-Object { [pscustomobject]@{ InstanceID = $_.Name; RemoteAddress = $_.RemoteAddress } } }
function Get-NetFirewallProfile { [CmdletBinding()] param() [pscustomobject]@{ Name = 'Public'; Enabled = 'True' } }
function Get-Service { [CmdletBinding()] param() }

Export-ModuleMember -Function *
