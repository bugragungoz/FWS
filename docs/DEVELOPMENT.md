# Code, tests and new tools

## Layout

| Part | What |
|---|---|
| `FWS.ps1` | The list of tools. |
| `_shared/FwsCore.psm1` | Everything that touches the system: scan, rules, hosts file, services, backups. |
| `<Tool>/<Tool>.ps1` | The settings of one tool: paths, domains, exceptions. |
| `AppInternetBlocker/` | The tool for any program. It has its own menu and takes the rule functions from the engine. |
| `_templates/` | Starting point for a new tool. |
| `tests/` | Unit tests with a fake firewall, and `EndToEnd.ps1` for the real one. |

## A new tool

1. Copy `_templates/SCRIPT_TEMPLATE.ps1` to `<Tool>Blocker/<Tool>Blocker.ps1`. Every setting is explained in it.
2. Copy `_templates/README_TEMPLATE.md` to `<Tool>Blocker/README.md`.
3. Add the tool to `FWS.ps1`, to `tests/EndToEnd.ps1` and to the workflow, to both main READMEs and both manuals.

Rule prefixes and hosts labels are how Unblock finds its own entries. Do not change them once a tool is in use.
Scripts stay plain ASCII, because Windows PowerShell 5.1 misreads other files without a BOM.

## Tests

```powershell
Invoke-Pester ./tests                                                    # Pester 5
Invoke-ScriptAnalyzer . -Recurse -Settings ./PSScriptAnalyzerSettings.psd1
```

`tests/EndToEnd.ps1` writes to `C:\Program Files`, the firewall and the hosts file, so it only starts in CI. The workflow
runs it with Windows PowerShell 5.1 and PowerShell 7. `-Baseline <folder>` runs an older version of the scripts first
and compares the rules and hosts entries.

The programs in these tests are placeholder files. Not tested: the real programs, their licenses, and whether an
installed program finds a way around the rules.

## Pictures

The pictures and the GIF in `docs/` are drawn from the recorded output of the scripts on a Windows CI machine with
placeholder programs. Those in `AppInternetBlocker/images/` are screenshots of version 1.
