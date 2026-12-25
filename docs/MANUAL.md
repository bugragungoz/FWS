# FWS user manual

How to block a program, undo it and find out why something does not work. Installation is in the
[README](../README.md#installation).

[Türkçe kılavuz](MANUAL.tr.md)

**Contents**

1. [The list](#1-the-list)
2. [The four modes](#2-the-four-modes)
3. [What each tool blocks](#3-what-each-tool-blocks)
4. [Running without questions](#4-running-without-questions)
5. [Files the tools write](#5-files-the-tools-write)
6. [Limits](#6-limits)
7. [Troubleshooting](#7-troubleshooting)

## 1. The list

`.\FWS.ps1` shows every tool with the number of rules it has on this computer and starts the one you choose.
`.\FWS.ps1 -List` prints the list and ends. Each tool also starts on its own, for example
`.\MatlabBlocker\MatlabBlocker.ps1`.

PSIM has no menu and blocks at once. The tool for any other program works from its own menu only.

## 2. The four modes

| Mode | What it does |
|---|---|
| Block | Saves the current state, then adds the rules, hosts entries and IP rules. |
| DryRun | Shows what Block would do. |
| Unblock | Removes the rules and hosts entries of this tool and enables the services it disabled. |
| Rollback | Returns to the state before the last Block, from its backup. |

The tools ask you to type `I ACCEPT` first. Most of them also ask about a system restore point.

After an update of the program, run Block again: only what is new is added.

## 3. What each tool blocks

| Tool | Firewall | Domains | IP ranges | Stays reachable |
|---|---|---|---|---|
| [Adobe](../AdobeBlocker/README.md) | in + out | 28 | 3 | |
| [Altium Designer](../AltiumBlocker/README.md) | in + out | 11 | | part search, libraries, login |
| [ANSYS](../AnsysBlocker/README.md) | in + out | | | `127.0.0.1` |
| [Cadence, OrCAD, PSpice](../CadenceBlocker/README.md) | out | | | `127.0.0.1` |
| [MATLAB](../MatlabBlocker/README.md) | in + out | 42 | 3 | |
| [NI MultiSim](../MultiSimBlocker/README.md) | in + out | 29 | 2 | |
| [PLECS](../PlecsBlocker/README.md) | in + out | | | |
| [Proteus](../ProteusBlocker/README.md) | in + out | 51 | 3 | |
| [PSIM](../PsimBlocker/README.md) | in + out | | | |
| [SketchUp](../SketchUpBlocker/README.md) | in + out | 54 | | |
| [Any other program](../AppInternetBlocker/README.md) | in + out | | | file names you exclude |

The scanned folders are on the page of each tool.

## 4. Running without questions

```powershell
.\MatlabBlocker\MatlabBlocker.ps1 -Mode DryRun -Force
.\MatlabBlocker\MatlabBlocker.ps1 -Mode Block -Force
```

`-Force` asks nothing, keeps existing rules and leaves services alone. The exit code is 0 on success and 1 when
something failed or no program was found.

## 5. Files the tools write

- `<Tool>_Logs`: a log and a report of each run.
- `<Tool>_Backups`: the rules before each Block, for Rollback.
- `hosts.backup_<time>` beside the hosts file: a copy before each change.

## 6. Limits

- **Domains and IP ranges are blocked for the whole computer.** After blocking MATLAB, `mathworks.com` does not open in the
  browser either.
- **Blocking can break a license.** The domain lists include license and account servers. A subscription or network
  license that has to go online stops working until you unblock.
- **The rules need Windows Firewall.** The tools warn when it is off.
- **Backups from before version 2 cannot be restored,** because they do not name the programs. Unblock works.

### IP ranges

Owners in the public registries, looked up at the first address of each range in December 2026:

| Tool | Range | Registered to |
|---|---|---|
| Adobe | `130.248.0.0/16` | Adobe (the first part of the range) |
| Adobe | `192.150.0.0/16` | many owners, the first is Etheric Networks |
| Adobe | `193.104.215.0/24` | Adobe |
| MATLAB | `144.212.0.0/16` | MathWorks |
| MATLAB | `18.101.0.0/16` | Amazon data services, Spain |
| MATLAB | `199.115.0.0/16` | many owners, the first is Avista |
| MultiSim | `129.170.0.0/16` | Dartmouth College |
| MultiSim | `129.171.0.0/16` | University of Miami |
| Proteus | `195.8.215.0/24` | Dailymotion |
| Proteus | `213.249.225.0/24` | KCOM |
| Proteus | `82.132.0.0/16` | many owners, the first is CARNET |

## 7. Troubleshooting

- **A website stopped opening:** delete the domain from `Domains` or the range from `IPRanges` in the tool script, then
  unblock and block again. Unblock first if you want the site back at once.
- **Nothing was found:** the menu asks for a folder of your own. With `-Force` it does not ask.
- **The first scan takes minutes:** ANSYS, Cadence, PLECS and PSIM search all program folders for matching names.
- **"Running scripts is disabled":** run the `Set-ExecutionPolicy` line of the installation again. It counts for one window.
- **`FwsCore.psm1` not found:** the script was copied out of the folder. Unpack the whole zip.
