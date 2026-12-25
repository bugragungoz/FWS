<h1 align="center">MultiSim blocker</h1>
<p align="center"><b>Blocks NI MultiSim with firewall rules and the hosts file.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

It covers all National Instruments software in its folders, LabVIEW and the drivers included.

## Features

- **Folders:** `National Instruments` in both `Program Files`, `ProgramData`, `%LOCALAPPDATA%`, `%APPDATA%` and `C:\`; `C:\Multisim`.
- **Hosts file:** 29 domains, `ni.com` among them.
- **Services:** lists the NI services and does not change them.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\MultiSimBlocker\MultiSimBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\MultiSimBlocker\MultiSimBlocker.ps1`
4. Undo: `.\MultiSimBlocker\MultiSimBlocker.ps1 -Mode Unblock`
