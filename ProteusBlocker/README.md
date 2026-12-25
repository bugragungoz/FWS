<h1 align="center">Proteus blocker</h1>
<p align="center"><b>Blocks Proteus with firewall rules and the hosts file.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

`labcenter.com` stops opening, in the browser too.

## Features

- **Folders:** `Labcenter Electronics` in both `Program Files`, `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`; `Proteus\Proteus*` in `C:\` and both `Program Files`.
- **Hosts file:** 51 domains, `labcenter.com` among them.
- **Services:** lists the Proteus services and offers to stop or disable the running ones.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\ProteusBlocker\ProteusBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\ProteusBlocker\ProteusBlocker.ps1`
4. Undo: `.\ProteusBlocker\ProteusBlocker.ps1 -Mode Unblock`
