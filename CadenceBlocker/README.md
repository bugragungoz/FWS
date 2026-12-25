<h1 align="center">Cadence blocker</h1>
<p align="center"><b>Blocks Cadence, OrCAD and PSpice, but leaves a license server on the same computer reachable.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

Written for SPB 24.1. Only outbound traffic is blocked. A license server on another computer is blocked too.

## Features

- **Folders:** `C:\Cadence\SPB_24.1` and `%USERPROFILE%\cdssetup`.
- **Search by name:** folders with `Cadence`, `OrCAD` or `PSpice` in their name, at any depth in both `Program Files`, `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Stays open:** `127.0.0.1`, for the license server on port 5280.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\CadenceBlocker\CadenceBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\CadenceBlocker\CadenceBlocker.ps1`
4. Undo: `.\CadenceBlocker\CadenceBlocker.ps1 -Mode Unblock`
