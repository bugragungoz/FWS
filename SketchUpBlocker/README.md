<h1 align="center">SketchUp blocker</h1>
<p align="center"><b>Blocks SketchUp completely with firewall rules and the hosts file.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

Extension Warehouse, 3D Warehouse and Trimble Connect stop working.

## Features

- **Folders:** every folder in `SketchUp` in both `Program Files`; `SketchUp` in `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Hosts file:** 54 domains, `sketchup.com` and `trimble.com` among them.
- **Services:** lists the SketchUp and Trimble services and offers to stop or disable the running ones.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\SketchUpBlocker\SketchUpBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\SketchUpBlocker\SketchUpBlocker.ps1`
4. Undo: `.\SketchUpBlocker\SketchUpBlocker.ps1 -Mode Unblock`
