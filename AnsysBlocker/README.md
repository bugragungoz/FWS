<h1 align="center">ANSYS blocker</h1>
<p align="center"><b>Blocks ANSYS, but leaves a license server on the same computer reachable.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

Written for Electronics Suite 2024 R1. A license server on another computer is blocked. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `AnsysEM` and `ANSYS Inc` in `C:\`, both `Program Files`, `D:\` and `D:\Program Files`; `Ansys` and `ANSYS Inc` in `C:\ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Search by name:** folders with `ANSYS`, `HFSS`, `Maxwell` or `Q3D` in their name, at any depth in both `Program Files`, `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`. `Maxwell` can match other programs, so check the dry run.
- **Stays open:** `127.0.0.1`, for the license server `1055@localhost`.
- **Rule prefix:** `App Internet Blocker - ANSYS`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\AnsysBlocker\ANSYSBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\AnsysBlocker\ANSYSBlocker.ps1`
4. Undo: `.\AnsysBlocker\ANSYSBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
