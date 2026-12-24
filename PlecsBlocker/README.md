<h1 align="center">PLECS blocker</h1>
<p align="center"><b>Blocks Plexim PLECS completely.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

It has no exceptions: it is made for a local license file, not for a network license. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `Plexim` in both `Program Files`, `ProgramData` and `%LOCALAPPDATA%`.
- **Search by name:** folders with `Plexim` or `PLECS` in their name, at any depth in both `Program Files`, `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Rule prefix:** `App Internet Blocker - PLECS`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\PlecsBlocker\PLECSBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\PlecsBlocker\PLECSBlocker.ps1`
4. Undo: `.\PlecsBlocker\PLECSBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
