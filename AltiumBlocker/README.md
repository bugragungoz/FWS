<h1 align="center">Altium Designer blocker</h1>
<p align="center"><b>Blocks Altium Designer selectively: part search, libraries and login keep working.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

License, telemetry and update servers are blocked. The servers for parts, libraries and login are left out on purpose. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `Altium\AD*` in both `Program Files`; `Altium` in `C:\ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Never blocked:** files with a text of `AllowedNames` in their name, such as `X2.exe`, `ComponentSearch` or `Login`.
- **Hosts file:** 11 domains for license, telemetry and updates.
- **Services:** lists the Altium services and offers to stop or disable the running ones.
- **Rule prefix:** `AltiumBlocker`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\AltiumBlocker\AltiumDesignerBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\AltiumBlocker\AltiumDesignerBlocker.ps1`
4. Undo: `.\AltiumBlocker\AltiumDesignerBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
