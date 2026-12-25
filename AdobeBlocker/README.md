<h1 align="center">Adobe blocker</h1>
<p align="center"><b>Blocks Adobe applications with firewall rules, the hosts file and IP ranges.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

Creative Cloud sign-in, activation and content servers stop working. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `Adobe` and `Common Files\Adobe` in both `Program Files`; `Adobe` in `C:\ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Hosts file:** 28 domains for activation, account, telemetry and content.
- **IP rules:** 3 [IP ranges](../docs/MANUAL.md#ip-ranges), for the whole computer.
- **Services:** lists the Adobe services and offers to stop or disable the running ones.
- **Rule prefix:** `AdobeBlocker`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\AdobeBlocker\AdobeBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\AdobeBlocker\AdobeBlocker.ps1`
4. Undo: `.\AdobeBlocker\AdobeBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
