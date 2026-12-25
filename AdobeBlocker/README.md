<h1 align="center">Adobe blocker</h1>
<p align="center"><b>Blocks Adobe applications with firewall rules, the hosts file and IP ranges.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

Creative Cloud sign-in, activation and content servers stop working.

## Features

- **Folders:** `Adobe` and `Common Files\Adobe` in both `Program Files`; `Adobe` in `C:\ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Hosts file:** 28 domains for activation, account, telemetry and content.
- **IP rules:** 3 ranges of Adobe, for the whole computer.
- **Services:** lists the Adobe services and offers to stop or disable the running ones.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\AdobeBlocker\AdobeBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\AdobeBlocker\AdobeBlocker.ps1`
4. Undo: `.\AdobeBlocker\AdobeBlocker.ps1 -Mode Unblock`
