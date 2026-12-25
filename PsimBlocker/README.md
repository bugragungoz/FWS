<h1 align="center">PSIM blocker</h1>
<p align="center"><b>Blocks Altair PSIM at once, without a menu.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

It covers all Altair software in its folders, not only PSIM. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `Altair` in `C:\`, `D:\`, their `Program Files`, `ProgramData`, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Search by name:** folders with `altair` or `psim` in their name, at any depth in the `Program Files` and `ProgramData` of both drives, `%LOCALAPPDATA%` and `%APPDATA%`.
- **Fresh rules:** each run replaces those of the last one, so programs that are gone keep no rule.
- **Rule prefix:** `Altair_PSIM_Privacy_Block`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\PsimBlocker\PSIMBlocker.ps1 -Mode DryRun`
3. Block: `.\PsimBlocker\PSIMBlocker.ps1`
4. Undo: `.\PsimBlocker\PSIMBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
