<h1 align="center">Blocker for any program</h1>
<p align="center"><b>Blocks the programs in a folder you choose, and removes the rules again.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

For everything that has no tool of its own. Version 1 was tried with PuTTY, as the pictures show; version 2 only with placeholder files.

## Features

- **A whole folder:** every program in it and its subfolders gets an inbound and an outbound rule.
- **Exceptions:** leave files out by a word in the name or by the exact name.
- **Remove:** all rules of this tool, or those of one program.
- **Restore point:** can create a system restore point first, if System Restore is on.
- **Log:** `AppBlocker.log` next to the script.
- **Rule prefix:** `AppBlocker Rule -` and the name you gave.
- **Limit:** Windows Firewall blocks programs, so rules for other file types than `*.exe` have no effect.

![Entering the folder of PuTTY](images/5-entering-directory-path.png)

| PuTTY after blocking | Removing its rules |
|---|---|
| ![PuTTY reports a network error](images/7-checking-rules.png) | ![Two rules removed from the menu](images/9-removed-rules.png) |

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Start the menu: `.\AppInternetBlocker\AppIntBlockerEnhanced.ps1`
3. Choose `1`, then enter a name and the folder of the program.
4. Undo: choose `2`, then `A` for all rules or `S` for one program.

## License

[MIT](../LICENSE)
