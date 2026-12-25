<h1 align="center">{Program} blocker</h1>
<p align="center"><b>{What it blocks, in one sentence.}</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

{What stops working, and for which version it was written.}

## Features

- **Folders:** `{folder}`.
- **Search by name:** {the words, or leave the line out}.
- **Never blocked:** {exceptions, or leave the line out}.
- **Hosts file:** {number} domains, `{the main one}` among them.
- **IP rules:** {number} ranges of the vendor, for the whole computer.
- **Services:** {listed only, or stopped on request}.

## Installation

1. Follow the [installation of FWS](../README.md#installation).
2. Look at what would be blocked: `.\{Tool}Blocker\{Tool}Blocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\{Tool}Blocker\{Tool}Blocker.ps1`
4. Undo: `.\{Tool}Blocker\{Tool}Blocker.ps1 -Mode Unblock`
