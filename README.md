> [!WARNING]
> **Version 2 has not been tested with the real programs yet.** It has passed its automated tests on Windows, with
> placeholder files instead of Adobe, MATLAB and the others. Start with the dry run, which changes nothing, and check
> after blocking that the features you need still work. If something does not work, use Unblock and open an issue.

<p align="center">
  <img src="assets/icon.svg" width="96" alt="FWS logo: a green arrow stopped by a wall">
</p>

<h1 align="center">FWS</h1>
<p align="center"><b>Firewall scripts for Windows</b> - keep a program on your computer off the internet, and undo it cleanly.</p>

<p align="center">
  <b>English</b> |
  <a href="README.tr.md">Türkçe</a>
</p>

<p align="center"><a href="https://github.com/bugragungoz/FWS/archive/refs/heads/main.zip"><b>Download</b></a> · <a href="docs/MANUAL.md">User manual</a> · <a href="CHANGELOG.md">Changes</a></p>

![FWS: the list of tools, with rules for Altium Designer and MATLAB](docs/screenshot-launcher.png)

FWS finds the `.exe` files of a program and blocks them in Windows Firewall, against telemetry, background updates and
other traffic you did not ask for. It has settings for ten engineering and design programs and one tool for everything
else. It runs on Windows 10 and 11, and only while Windows Firewall is on.

## Features

- **Ten ready tools:** [Adobe](AdobeBlocker/README.md), [Altium Designer](AltiumBlocker/README.md), [ANSYS](AnsysBlocker/README.md), [Cadence](CadenceBlocker/README.md), [MATLAB](MatlabBlocker/README.md), [MultiSim](MultiSimBlocker/README.md), [PLECS](PlecsBlocker/README.md), [Proteus](ProteusBlocker/README.md), [PSIM](PsimBlocker/README.md) and [SketchUp](SketchUpBlocker/README.md).
- **Any other program:** [one tool](AppInternetBlocker/README.md) that blocks the folder you choose.
- **Dry run:** lists what would be blocked and changes nothing.
- **Unblock:** removes only what the tool added; your own hosts entries stay.
- **Rollback:** returns to the state before the last block, from its backup.
- **Exceptions:** Altium keeps its part search and login; ANSYS and Cadence reach a license server on the same computer.
- **Several versions at once:** every installed release is found, also when the file names are the same.
- **Hosts file and IP ranges:** used by some tools, for the whole computer; [what that means](docs/MANUAL.md#6-limits).
- **Without questions:** `-Mode` and `-Force` run a tool from another script.

![Blocking MATLAB from the list, up to its 22 rules](docs/demo-block.gif)

| Dry run: what stays open and what is blocked | Unblock: rules and hosts entries are gone |
|---|---|
| ![Dry run of the Altium tool](docs/screenshot-dry-run.png) | ![Unblock of the MATLAB tool](docs/screenshot-unblock.png) |

## Installation

1. [Download](https://github.com/bugragungoz/FWS/archive/refs/heads/main.zip) the zip and unpack the **whole folder**. A single script does not run on its own.
2. Open PowerShell **as administrator** in that folder. Windows PowerShell 5.1, which is part of Windows, is enough.
3. Allow scripts for this window only: `Set-ExecutionPolicy Bypass -Scope Process -Force`
4. Start the list with `.\FWS.ps1`, choose a program and begin with the dry run.

## How it was made

The first versions were written with Claude Sonnet 4.5 and Gemini 2.5 Pro, the shared engine and the tests with Claude
Code. Some of the blocked IP ranges belong to
[someone else](docs/MANUAL.md#ip-ranges). For legal use on your own computer, not for getting around software licenses.
Not affiliated with the vendors named here.

## License

[MIT](LICENSE)
