# Changelog

## 2.0.0 (not released)

Rules and hosts entries made by the older scripts keep their names, so the new ones recognize and remove them.

### Fixed

- **Rollback** removed the current rules and then restored none (Adobe, Altium, MATLAB, Proteus, SketchUp),
  because the backup did not hold the programs. In MultiSim it restored the IP rules without their address,
  as rules that block every program and every address.
- **Rollback after the first block** found no backup. It now returns to a computer without rules.
- **Unblock** copied back the newest `hosts.backup_*`, whichever tool had written it. It could drop the entries of
  another tool, undo later changes of the user, or bring its own entries back after a second block. It now
  removes only the entries of its own tool and leaves the rest byte for byte.
- **Programs with the same file name** in different folders: only the first got a rule, the others were
  reported as blocked. MATLAB has two `matlab.exe`, for example.
- **IP ranges that do not belong to the vendor** are no longer blocked: both of MultiSim, all three of Proteus and two of
  MATLAB. They belong to universities, Dailymotion, Amazon and others, whose sites could stop opening. Adobe keeps only its
  own part of `192.150.0.0/16`. Block removes the rules of these ranges when an older version made them.
- A domain counted as blocked when its name was part of another entry or of a comment.
- Altium and SketchUp never asked for a custom folder when they found nothing.
- Folders with `[` or `]` in their name were not scanned.
- Cadence looked for `cdssetup` in the folder of one fixed user name.
- General tool: an answer that is not a number no longer ends the script; a path in quotes is accepted.

### Added

- `FWS.ps1`, one menu for all tools with their rule counts.
- `-Mode` and `-Force` for every program tool. PSIM gets dry run, unblock and rollback, and still blocks at once
  without parameters.
- Unblock enables the services again that the tool had disabled.
- A warning when Windows Firewall is off.
- Tests, and CI on Windows with Windows PowerShell 5.1 and PowerShell 7.

### Changed

- The code of the ten program tools is one shared module, `_shared/FwsCore.psm1`. A single script no longer runs
  without it. Paths, domains and exceptions are unchanged.
- The exit code is 1 when no program was found.
- One license and one `.gitignore` for the repository.
- READMEs in one layout, with a user manual in English and Turkish.

## 1.0.0

The separate scripts, collected in one repository.
