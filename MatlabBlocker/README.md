<h1 align="center">MATLAB blocker</h1>
<p align="center"><b>Blocks every installed MATLAB release with firewall rules, the hosts file and IP ranges.</b></p>

<p align="center"><a href="../README.md">All tools</a> · <a href="../docs/MANUAL.md">User manual</a> · <a href="../CHANGELOG.md">Changes</a></p>

The documentation and Add-On downloads on `mathworks.com` stop opening, in the browser too. Not tested with the real program yet, only with placeholder files.

## Features

- **Folders:** `C:\Program Files\MATLAB\R*`, `C:\Program Files (x86)\MATLAB`, `C:\ProgramData\MATLAB`, `%LOCALAPPDATA%\MATLAB` and `%APPDATA%\MathWorks`.
- **Hosts file:** 42 domains, `mathworks.com` among them.
- **IP rules:** 3 [IP ranges](../docs/MANUAL.md#ip-ranges), for the whole computer.
- **Services:** lists the MATLAB services and offers to stop or disable the running ones.
- **Rule prefix:** `MatlabBlocker`.

## Installation

1. Follow the [installation of FWS](../README.md#installation). The script needs the whole folder.
2. Look at what would be blocked: `.\MatlabBlocker\MatlabBlocker.ps1 -Mode DryRun`
3. Open the menu to block: `.\MatlabBlocker\MatlabBlocker.ps1`
4. Undo: `.\MatlabBlocker\MatlabBlocker.ps1 -Mode Unblock`

## License

[MIT](../LICENSE)
