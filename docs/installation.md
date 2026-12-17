# Installation

Fromly works with Classic Outlook for Windows (Outlook 2021, Outlook 2024, Microsoft 365 Apps). It does not work with New Outlook, Outlook for Mac or Outlook on the web.

If the Outlook window has a "Try the new Outlook" switch in the top right and it is turned on, switch back to Classic Outlook first.

## Install with the setup program

1. Open the Releases page of this repository and download `Fromly-Setup-<version>.exe` from the newest release.
2. Close Outlook completely. If it is still running, setup shows a message with Retry and Cancel. Close Outlook, then click Retry.
3. Double-click the downloaded file.
4. Windows SmartScreen may show "Windows protected your PC". Fromly is not code-signed yet, so Windows does not know the publisher. Click "More info", then "Run anyway". Each release page lists SHA-256 checksums in `SHA256SUMS.txt` if you want to verify the download.
5. Follow the setup wizard. It does not ask for an install folder and does not need administrator rights. Files go to `%LOCALAPPDATA%\Programs\Fromly`.
6. Start Outlook.

Installing a newer version over an older one works the same way. Close Outlook first.

## Check that the add-in is active

1. In Outlook, open File, then Options, then Add-ins.
2. At the bottom, next to "Manage", select "COM Add-ins" and click Go.
3. The list should contain "Fromly" with the box ticked.

You can also open a new mail and look for the "Default sender" button on the Options tab.

## Manual install for administrators

Use this when you cannot run an installer. The zip file on the release page, `Fromly-<version>.zip`, contains `Fromly.dll` and `Install.ps1`.

1. Download the zip and extract it. `Fromly.dll` and `Install.ps1` must stay in the same folder.
2. Close Outlook.
3. Open PowerShell in that folder and run:

```
.\Install.ps1 install
```

The script copies the DLL to `%LOCALAPPDATA%\Programs\Fromly` and registers it for the current user. It needs no administrator rights. If script execution is blocked, start it with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install.ps1 install`.

Other commands:

| Command | What it does |
|---------|--------------|
| `.\Install.ps1 status` | Shows the installed DLL, the add-in key and the COM class registration. |
| `.\Install.ps1 uninstall` | Removes the registration and deletes the installed files. |
| `.\Install.ps1 register` | Registers the DLL next to the script, in place, without copying it. |
| `.\Install.ps1 unregister` | Removes the registration only. |
| `.\Install.ps1 --help` | Prints the usage text. |

Add `--dry-run` to `install`, `uninstall`, `register` or `unregister` to print the steps without changing anything.

`install` and `uninstall` refuse to run while Outlook is open.

## Troubleshooting

### The button is missing, or Fromly is not in the add-in list

- Check which Windows user you are logged in as. The installation is per user, so it is invisible to other Windows accounts on the same PC.
- Run `.\Install.ps1 status`. The add-in key should show `LoadBehavior=3`.
- Look at `%LOCALAPPDATA%\Fromly\addin.log`. A line starting with "Loaded" shows that Outlook started the add-in.

### Outlook disabled the add-in

After a crash or a very slow start, Outlook can disable an add-in. Open File, then Info. If there is a "Slow and Disabled Add-ins" button, click it, select Fromly and enable it. Under File, Options, Add-ins, select "Disabled Items" next to "Manage", click Go, select Fromly and click Enable. Restart Outlook.

### Outlook runs as administrator

An Outlook started with "Run as administrator" does not see add-ins registered for a normal user. Start Outlook normally.

### Files and logs

| File | Content |
|------|---------|
| `%LOCALAPPDATA%\Fromly\addin.log` | Log of the add-in. When it passes 1 MB, the old file is kept as `addin.log.1`. |
| `%LOCALAPPDATA%\Fromly\diagnostics-*.txt` | Reports written by the Diagnostics button. |
| `%APPDATA%\Fromly\settings.json` | Your choices, stored per Outlook profile. If the file is broken, Fromly starts with empty settings. |
| `%LOCALAPPDATA%\Programs\Fromly` | The installed program files. |

### The sender is not set

- Open the dialog and check that a sender is selected and saved.
- Replies and forwards are skipped unless "Also apply to replies and forwards" is ticked.
- A mail that already has a sender other than your default account is left alone.
- Selecting a shared mailbox only preselects it. Sending still needs the Send As or Send on Behalf permission.
- The log has one line per new mail with the decision and the rule behind it, for example `NewInspector: Skip (reply or forward, option off)`. When the sender was set, two more lines show the sender fields right after setting them and after the From field was redrawn.

### Shared mailboxes are missing, or Outlook shows an error about a data file

Click Diagnostics in the "Default sender" dialog and choose a report. Fromly writes it to `%LOCALAPPDATA%\Fromly\diagnostics-<date>-<time>.txt` and opens it. It lists every account and store in the profile, the mailbox owner of each Exchange mailbox, the shared mailboxes Exchange reports through autodiscover and the addresses stored in the Outlook profile. Stores that are not Exchange mailboxes are not opened.

Each line is written as soon as it is read. If Outlook shows a message while the report runs, open the file before you close the message: its last line shows which call caused it.

There are two reports:

- **Anonymized report (to share):** names, addresses, host names and file paths are replaced by placeholders such as `name1`, `user2@domain1.example` and `C:\...\file1.pst`. The same value always gets the same placeholder, so the report still shows which mailboxes belong together. Glance over it before you send it: free text that Outlook returns may still hold a name Fromly does not know about.
- **Full report:** the real values, for your own troubleshooting. It contains mailbox names and addresses.

If Outlook says a `.pst` file cannot be found when it starts, the profile still lists a data file that was moved or deleted. Outlook shows this itself, also without Fromly. Remove the entry under File > Account Settings > Account Settings > Data Files, or point it to the file's new place.

## Uninstall

With the setup program: close Outlook, open Windows Settings, go to Apps, select "Fromly for Outlook" and click Uninstall. It asks whether to delete your settings, log and diagnostics reports too; a silent uninstall (`/VERYSILENT`) keeps them.

With the script: run `.\Install.ps1 uninstall`.

Both ways keep `%APPDATA%\Fromly\settings.json` and the log. Delete `%APPDATA%\Fromly` and `%LOCALAPPDATA%\Fromly` to remove them.
