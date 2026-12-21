# Communicator Cleaner

A PowerShell script that **completely removes the Communicator softphone / UC client** from a
Windows PC, so it can be reinstalled from a clean state when something has gone wrong.

The official uninstaller only removes the program folder and the current user's settings. It leaves
behind profile data, shortcuts, a virtual fax printer, firewall rules and broken `tel:` / `sip:` /
`callto:` link handlers. This script runs the official uninstaller and then finds and removes
everything it leaves behind, for every user on the machine.

> **Communicator Next is not touched.** It is a separate product and is deliberately excluded.

## Usage

Run from PowerShell. You do not need to start it as administrator, because it asks for elevation itself.

```powershell
# Preview what would be removed (changes nothing; works without admin)
.\Remove-Communicator.ps1 -DryRun

# Uninstall and clean up, asking before each category
.\Remove-Communicator.ps1

# Uninstall and clean up everything without prompts
.\Remove-Communicator.ps1 -Force
```

If script execution is blocked by policy:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Remove-Communicator.ps1
```

### Parameters

| Parameter | Description |
|---|---|
| `-DryRun` | Scan and report only. Nothing is closed, uninstalled or removed. Without admin rights only the current user is scanned. |
| `-Force` | Remove every category without prompting. |
| `-SkipUninstaller` | Do not run the official uninstaller; only clean up leftovers. |
| `-CurrentUserOnly` | Only clean the profile of the user running the script. |
| `-SilentUninstall` | Pass `/S` to the official uninstaller. Experimental and not yet verified. |
| `-LogDir <path>` | Where to save the log. Default: `%ProgramData%\CommunicatorCleaner\Logs`. |

## What it does

1. **Closes Communicator** if it is running.
2. **Runs the official uninstaller** if Communicator is installed, and waits for it to finish.
3. **Scans** the machine and every user profile (users who are not logged in are included; their
   registry hives are loaded temporarily).
4. **Lists the leftovers by category and asks `[y/N]` for each one**, then removes the ones you
   approve, checks the result and prints a summary.

### What gets cleaned

| Category | Items |
|---|---|
| Program files and shortcuts | `Program Files\Communicator`, Start Menu folder, Public/user Desktop, Quick Launch and taskbar shortcuts, orphaned Programs and Features entries |
| User data | `%USERPROFILE%\gloCOM3` (contacts, chat history, call/SMS/CRM databases, avatars, logs), `%LOCALAPPDATA%\gloCOM`, `%APPDATA%\gloCOM`, `Documents\Communicator-Downloads`, crash dumps, headset log |
| Settings and saved logins | `HKCU\Software\Bicom Systems\gloCOM` (includes the saved login), `HKLM\SOFTWARE\Bicom Systems\gloCOM` |
| Link handlers | `glocom:` and `commsware:` handlers; `tel:`, `sip:` and `callto:` handlers **only where they point to Communicator**; `Clients\Internet Call\Communicator`; `RegisteredApplications` entries |
| Fax printer | `Communicator Fax` printer, `CommunicatorFax:` port, `glocom3` print monitor, `glocom3_fax.dll` (the print spooler is restarted briefly), and its printer driver **only if no other printer uses it** |
| Firewall | Inbound rules for `Communicator.exe` |
| Usage traces | Microphone/camera/location permission records, tray icon settings, compatibility records, taskbar/Start usage entries |

### Safety

- Nothing is removed without a `y`, unless you pass `-Force`.
- `-DryRun` shows exactly what would happen.
- Shared protocol handlers (`tel:`, `sip:`, `callto:`) are only changed when they point to Communicator.
- Shortcuts are only removed if they point to Communicator.
- Program folders are only removed if they contain Communicator files.
- Profile roots, Documents, Desktop, AppData and system folders can never be deleted.
- Registry hives the script loaded are always unloaded again, even on error.
- Everything is logged to `%ProgramData%\CommunicatorCleaner\Logs`.

> **Warning:** removing *User data* deletes local chat history, contacts cache and anything in
> `Communicator-Downloads`. This cannot be undone.

## Requirements

- Windows 10 or 11
- Windows PowerShell 5.1 (built in) or PowerShell 7+
- Administrator rights for a real clean-up (the script requests them)

## How the footprint was determined

The cleaned locations come from comparing full snapshots of the file system, registry, services,
scheduled tasks, firewall rules, printers and certificates at four points: before install, after
install and first sign-in, after an in-app update, and after the official uninstaller. Tested with
Communicator 7.4.0.4 (updated to 7.6.2).
