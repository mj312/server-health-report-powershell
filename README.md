# Server Health Report (PowerShell)

A lightweight, dependency-free PowerShell health report for Windows servers.
It reads a server list, collects disk / RAM / CPU / uptime / patching data over
WMI, and writes a single self-contained HTML file that is safe to use as an
Outlook email body.

The repository also contains an optional "remote site" script that collects the
same data in a second network, uploads two HTML fragments over SFTP, and lets the
main script merge them into one consolidated report.

## Features

- Server list driven (`ServerList.csv`), no hard-coded hostnames
- Disk free %, RAM free % and uptime thresholds with green / amber / red pills
- CPU socket/core count, average load, OS caption, last boot time
- Last patching information (`Win32_ReliabilityRecords` with `Get-HotFix` fallback)
- Outlook-safe HTML: table layout + inline styles, no external CSS/JS/images
- Optional extras you can delete if not needed:
  - PI-SAP interface directory check
  - PI backup log check
  - NTP time offset summary (`w32tm /monitor`)
- Remote-site mode: fragment generation + SFTP upload + merge
- Fails soft: an unreachable server becomes a red "Communication Error" card
  instead of aborting the whole report

## Requirements

- **Windows PowerShell 5.1** (the scripts use `Get-WmiObject`; PowerShell 7 is
  not supported)
- WMI/DCOM access to the target servers (typically a domain admin or a delegated
  WMI account)
- Optional: [Bitvise SSH Client](https://www.bitvise.com/ssh-client) when using
  SFTP upload

## Repository layout

```
HealthReport-Main.ps1      Main report generator (single site, or merge remote site)
HealthReport-Remote.ps1    Remote site collector + SFTP upload (optional)
ServerList.example.csv     Example inventory (copy to ServerList.csv)
samples/                   Static example reports for preview
```

## Quick start

1. Copy the example inventory:

   ```powershell
   Copy-Item .\ServerList.example.csv .\ServerList.csv
   ```

   `ServerList.csv` has **no header row**. Each line is `Server,Description`:

   ```text
   SERVER01,Primary application server
   SERVER02,Database server
   ```

2. Open `HealthReport-Main.ps1` and edit the **USER CONFIGURATION** block:

   | Variable | Purpose |
   |---|---|
   | `$ReportTitle` | Report and email title |
   | `$EmailTo` / `$EmailCC` / `$EmailFrom` | Recipients and sender |
   | `$SMTPServer` | SMTP relay |
   | `$EmailAttachment` | `Yes` / `No` |
   | `$BGColorTbl` / `$BGColorGood` / `$BGColorWarn` / `$BGColorCrit` | Palette |
   | `$UptimeDayMax` / `$RAMFree` / `$Warning` / `$Critical` | Thresholds |

3. Run it from Windows PowerShell:

   ```powershell
   powershell.exe -ExecutionPolicy Bypass -File .\HealthReport-Main.ps1
   ```

4. Open `ServerHealthReport.html` in a browser, or check the email that was sent.

## Two-site mode

```text
Site A (main)                          Site B (remote)
┌──────────────────────────┐           ┌──────────────────────────┐
│ HealthReport-Main.ps1    │           │ HealthReport-Remote.ps1  │
│  - local servers         │  SFTP     │  - remote servers        │
│  - merge fragments  ◄────┼───────────┤  - RemoteSite_Overview   │
│  - final HTML + email    │           │  - RemoteSite_Status     │
└──────────────────────────┘           └──────────────────────────┘
```

- `HealthReport-Remote.ps1` writes `RemoteSite_Overview.html` and
  `RemoteSite_Status.html` (plain fragments, no `<html>` wrapper) and uploads
  them with the configured SFTP profile.
- `HealthReport-Main.ps1` looks for those two files in its own folder. If they
  are missing or older than 24 hours, it adds a red "Remote site report
  unavailable" row and continues instead of failing.
- Keep the SFTP profile (`*.tlp`) and `sftpCommand.txt` out of version control;
  they are already listed in `.gitignore`.

## Output

| File | Content |
|---|---|
| `ServerHealthReport.html` | Full merged report (email body / attachment) |
| `ServerHealthReport1.html` | Overview section only |
| `ServerHealthReport2.html` | Per-server detail section only |
| `RemoteSite_Overview.html` | Remote site alert rows (fragment) |
| `RemoteSite_Status.html` | Remote site server cards (fragment) |

## Security notes

This repository intentionally contains **no** internal hostnames, IP addresses,
email addresses or credentials. Before publishing your own fork:

- Keep real values only in untracked local files (`ServerList.csv`, `*.tlp`,
  `sftpCommand.txt`)
- Do not put SMTP credentials in the script; use an authenticated relay or a
  local pickup directory
- Scrub any company or site identifiers from report titles and comments

## Customization tips

- Colors live in the four `$BGColor*` variables plus the `$Css` block near the
  top of each script.
- To drop the optional PI / NTP checks, delete the corresponding blocks in the
  `#region` sections; the rest of the report is independent.
- The report uses inline styles only. Keep it that way if you need it to render
  inside Outlook.

## License

MIT. See [LICENSE](LICENSE).
