# Print file in folder

Automatically print files found in a regular folder (local path or UNC share).
Intended to be run by a scheduled task. On each run the script prints the
relevant files, tracks what it printed, and sends a report e-mail that includes
the print history of the last 60 days.

This is a standalone adaptation of the original "print the newest file in a
SharePoint document library" script set. It has **no dependency on internal
`Toolbox.*` modules**.

## Files

| File | Role |
| --- | --- |
| `Main.ps1` | Orchestrator. Reads the config, decides which files to print, calls the worker per file, tracks history, writes logs and sends the report e-mail. |
| `Print file.ps1` | Worker. Prints **one** file to the printer over a raw TCP socket. |
| `Main.Tests.ps1` | Pester tests for `Main.ps1`. |
| `Example.json` | Annotated example configuration (`?` block documents every field). |

> The worker is referenced as `Print file.ps1` (with a space), matching the
> deployed name used by the original script set.

## Requirements

- **PowerShell 7+** (both scripts declare `#Requires -Version 7`).
- **ImportExcel** module – used to write the per-run `… - log.xlsx`.
- **MailKit** and **MimeKit** assemblies – used to send e-mail. Install with:
  ```powershell
  Install-Package -Name 'MailKit' -Source 'https://www.nuget.org/api/v2' -Scope 'AllUsers' -SkipDependencies
  Install-Package -Name 'MimeKit' -Source 'https://www.nuget.org/api/v2' -Scope 'AllUsers' -SkipDependencies
  ```
  Point `Settings.SendMail.AssemblyPath.MailKit` / `.MimeKit` at the resulting
  `.dll` files.

## Running it

```powershell
.\Main.ps1 -ConfigurationJsonFile 'C:\path\to\config.json'
```

Only `-ConfigurationJsonFile` is required. `ScriptName` and everything else come from the
configuration file. An optional `-ScriptPath` hashtable lets you override the
location of the worker script (defaults to `Print file.ps1` next to `Main.ps1`).

## Configuration

See `Example.json`; the `?` block documents every field inline. Top-level shape:

```jsonc
{
  "PrintFile": {
    "Folder":  "\\\\server\\share\\PrintQueue", // local or UNC
    "Printer": { "Name": "BELPRLIXH609", "Port": 9100 },
    "When":    "OnlyWhenNotPrinted"             // or "Always"
  },
  "Settings": {
    "ScriptName":  "Print file in folder",
    "SendMail":    { /* From, To/Bcc, Subject, Body, Smtp{…}, AssemblyPath{…} */ },
    "SaveLogFiles":  { "Detailed": true, "Where": { "Folder": "…" }, "DeleteLogsAfterDays": 30 },
    "SaveInEventLog": { "Save": true, "LogName": "Scripts" }
  }
}
```

### `PrintFile.When`

- **`OnlyWhenNotPrinted`** – prints every file in the folder that is **not yet
  in the print history**. A file is considered "already printed" when both its
  full path **and** its creation time match a history entry (so a same-named
  file recreated later is treated as new and printed again).
- **`Always`** – prints **every** file in the folder on each run, regardless of
  history.

### `SendMail.When`

Controls whether the report e-mail is sent at the end of a run:

- **`OnError`** – only when an error occurred.
- **`OnErrorOrAction`** – when file(s) were printed **or** errors occurred.
- **`Always`** – always, regardless of success or failure.
- **`Never`** – never (also suppresses failure e-mails).

The `… - Mail.html` log is written to disk on every run regardless of this
setting; only the actual sending is gated.

### Environment variables (`ENV:`)

Any field marked *"Supports environment variables"* in `Example.json` can hold
either a literal value or an `ENV:`-prefixed reference, resolved at runtime via
`Get-StringValueHC`. For example `"Password": "ENV:SMTP_PASSWORD"` reads the
value from the `SMTP_PASSWORD` environment variable, keeping secrets out of the
config file.

## Print history & de-duplication

A JSON file `"<ScriptName> - PrintHistory.json"` is kept in the log folder. It
holds **one record per run**:

```jsonc
[
  {
    "ScriptExecutionDateTime": "2026-06-25T07:00:00.0000000+02:00",
    "PrintedFiles": [
      {
        "FullPath": "\\\\server\\share\\PrintQueue\\File1.pdf",
        "FileName": "File1.pdf",
        "FileCreationDateTime": "2026-06-24T15:10:00.0000000+02:00",
        "PrintDateTime": "2026-06-25T07:00:05.0000000+02:00"
      }
    ]
  },
  { "ScriptExecutionDateTime": "2026-06-24T07:00:00.0000000+02:00", "PrintedFiles": [] }
]
```

Runs where nothing was printed are recorded with an **empty** `PrintedFiles`
array, so the report shows them too. This file is **never** removed by
`DeleteLogsAfterDays`.

## Output: logs & e-mail

In the log folder, each run produces files named
`yyyy_MM_dd_HHmm_(dddd) - <ScriptName> - …`, e.g.:

- `2026_06_25_0700_(Thursday) - Print file in folder - log.txt` – text log.
- `2026_06_25_0700_(Thursday) - Print file in folder - log.xlsx` – per-run results.
- `2026_06_25_0700_(Thursday) - Print file in folder - Mail.html` – the e-mail.

A report e-mail is sent according to `Settings.SendMail.When` (see above) and
contains a summary (printed/errors), any system errors, and a **last-60-days
history table** listing every run and what it printed. The Excel log is
attached. Subject defaults to `N printed` (plus `, N error(s)` when relevant)
unless `Settings.SendMail.Subject` is set; priority is High when there are
errors.

If `Settings.SaveInEventLog.Save` is `true`, messages are also written to the
Windows event log (`LogName`, source = `ScriptName`) using the .NET
`System.Diagnostics.EventLog` API (the `Write-EventLog` cmdlet does not exist in
PowerShell 7). Creating the event source the first time requires admin rights.

## Raw-socket printing caveat

The worker streams the file's raw bytes to `Printer:Port` (RAW / port 9100). The
**printer must understand the file format** (plain text, PCL, PostScript, …). A
raw job does **not** render PDF or Word documents unless the device supports
those formats directly. If you need rendering, print through a driver/queue
instead.

## Scheduling

Run under an account with read access to the folder, network access to the
printer port, write access to the log folder, and (for the first event-log
write) rights to create the event source. Example trigger:

```powershell
pwsh.exe -NoProfile -File "C:\Scripts\Print file in folder\Main.ps1" -ConfigurationJsonFile "C:\Scripts\Print file in folder\config.json"
```

## Tests

```powershell
Invoke-Pester -Path '.\Main.Tests.ps1' -Output Detailed
```

The tests mock the script's own `Invoke-PrintFileScriptHC`,
`Send-MailKitMessageHC`, `Get-FilesInFolderHC` and `Write-Log`, so no real
printing, e-mail or assemblies are needed (`ImportExcel` is still required for
the Excel-export assertions). They cover the mandatory parameter, the
no-mail/failure-mail validation paths, both `When` modes, history-based
de-duplication, and the `SendMail.When` send/skip behavior.

## Assumptions made

These were chosen where the brief left room; easy to change if any differ from
what you intended:

1. **Failure-mail contract.** Errors detected *before* the mail config is
   validated (`ScriptName`, `SendMail.*`, missing config file/worker) cannot
   send mail, so they only log and exit. Errors detected *after* (log folder
   not creatable, invalid `PrintFile.*`) send a `FAILURE` e-mail to the
   configured recipients.
2. **`OnlyWhenNotPrinted` prints *all* not-yet-printed files** in the folder,
   not just the newest one.
3. **De-duplication key** = full path + creation time.
4. **Log folder is required** (the history file lives there).
5. The **history file is exempt** from `DeleteLogsAfterDays` cleanup.
