# K114urgent — Log Maintenance Tools for Windows XP

A small VBScript suite that keeps the log folder of a legacy Windows XP SP3 measurement station tidy and usable. It runs in the console via a `.bat` launcher, needs no installation, and works entirely with tools that ship with XP itself.

  - [Background](#background)
  - [What the suite does](#what-the-suite-does)
  - [Why VBScript](#why-vbscript)
  - [Requirements](#requirements)
  - [Running](#running)
    - [Interactive prompts (task 3)](#interactive-prompts-task-3)
  - [Encoding notes](#encoding-notes)
  - [Notes on .bag files](#notes-on-bag-files)
  - [Troubleshooting](#troubleshooting)
  - [Development and testing](#development-and-testing)
  - [Known limitations](#known-limitations)

## Background

The instrument writes each recording as a pair of files to `H:\kwrstcycle`:

```
20220926085306.bag   # recording data (semicolon-separated text, CSV-like)
20220926085306.csv   # companion file, never empty
```

The name encodes the start time: `YYYYMMDDHHMMSS`.

The graphing application that reads these logs hangs completely if it encounters a 0-byte `.bag` file — the only way out is `taskkill`. Recordings started by an accidental button press produce exactly such empty files. A second quirk: the IDs in `.bag` files carry two extra trailing digits that have to be stripped before the graphing program accepts them.

## What the suite does

| Task | Behaviour |
|------|-----------|
| **1. Patch empty logs** | Every 0-byte `.bag` file is replaced with a single placeholder line, `000000000;0ml;NA`. The file is *kept*, not deleted, because empty recordings can still be referenced in the operator's paper records. The matching `.csv` is left untouched. |
| **2. Trim log IDs** | For every non-empty `.bag`, the last two characters are removed from the ID field (the first `;`-separated field) of **every** line. The file is rewritten in place. |
| **3. Copy logs by date** | Prompts for year, month and day, then copies all `.bag`/`.csv` pairs whose name starts with that `YYYYMMDD` into `C:\Documents and Settings\user\Мои документы\KW`. That destination folder is cleared first, so each run replaces the previous selection. |

Tasks 1 and 2 were originally two scripts and have been merged into one; task 3 was added later as a separate tool. Exact file names are not fixed here — adjust the commands below to whatever the scripts are called on the machine.

## Why VBScript

- Pre-installed on Windows XP — nothing to install or license on an air-gapped machine.
- `FileSystemObject` covers everything needed: folder enumeration, file size checks, text read/write, copy, delete.
- Runs under `cscript.exe` with plain console output and can be launched from a `.bat` file.

Considered and rejected: PowerShell (does not exist on XP), batch (string handling too weak for the ID trimming), Python 2.7 / legacy AutoHotkey (workable, but require copying an interpreter onto the machine).

## Requirements

- Windows XP SP3 (or any later Windows; the scripts also run under Wine for simple cases).
- No additional runtime.
- Write access to `H:\kwrstcycle` and to the `KW` folder in the user's Documents.

## Running

Console runner, `run.bat` — the `.bat` wrapper is the supported way to start the suite:

```bat
@echo off
cscript //nologo <script>.vbs
pause
```

Always use `cscript`. Running a `.vbs` by double-clicking, or calling it with `wscript.exe`, sends `WScript.Echo` output to modal message boxes instead of the console.

### Interactive prompts (task 3)

```
Введіть рік (напр., 2022):
Введіть місяць (напр., 02):
Введіть день (напр., 20):
```

Year must be 4 digits, month and day 2 digits — so enter `09`, not `9`. Invalid input aborts the script. The prompt and message strings are Ukrainian; the input format is numeric, and on a Russian-language XP the prompts read naturally enough.

`InputBox` and `MsgBox` always open as dialogs, even under `cscript`. That is intended for the date prompt; the status output of tasks 1 and 2 goes to the console via `WScript.Echo`.

## Encoding notes

Cyrillic output in the XP console is the delicate part of this setup:

- The console has its own code page (on a Russian XP usually 866). `WScript.Echo` prints correctly when that page is left alone.
- Do **not** add `chcp 1251` to the launcher. On the target machine it turns Cyrillic into garbage, because the system ANSI code page is set to Latin-1 rather than Cyrillic.
- If the output ever looks wrong on another machine, check the current page first with `chcp` and set the console font to Lucida Console before changing anything.
- All data written into `.bag` files is plain ASCII, so file content is unaffected by console encoding.

## Notes on `.bag` files

- They are semicolon-separated text, **not** comma-separated.
- Their line endings are LF (Unix), which is why the trimming script splits on `vbLf` and not on `vbCrLf`. After rewriting they have CRLF endings — normal for Windows and accepted by the graphing application. Notepad displays the LF files with boxes between lines; that is expected and harmless.
- Task 2 rewrites files in place. Keep a copy of the folder before the first run on a new batch of data — the script does not create backups.

## Troubleshooting

| Symptom | Cause | Fix |
|---------|-------|-----|
| Message boxes instead of console output | Script run with `wscript` / double-clicked | Run through the `.bat` launcher (`cscript //nologo`) |
| Only one ID trimmed per file | File uses LF line endings, `Split(..., vbCrLf)` sees one line | Split on `vbLf` (already fixed) |
| Trimming does nothing useful | Wrong delimiter (`,` instead of `;`) | Split on `";"` (already fixed) |
| "Немає записів" reported although logs exist | `Else` branch inside the file loop fires on the first non-matching file | Use a `matched` flag tested after the loop (already fixed) |
| Script seems to touch one file and stop | Wine's `cscript` is incomplete | Test on real Windows XP |
| Cyrillic turns into `PїCПї PїС` | Wrong console code page | Remove `chcp` from the launcher |
| Script refuses to run, "variable is undefined" | `Option Explicit` is enabled | Declare every variable with `Dim` |

## Development and testing

The scripts were developed with the help of GPT-4o on a Linux laptop (NixOS) using Wine, in May 2025, against a copy of the log folder, with paths remapped to `Z:\...`. `wscript` under Wine was adequate for file operations, but `cscript` was too incomplete for the text-processing script, so all final verification was done on the XP machine itself.

## Known limitations

- No backup is taken before `.bag` files are rewritten.
- No verification that a copy actually succeeded in task 3; a locked or read-only destination causes a runtime error.
- Clearing the destination folder deletes its contents wholesale — point `destDir` elsewhere if old selections should accumulate.
- Date input is not validated against the calendar (e.g. `20229999` is accepted and simply matches nothing).
- The scripts assume flat folders and the fixed names/paths above; there are no configuration files.
