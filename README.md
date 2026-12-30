# VwhConverter

Converts VisiWin 7 trend archives (`*.vwh`, `*.vwh.zip`) to CSV.

VwhConverter is a Windows console program (PowerShell source `VwhConverter.ps1`, delivered as
`VwhConverter.exe`). It runs on .NET Framework 4.x, which is included in Windows 10/11 and
Windows Server 2016+. The script `VwhConverter.ps1` also runs with Windows PowerShell 5.1 and with
PowerShell 7 (`pwsh`) on Windows, Linux (e.g. Ubuntu) and macOS.

## Features

- Converts single files, folders and sub-folders (`-Recurse`), several sources at once
- Local paths, mapped drives and UNC paths (`\\server\share`, `//server/share`, `\\?\UNC\...`)
- Other account for shares (`-User`, password prompted once) and retries on transient SMB errors
- **Wide** format (default): one row per timestamp, one column per trend, optional resampling
- **Long** format: one row per recorded value
- Trend descriptions read from a matching VisiWin XML file for column headers
- Sample points as an extra column or a separate `*.samplepoints.csv`
- Incremental runs: already converted archives are skipped, changed archives are converted again
- Values written as delivered by the PLC (shortest exact form, no scientific notation, decimal point `.`)
- Daily log files with retention, exit code `1` if a file failed

## Usage

```text
VwhConverter <Path> [<Path> ...] [options]
VwhConverter -Help
```

Run the program without parameters to show the help.

### Linux / macOS

Install [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/install-ubuntu) and
run the script with `pwsh`:

```bash
pwsh ./VwhConverter.ps1 /mnt/trend -Recurse -OutputDirectory ~/export
```

UNC paths and `-User` work on Windows only. On Linux, mount the SMB share first (for example
`mount -t cifs //plc-hmi01/Trend\ Data /mnt/trend -o username=svc-visiwin`) and pass the mount
path. File names are case-sensitive. CSV files are identical on all platforms (UTF-8 with BOM, CRLF).

### Examples

```powershell
# Single archive -> <script folder>\CSV\261210_SHS#2026-12-10_07-40-00-383.csv
VwhConverter "D:\Trending\261210_SHS#2026-12-10_07-40-00-383.VWH.zip"

# Folder with sub-folders, one row per timestamp (default)
VwhConverter D:\Trending -Recurse

# One row per minute (smaller file)
VwhConverter D:\Trending -Recurse -IntervalSeconds 60

# One row per recorded value
VwhConverter D:\Trending -Recurse -Format Long

# Comma-separated output to another folder
VwhConverter D:\Trending -Recurse -OutputDirectory D:\Export -Delimiter ","

# UNC input with wildcard, UNC output, other account (password is prompted)
VwhConverter "\\plc-hmi01\c$\Program Files (x86)\Buhlergroup\Bctb3\VisiWin\Trending\*.zip" -OutputDirectory \\fileserver\data\VisiWin -User CORP\svc-visiwin

# Convert everything again (e.g. after changing -Format or -Delimiter)
VwhConverter "\\plc-hmi01\Trend Data" -Recurse -ForceOverride
```

Put paths containing spaces in double quotes and do not end a quoted path with a backslash.

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `-Path` | – | Archive file(s) and/or folder(s). Wildcards allowed. |
| `-Help`, `-h` | – | Show all parameters with defaults and examples. |
| `-OutputDirectory` | `<script folder>\CSV` | Output root folder. Sub-folder structure is kept. |
| `-NextToSource` | off | Write each CSV next to its archive. |
| `-Recurse` | off | Include sub-folders. |
| `-Format` | `Wide` | `Wide` (one row per timestamp) or `Long` (one row per value). |
| `-IntervalSeconds` | `0` | Wide only. `0` = every recorded timestamp, `> 0` = one row every n seconds. |
| `-Delimiter` | `;` | Field separator (one character). |
| `-XmlDescriptions` | `Auto` | `Auto` = use `<archive name>.xml` if found, `Off` = ignore XML files. |
| `-XmlPath` | – | XML file used for all archives, or folder containing `<archive name>.xml`. |
| `-ColumnHeader` | `Description` | Wide header text: `Description`, `NameAndDescription`, `Name`, `Variable`. |
| `-IncludeSamplePoints` | off | Write sample points to `<archive name>.samplepoints.csv` instead of a column. |
| `-SkipExisting` | off | Skip an archive whenever its CSV exists. |
| `-ForceOverride`, `-Force` | off | Convert all archives again and overwrite existing CSV files. |
| `-User` | – | Other account for UNC shares, e.g. `CORP\svc-visiwin`. |
| `-RetryCount` | `3` | Attempts per file when reading from a network share fails. |
| `-LogPath` | `<script folder>\Logs` | Log folder (daily file) or a fixed `*.log` file. |
| `-LogLevel` | `Info` | `Info` or `Debug`. |
| `-LogRetentionDays` | `30` | Delete daily logs older than this (`0` = keep all). |
| `-NoLog` | off | Do not write a log file. |
| `-WhatIf` | off | Show what would be converted without writing files. |

## CSV format

**Wide** (default)

```text
Timestamp; <Trend 1>; <Trend 2>; ... <Trend n>; Sample Point
```

Every timestamp recorded by any trend gives one row (1 ms resolution). VisiWin stores values on
change only, so each cell holds the last recorded value of that trend at that time; cells before a
trend's first value are empty.

**Long**

```text
Timestamp; Trend; Description; Variable; Value; Status; Sample Point
```

## Already converted archives

By default an archive is skipped if its CSV already exists and is not older than the archive. If
the archive was modified after the CSV was written (e.g. the active archive VisiWin is still
appending to), it is converted again. Use `-SkipExisting` to always skip existing CSVs or
`-ForceOverride` to convert everything again.

## Running from Task Scheduler

```text
Program    C:\Tools\VwhConverter.exe
Arguments  "\\plc-hmi01\Trend Data" -Recurse
Start in   C:\Tools
```

Run the task as an account with access to the shares (no password prompt is possible).

## Build and tests

Every push and pull request runs the [Test and build](.github/workflows/build.yml) workflow:

1. **Test**: [tests/Test-VwhConverter.ps1](tests/Test-VwhConverter.ps1) builds synthetic VisiWin
   archives and checks the CSV output on Ubuntu (`pwsh`), Windows (`pwsh`) and Windows
   PowerShell 5.1.
2. **Build**: compiles `VwhConverter.ps1` with [PS2EXE](https://github.com/MScholtes/PS2EXE),
   checks `VwhConverter.exe -Help` and uploads the exe (with README and LICENSE) as a build
   artifact on the workflow run page.

Run the tests locally:

```powershell
pwsh ./tests/Test-VwhConverter.ps1
```

To build locally in Windows PowerShell 5.1:

```powershell
Install-Module ps2exe -Scope CurrentUser
Invoke-PS2EXE -inputFile .\VwhConverter.ps1 -outputFile .\VwhConverter.exe
```

## License

[MIT](LICENSE)
