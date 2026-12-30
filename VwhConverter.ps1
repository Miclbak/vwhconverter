<#
.SYNOPSIS
    Converts VisiWin 7 trend archives (*.vwh, *.vwh.zip) to CSV.

.DESCRIPTION
    Each archive is written to "<archive name>.csv" (".vwh" / ".vwh.zip" is replaced by ".csv").

    Output location (in this order):
      -NextToSource      CSV is written next to the archive.
      -OutputDirectory   CSV is written below this folder.
      (default)          CSV is written below "<script folder>\CSV".
    When a folder is converted, its sub-folder structure is kept in the output folder.

    Trend descriptions (-XmlDescriptions Auto, default):
      If an XML file with the same base name exists next to the archive
      (e.g. "261210_SHS#...-383.xml" for "261210_SHS#...-383.VWH.zip"), the <Description>
      of each <TrendCurve> is used for the column headers (Wide) and the Description column (Long).
      -XmlPath points to a specific XML file (used for all archives) or to a folder that holds
      "<archive name>.xml" files. -XmlDescriptions Off disables the lookup.

    CSV format
      Wide (default): one row for each timestamp with all values, one column per trend:
          Timestamp; <Trend 1>; <Trend 2>; ... <Trend n>; Sample Point
        Every timestamp recorded by any trend gives one row (1 ms resolution). VisiWin stores
        values on change only, so each cell holds the last recorded value of that trend at that
        time; cells before a trend's first value are empty.
        -IntervalSeconds n (n > 0) writes one row every n seconds instead (smaller file).
      Long: one row per recorded value
          Timestamp, Trend, Description, Variable, Value, Status, Sample Point
      VisiWin: original export layout; requires a trend profile XML and -VisiWinHeaderPath.
        -StartTime and -EndTime select an inclusive range of whole seconds.
      Field separator ';' by default (-Delimiter), decimal point always '.'.

    Sample points (default): last column "Sample Point", filled in the row with the sample
      point's timestamp (Wide: a row is added for that time if no value was recorded then; with
      -IntervalSeconds the first row at or after it). -IncludeSamplePoints writes the sample points to a
      separate "<archive name>.samplepoints.csv" instead; that file is only created if the
      archive contains sample points.

    Already converted archives (default):
      An archive is skipped if its CSV already exists and is not older than the archive
      (the archive has not changed since it was converted). If the archive was modified after
      the CSV was written (e.g. the active archive VisiWin is still appending to), it is
      converted again and the CSV is replaced.
      -SkipExisting    skip whenever the CSV exists, even if the archive changed since.
      -ForceOverride   convert every archive again and overwrite existing CSV files.

.EXAMPLE
    VwhConverter -Help
    # all parameters with defaults and examples (same as running the program without parameters)
.EXAMPLE
    VwhConverter "D:\Trending\261210_SHS#2026-12-10_07-40-00-383.VWH.zip"
    # -> <script folder>\CSV\261210_SHS#2026-12-10_07-40-00-383.csv
.EXAMPLE
    VwhConverter D:\Trending -Recurse
    # default: one row per timestamp with all values
.EXAMPLE
    VwhConverter D:\Trending -Recurse -IntervalSeconds 60
    # one row per minute (smaller file)
.EXAMPLE
    VwhConverter D:\Trending -Recurse -Format Long
    # one row per recorded value
.EXAMPLE
    VwhConverter D:\Trending -Recurse -OutputDirectory D:\Export -Delimiter ","
    # comma-separated (English Excel / other tools); default separator is ';'
.EXAMPLE
    VwhConverter D:\Trending -Recurse -NextToSource -XmlPath D:\Config\TrendView.xml
.EXAMPLE
    VwhConverter "\\plc-hmi01\Trend Data" -Recurse -SkipExisting
.EXAMPLE
    VwhConverter "\\plc-hmi01\Trend Data" -Recurse -ForceOverride
    # convert everything again, e.g. after changing -Format, -Delimiter or the XML descriptions
.EXAMPLE
    VwhConverter \\plc-hmi01\Trending -Recurse
    # UNC input, CSVs go to <script folder>\CSV\...
.EXAMPLE
    VwhConverter "\\plc-hmi01\c$\Program Files (x86)\Buhlergroup\Bctb3\VisiWin\Trending\*.zip" -OutputDirectory \\fileserver\data\VisiWin -User CORP\svc-visiwin
    # UNC input with wildcard, UNC output, other account for the shares (password is prompted)
.EXAMPLE
    VwhConverter "\\plc-hmi01\Trend Data\Line 1" -Recurse -OutputDirectory "\\fileserver\VisiWin Export"
    # UNC paths with spaces: always put them in double quotes, no trailing backslash
.EXAMPLE
    VwhConverter "\\hmi01\Trend Data" "\\hmi02\Trend Data" -Recurse
    # several sources: list them separated by spaces
.EXAMPLE
    VwhConverter D:\Trending -Recurse -LogPath \\fileserver\logs\VisiWin -LogLevel Debug
    # log to a central share, including detail messages
.EXAMPLE
    Task Scheduler:  Program  C:\Tools\VwhConverter.exe
                     Arguments "\\plc-hmi01\Trend Data" -Recurse
                     Start in  C:\Tools
    # run the task as an account with access to the shares (no password prompt possible)

.NOTES
    Program : VwhConverter.exe
    Version : 1.8.0
    Date    : 2026-12-30
    Author  : Joël Bäck

    Windows console program (.NET Framework 4.x, included in Windows 10/11 and Server 2016+).
    The script VwhConverter.ps1 also runs with PowerShell 7 (pwsh) on Windows, Linux and macOS.

    HISTORY
    Version  Date        Author      Changes
    -------  ----------  ----------  --------------------------------------------------------------
    1.0.0    2026-12-28  Joël Bäck   Initial version. Converts VisiWin 7 trend archives (*.vwh,
                                     *.vwh.zip) to CSV; files, folders and sub-folders (-Recurse);
                                     Long/Wide format, -IntervalSeconds, -Delimiter, sample point export,
                                     -SkipExisting, -WhatIf; CSV next to the archive by default,
                                     optional -OutputDirectory.
    1.1.0    2026-12-28  Joël Bäck   Default output folder changed to "<script folder>\CSV";
                                     new -NextToSource. Trend descriptions read from
                                     "<archive name>.xml" next to the archive (-XmlDescriptions,
                                     -XmlPath); new Description column (Long) and -ColumnHeader
                                     option for header text (Wide).
    1.2.0    2026-12-28  Joël Bäck   UNC path support for -Path, -OutputDirectory and -XmlPath
                                     (\\server\share, //server/share, \\?\UNC\..., FileSystem::...);
                                     -Credential for shares, -RetryCount for transient network
                                     errors, shared-read access to archives still being written,
                                     warnings for inaccessible sub-folders.
                                     Logging to file (-LogPath, -LogLevel, -LogRetentionDays,
                                     -NoLog) with run header, parameters, per-file results and
                                     summary; script name, version and author shown on every run.
                                     Paths with spaces (e.g. \\server\Trend Data\Line 1): quoted
                                     paths, file:// URIs and %20 accepted, unquoted paths re-joined
                                     with a warning, clear error for "...\" quoting from cmd.
    1.3.0    2026-12-28  Joël Bäck   Already converted archives are skipped by default (CSV exists
                                     and is not older than the archive); archives changed after
                                     their conversion are converted again. New -ForceOverride to
                                     re-convert and overwrite all CSV files. -SkipExisting now
                                     skips whenever the CSV exists. Summary and log show converted,
                                     updated and skipped counts.
    1.4.0    2026-12-28  Joël Bäck   Default CSV format is now Wide with one row for each recorded
                                     timestamp and all values (one column per trend, last value
                                     carried forward); -IntervalSeconds 0 (default) = every
                                     timestamp, > 0 = resampled. -Format Long still available.
                                     Start of each file conversion shown on console and in log
                                     ([n/total], time, size, action), finish line per file.
    1.5.0    2026-12-28  Joël Bäck   New -Help (alias -h): shows all parameters with defaults and
                                     examples. Running the script without -Path shows the help
                                     instead of prompting for a path.
    1.6.0    2026-12-28  Joël Bäck   Values are written as delivered by the PLC: REAL values in their
                                     shortest exact form (20.3434 instead of 20.343399047851562), no
                                     scientific notation (0.0000123 instead of 1.23E-05), integers
                                     without decimals, decimal point always ".", no rounding.
                                     Infinity / -Infinity / NaN written as text.
                                     Default field separator ';'. Sample points by default in an
                                     extra last column "Sample Point" at the matching timestamp;
                                     -IncludeSamplePoints writes them to a separate *.samplepoints.csv
                                     instead, only created if the archive contains sample points.
    1.7.0    2026-12-28  Joël Bäck   Prepared for delivery as VwhConverter.exe: help, examples
                                     and documentation for the program call (double quotes, no
                                     PowerShell pipeline); default CSV and Logs folders below the
                                     script folder; new -User (password prompted at start) for
                                     shares; several sources as separate arguments; exit code 1
                                     if a file failed.
                                     Sample points: CSV column "Sample Point", separate file
                                     "<archive name>.samplepoints.csv" with -IncludeSamplePoints
                                     (replaces the previous option, no alias). Help shows
                                     "<script folder>" instead of the local folder.
                                     Tool renamed from Convert-VwhToCsv to VwhConverter (program
                                     VwhConverter.exe, source VwhConverter.ps1, help, examples,
                                     log files VwhConverter_yyyy-MM-dd.log).
    1.8.0    2026-12-30  Joël Bäck   Runs on Linux / macOS with PowerShell 7 (pwsh): platform path
                                     separator and case-sensitive paths, UNC handling and -User
                                     only on Windows (-User ignored with a warning elsewhere),
                                     host/user/OS in the log without Windows-only variables.
                                     CSV files always use CRLF line endings.
                                     Fix: VwhConverter.ps1 started with "powershell.exe -File" ignored
                                     the given paths (process block not run without pipeline input).
    1.9.0    2026-12-30  Joël Bäck   New -Format VisiWin: original export layout (UTF-16LE, profile
                                     order from the XML, fixed decimals) with -VisiWinHeaderPath,
                                     -StartTime and -EndTime. Reads the older archive layout
                                     (records prefixed with FE EF EF FE), e.g. archives from 2018.
    1.9.1    2026-12-30  Joël Bäck   Archives with an unknown layout fail (exit code 1) instead of
                                     giving a CSV with wrong values: every trend stream is checked
                                     for header version, data type, exact stream size, record
                                     markers, flags and plausible times (2000 or later, not before
                                     the archive start, at most one day in the future).

    LOGGING
    Every run writes "<script folder>\Logs\VwhConverter_yyyy-MM-dd.log" (one file per day,
    appended, UTF-8). -LogPath sets another folder or a fixed *.log file (UNC allowed),
    -LogLevel Debug adds detail messages, -LogRetentionDays removes old daily logs
    (default 30, 0 = keep all), -NoLog disables the log file. Passwords are never logged.

    PATHS WITH SPACES
    Put paths containing spaces in double quotes: "\\server\Trend Data\Line 1". Do not end the
    quoted path with a backslash ("\\server\Trend Data\" escapes the closing quote). If an
    unquoted path is split into pieces, the program re-joins them when the joined path exists and
    logs a warning. Several sources are given as separate arguments, separated by spaces.

    Paths can be local (D:\...), mapped drives (Z:\...), UNC (\\server\share\...),
    UNC with forward slashes (//server/share/...), long-path UNC (\\?\UNC\server\share\...)
    or provider-qualified (FileSystem::\\server\share\...). This applies to -Path,
    -OutputDirectory, -XmlPath and -LogPath, and works regardless of the current folder.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    # Archive file(s) and/or folder(s). Without -Path (and without pipeline input) the help is shown.
    [Parameter(Position = 0, ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [Alias('FullName')]
    [string[]] $Path,

    # Show all parameters with defaults and examples, then exit (nothing is converted, no log is written)
    [Alias('h')]
    [switch] $Help,

    # Catches the pieces of an UNQUOTED path that contains spaces (\\srv\my share -> '\\srv\my' + 'share').
    # They are re-joined to the last -Path value if the result exists. Always quote paths with spaces.
    [Parameter(ValueFromRemainingArguments = $true, DontShow = $true)]
    [string[]] $RemainingArguments,

    # Output root folder. Default: "<script folder>\CSV"
    [string] $OutputDirectory,

    # Write each CSV next to its archive instead
    [switch] $NextToSource,

    [switch] $Recurse,

    # Wide (default): one row per timestamp with all values (one column per trend)
    # Long          : one row per recorded value (Timestamp, Trend, Description, Variable, Value, Status)
    # VisiWin       : original export layout, with the selected trends from the XML profile
    [ValidateSet('Wide', 'Long', 'VisiWin')]
    [string] $Format = 'Wide',

    # VisiWin only: CSV containing the Name: and Unit: rows in XML trend profile order
    [string] $VisiWinHeaderPath,

    # VisiWin only: include seconds at or after this time (archive wall-clock time)
    [datetime] $StartTime,

    # VisiWin only: include seconds at or before this time (archive wall-clock time)
    [datetime] $EndTime,

    # Wide only. 0 (default) = one row for every recorded timestamp;
    # > 0 = one row every n seconds (resampled, smaller file)
    [ValidateRange(0, 86400)]
    [int] $IntervalSeconds = 0,

    [ValidateLength(1, 1)]
    [string] $Delimiter = ';',

    # Auto = use "<archive name>.xml" if found, Off = ignore XML files
    [ValidateSet('Auto', 'Off')]
    [string] $XmlDescriptions = 'Auto',

    # XML file used for all archives, or folder containing "<archive name>.xml"
    [string] $XmlPath,

    # Column header text in Wide format
    #   Description        : XML description (falls back to variable), duplicates get "(variable)"
    #   NameAndDescription : "Trend033 | Main into Extruder"
    #   Name               : "Trend033"
    #   Variable           : "Feeder[0].TgtFeedRateRecipe"
    [ValidateSet('Description', 'NameAndDescription', 'Name', 'Variable')]
    [string] $ColumnHeader = 'Description',

    # Default: sample points in an extra last column "Sample Point" at the matching timestamp.
    # -IncludeSamplePoints: sample points in a separate "<archive name>.samplepoints.csv" instead
    # (only created if the archive contains sample points)
    [switch] $IncludeSamplePoints,

    # Skip an archive whenever its CSV exists (even if the archive changed after the conversion)
    [switch] $SkipExisting,

    # Convert all archives again and overwrite existing CSV files (also *.samplepoints.csv)
    [Alias('Force')]
    [switch] $ForceOverride,

    # Other account for UNC shares, e.g. CORP\svc-visiwin. The password is prompted once at start.
    [string] $User,

    # Credentials object (only when called from PowerShell code); -User is the program option
    [Parameter(DontShow = $true)]
    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential = [System.Management.Automation.PSCredential]::Empty,

    # Attempts per file when reading from a network share fails (transient SMB errors)
    [ValidateRange(1, 10)]
    [int] $RetryCount = 3,

    # Log folder (daily file "VwhConverter_yyyy-MM-dd.log") or a fixed *.log file.
    # Default: "<script folder>\Logs"
    [string] $LogPath,

    # Info = start/end, parameters, per-file results, warnings, errors; Debug = also detail messages
    [ValidateSet('Info', 'Debug')]
    [string] $LogLevel = 'Info',

    # Daily log files older than this are deleted (0 = keep all)
    [ValidateRange(0, 3650)]
    [int] $LogRetentionDays = 30,

    # Do not write a log file (console output only)
    [switch] $NoLog
)

begin {
    $ScriptName    = 'VwhConverter'
    $ScriptVersion = '1.9.1'
    $script:remainingHandled = $false
    $ScriptDate    = '2026-12-30'
    $ScriptAuthor  = 'Joël Bäck'

    # $IsWindows does not exist in Windows PowerShell 5.1
    $onWindows = [System.IO.Path]::DirectorySeparatorChar -eq '\'
    $sep = [System.IO.Path]::DirectorySeparatorChar
    # Linux file systems are case-sensitive
    $pathComparison = if ($onWindows) { [System.StringComparison]::OrdinalIgnoreCase } else { [System.StringComparison]::Ordinal }
    $pathComparer   = if ($onWindows) { [StringComparer]::OrdinalIgnoreCase } else { [StringComparer]::Ordinal }

    # Full path of the running program: the .exe when compiled (PS2EXE does not set
    # $PSCommandPath / $PSScriptRoot), otherwise the source file
    function Get-AppPath {
        if ($PSCommandPath) { return $PSCommandPath }
        try {
            $exe = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
            if ($exe -and [System.IO.Path]::GetFileNameWithoutExtension($exe) -notmatch '^(?i)(powershell|pwsh|powershell_ise)$') {
                return $exe
            }
        }
        catch { }
        return $null
    }

    # Folder of the program: default location of the CSV and Logs folders
    function Get-AppFolder {
        $app = Get-AppPath
        if ($app) { return [System.IO.Path]::GetDirectoryName($app) }
        return (Get-Location).ProviderPath
    }

    # ---------- help (-Help / -h, or no -Path and no pipeline input) ----------
    $script:helpMode = $false
    if ($Help -or (-not $PSBoundParameters.ContainsKey('Path') -and -not $MyInvocation.ExpectingInput)) {
        $script:helpMode = $true
        $helpScript = $ScriptName
        $helpText = @'
USAGE
  {SCRIPT} [-Path] <file|folder> [<file|folder> ...] [options]
  {SCRIPT} -Help

  Converts VisiWin 7 trend archives (*.vwh, *.vwh.zip) to CSV. Each archive becomes
  "<archive name>.csv", e.g. 261210_SHS#2026-12-10_07-40-00-383.VWH.zip
  -> 261210_SHS#2026-12-10_07-40-00-383.csv

INPUT
  -Path <path> [<path> ...]   Archive files, folders or wildcards (local, mapped drive or UNC,
                              e.g. "\\server\Trend Data\Line 1"). Several sources separated by
                              spaces. Paths with spaces in double quotes, without a trailing
                              backslash inside the quotes. "-Path" itself can be omitted.
  -Recurse                    Include sub-folders of the given folders.

OUTPUT LOCATION
  (default)                   <script folder>\CSV
                              (sub-folder structure of the input folder is kept)
  -OutputDirectory <path>     Write the CSV files below this folder instead (UNC allowed).
  -NextToSource               Write each CSV next to its archive.

CSV FORMAT
  -Format Wide|Long|VisiWin    Wide (default): one row for each timestamp with all values,
                              one column per trend (last recorded value carried forward).
                              Long: one row per recorded value
                              (Timestamp, Trend, Description, Variable, Value, Status,
                              Sample Point).
                              VisiWin: original export layout (UTF-16LE, semicolon, fixed
                              decimals and trend order from the matching XML profile).
  -VisiWinHeaderPath <csv>     Required for VisiWin: Name: and Unit: rows in profile order.
                              Only the first two lines are read; data rows are ignored.
  -StartTime <date/time>       VisiWin only: first whole second to include, if specified.
  -EndTime <date/time>         VisiWin only: last whole second to include, if specified.
  -IntervalSeconds <0-86400>  Wide only. 0 (default) = one row for every recorded timestamp;
                              >0 = one row every n seconds (much smaller file).
  -Delimiter <char>           Field separator, default ';' (Excel with Swiss/German settings).
                              Use ',' for English Excel / other tools. Decimal point is always '.'.
                              Values are written unchanged as delivered by the PLC (no rounding,
                              no 1.23E-05 notation), e.g. 20.3434, 0.0000123, 150.
  (sample points, default)    Sample points are written to an extra last column "Sample Point"
                              in the row with the matching timestamp (Wide with -IntervalSeconds:
                              first row at/after the sample point). Several sample points in one
                              row: "sample 1 | sample 2".
  -IncludeSamplePoints        Write the sample points to a separate
                              "<archive name>.samplepoints.csv" instead (no Sample Point column).
                              Not created if the archive has no sample points.

TREND DESCRIPTIONS (XML)
  -XmlDescriptions Auto|Off   Auto (default): use "<archive name>.xml" next to the archive for
                              the column headers. Off: ignore XML files.
  -XmlPath <file|folder>      XML file used for all archives, or folder containing
                              "<archive name>.xml" files.
  -ColumnHeader <mode>        Description (default) | NameAndDescription | Name | Variable
                              e.g. "Main into Extruder (Feeder[0].ActFeedRate)",
                              "Trend035 | Main into Extruder", "Trend035", "Feeder[0].ActFeedRate"

ALREADY CONVERTED ARCHIVES
  (default)                   Skip an archive if its CSV exists and is not older than the
                              archive; convert again if the archive changed since.
  -SkipExisting               Skip whenever the CSV exists (even if the archive changed).
  -ForceOverride (-Force)     Convert all archives again and overwrite existing CSV files.
                              Needed after changing -Format, -Delimiter, -ColumnHeader or XML.

NETWORK
  -User <domain\user>         Other account for UNC shares (input, output, XML, log). The
                              password is prompted once at start (not possible in scheduled
                              tasks: run the task as that account). Default: current login.
  -RetryCount <1-10>          Read attempts per file on network errors, default 3.

LOGGING
  (default)                   <script folder>\Logs\VwhConverter_yyyy-MM-dd.log
  -LogPath <folder|file.log>  Other log folder (daily file) or one fixed log file (UNC allowed).
  -LogLevel Info|Debug        Info (default); Debug adds detail messages (skipped files, XML
                              lookups, retries).
  -LogRetentionDays <0-3650>  Delete daily log files older than n days, default 30 (0 = keep all).
  -NoLog                      Do not write a log file.

COMMON
  -WhatIf                     Show what would be converted / updated / overwritten, change nothing.
  -Verbose                    Show detail messages on the console.
  -Help (-h)                  Show this help.

EXIT CODE
  0 = all archives converted or skipped, 1 = at least one archive failed, other = aborted.

LINUX / MACOS
  Run the script with PowerShell 7:  pwsh ./{SCRIPT}.ps1 /mnt/trend -Recurse
  UNC paths and -User are Windows only: mount SMB shares (e.g. mount -t cifs) and use the
  mount path. Default CSV and Logs folders are below the script folder.

EXAMPLES
  # One archive, CSV to <script folder>\CSV
  {SCRIPT} "D:\Trending\261210_SHS#2026-12-10_07-40-00-383.VWH.zip"

  # Folder with sub-folders from a UNC share (only new or changed archives)
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse

  # Own output folder, comma-separated, one row per minute
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse -OutputDirectory "\\fileserver\VisiWin Export" -Delimiter "," -IntervalSeconds 60

  # Sample points in a separate <archive name>.samplepoints.csv instead of the Sample Point column
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse -IncludeSamplePoints

  # Convert everything again and overwrite existing CSV files
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse -ForceOverride

  # Other account for the shares (password prompt), central XML, log to a share with details
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse -User CORP\svc-visiwin -XmlPath \\fileserver\config\TrendView.xml -LogPath \\fileserver\logs\VisiWin -LogLevel Debug

  # Preview only
  {SCRIPT} "\\plc-hmi01\Trend Data" -Recurse -WhatIf

  # Several sources (separated by spaces), one row per recorded value (long format)
  {SCRIPT} "\\hmi01\Trend Data" "\\hmi02\Trend Data" -Recurse -Format Long

  # Only the archives of one month (wildcard)
  {SCRIPT} "\\plc-hmi01\Trend Data\2612*.zip"

  # Task Scheduler (run the task as an account with access to the shares)
  #   Program:   <script folder>\{SCRIPT}.exe
  #   Arguments: "\\plc-hmi01\Trend Data" -Recurse
'@
        Write-Host ('{0} v{1} ({2}) - Author: {3}' -f $ScriptName, $ScriptVersion, $ScriptDate, $ScriptAuthor) -ForegroundColor Cyan
        if (-not $Help) { Write-Host 'No -Path given. Usage:' -ForegroundColor Yellow }
        Write-Host ''
        foreach ($line in ($helpText.Replace('{SCRIPT}', $helpScript) -split '\r?\n')) {
            if ($line -match '^[A-Z][A-Z ()/]+$')  { Write-Host $line -ForegroundColor Cyan }
            elseif ($line -match '^\s+#')        { Write-Host $line -ForegroundColor DarkGray }
            else                                 { Write-Host $line }
        }
        return
    }


    # ---------- logging ----------
    $runTimer  = [System.Diagnostics.Stopwatch]::StartNew()
    $runId     = [guid]::NewGuid().ToString('N').Substring(0, 8)
    $logWriter = $null
    $logFile   = $null
    $logBuffer = New-Object System.Collections.Generic.List[string]   # messages before the log file is open
    $stats     = @{ Ok = 0; Updated = 0; Failed = 0; Skipped = 0; UpToDate = 0; Warnings = 0; Rows = [long]0 }

    function Write-Log {
        param(
            [Parameter(Mandatory = $true, Position = 0)] [AllowEmptyString()] [string] $Message,
            [ValidateSet('Info', 'Warning', 'Error', 'Debug')] [string] $Level = 'Info',
            [switch] $Console        # also show Info messages on the console (Write-Host)
        )
        switch ($Level) {
            'Warning' { Write-Warning $Message; $stats.Warnings++ }
            'Error'   { Write-Warning $Message }   # per-file errors must not stop the batch
            'Debug'   { Write-Verbose $Message }
            default   { if ($Console) { Write-Host $Message } else { Write-Verbose $Message } }
        }
        if ($Level -eq 'Debug' -and $LogLevel -ne 'Debug') { return }

        $line = '{0} [{1,-7}] [{2}] {3}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level.ToUpper(), $runId, $Message
        if ($logWriter) {
            try { $logWriter.WriteLine($line) } catch { }
        }
        elseif (-not $NoLog) { $logBuffer.Add($line) }
    }

    function Open-Log([string] $Target) {
        if ($NoLog) { return }
        try {
            if ($Target -match '(?i)\.(log|txt)$') { $file = $Target }
            else { $file = [System.IO.Path]::Combine($Target, 'VwhConverter_' + (Get-Date).ToString('yyyy-MM-dd') + '.log') }

            $dir = [System.IO.Path]::GetDirectoryName($file)
            [void][System.IO.Directory]::CreateDirectory($dir)

            # shared append: other runs can write and the file can be tailed while running
            $fs = New-Object System.IO.FileStream($file, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write,
                                                  [System.IO.FileShare]::ReadWrite)
            $script:logWriter = New-Object System.IO.StreamWriter($fs, (New-Object System.Text.UTF8Encoding($true)))
            $script:logWriter.AutoFlush = $true
            $script:logFile = $file
            foreach ($l in $logBuffer) { $script:logWriter.WriteLine($l) }
            $logBuffer.Clear()

            if ($LogRetentionDays -gt 0 -and $Target -notmatch '(?i)\.(log|txt)$') {
                $limit = (Get-Date).Date.AddDays(-$LogRetentionDays)
                Get-ChildItem -LiteralPath ('Microsoft.PowerShell.Core\FileSystem::' + $dir) -Filter 'VwhConverter_*.log' `
                              -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.LastWriteTime -lt $limit -and $_.FullName -ne $file } |
                    ForEach-Object {
                        try { Remove-Item -LiteralPath $_.PSPath -Force -ErrorAction Stop; Write-Log "Old log removed: $($_.FullName)" -Level Debug }
                        catch { }
                    }
            }
        }
        catch {
            $script:logWriter = $null
            Write-Warning "Log file could not be opened ($Target): $($_.Exception.Message) - continuing without log file."
        }
    }

    function Close-Log {
        if ($script:logWriter) {
            try { $script:logWriter.Flush(); $script:logWriter.Dispose() } catch { }
            $script:logWriter = $null
        }
    }

    function Format-Parameters([System.Collections.IDictionary] $Bound) {
        $parts = foreach ($k in $Bound.Keys) {
            $v = $Bound[$k]
            if ($k -eq 'Credential') { $v = if ($v -and $v -ne [System.Management.Automation.PSCredential]::Empty) { $v.UserName + ' (password hidden)' } else { '-' } }
            elseif ($v -is [System.Management.Automation.SwitchParameter]) { $v = [bool]$v }
            elseif ($v -is [array]) { $v = ($v | ForEach-Object { if ("$_" -match '\s') { "'$_'" } else { "$_" } }) -join '; ' }
            elseif ("$v" -match '\s') { $v = "'$v'" }
            "-$k=$v"
        }
        if ($parts) { return ($parts -join ' ') } else { return '(none)' }
    }

    # ---------- banner (every run) ----------
    Write-Host ('{0} v{1} ({2}) - Author: {3}' -f $ScriptName, $ScriptVersion, $ScriptDate, $ScriptAuthor) -ForegroundColor Cyan
    Write-Log ('=' * 100)
    Write-Log ('START  {0} v{1} ({2}), author {3}' -f $ScriptName, $ScriptVersion, $ScriptDate, $ScriptAuthor)
    $logUser = if ($onWindows) { [Environment]::UserDomainName + '\' + [Environment]::UserName } else { [Environment]::UserName }
    try   { $osText = [System.Runtime.InteropServices.RuntimeInformation]::OSDescription }
    catch { $osText = [Environment]::OSVersion.VersionString }    # .NET Framework < 4.7.1
    Write-Log ('Host   {0} | user {1} | PID {2} | PowerShell {3} {4} | {5}' -f [Environment]::MachineName, $logUser,
                                                                        $PID, $PSVersionTable.PSVersion, $PSVersionTable.PSEdition, $osText)
    Write-Log ('Program {0}' -f (Get-AppPath))
    Set-StrictMode -Version 2

    if ($ForceOverride -and $SkipExisting) {
        $msg = '-ForceOverride and -SkipExisting cannot be used together.'
        Write-Log -Level Error $msg
        throw $msg
    }

    if ($NextToSource -and $OutputDirectory) {
        throw '-NextToSource and -OutputDirectory cannot be used together.'
    }

    $startTicks = [long]0
    $endTicks = [datetime]::MaxValue.Ticks
    $visiWinHeaders = $null
    if ($Format -eq 'VisiWin') {
        if (-not $VisiWinHeaderPath -or $XmlDescriptions -eq 'Off') {
            throw '-Format VisiWin requires -VisiWinHeaderPath and an XML trend profile.'
        }
        if ($Delimiter -ne ';' -or $IntervalSeconds -ne 0 -or $IncludeSamplePoints) {
            throw '-Format VisiWin uses semicolons and does not support resampling or sample point export.'
        }
        if ($PSBoundParameters.ContainsKey('StartTime')) { $startTicks = $StartTime.Ticks }
        if ($PSBoundParameters.ContainsKey('EndTime')) { $endTicks = $EndTime.Ticks }
        if ($startTicks -gt $endTicks -or ($startTicks % [TimeSpan]::TicksPerSecond) -ne 0 -or
            ($endTicks -ne [datetime]::MaxValue.Ticks -and ($endTicks % [TimeSpan]::TicksPerSecond) -ne 0)) {
            throw '-StartTime and -EndTime must be whole seconds, with start at or before end.'
        }
    }
    elseif ($VisiWinHeaderPath -or $PSBoundParameters.ContainsKey('StartTime') -or $PSBoundParameters.ContainsKey('EndTime')) {
        throw '-VisiWinHeaderPath, -StartTime and -EndTime require -Format VisiWin.'
    }

    $source = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace VisiWin7
{
    public class Trend
    {
        public int Index;
        public string Name = "";
        public string Variable = "";
        public string Description = "";
        public string Header;          // column header for Wide format (set by the script)
        public string DataType;
        public double[] Times;         // OLE automation dates
        public uint[] Flags;
        public double[] Values;
        public int Count { get { return Times.Length; } }
    }

    public class SamplePoint
    {
        public double Time;
        public string Text;
    }

    public class Archive
    {
        public List<Trend> Trends = new List<Trend>();
        public List<SamplePoint> SamplePoints = new List<SamplePoint>();
    }

    // Minimal reader for OLE / Compound File Binary containers
    internal sealed class CompoundFile
    {
        private sealed class Entry { public uint Start; public long Size; }
        private const uint MaxRegSect = 0xFFFFFFFA;

        private readonly byte[] d;
        private readonly int ss, mss;
        private readonly uint cutoff;
        private readonly uint[] fat;
        private uint[] miniFat = new uint[0];
        private byte[] mini = new byte[0];
        private readonly Dictionary<string, Entry> streams =
            new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);

        public CompoundFile(byte[] data)
        {
            d = data;
            if (d.Length < 512 || BitConverter.ToUInt32(d, 0) != 0xE011CFD0u || BitConverter.ToUInt32(d, 4) != 0xE11AB1A1u)
                throw new InvalidDataException("Not an OLE compound file (VWH container signature missing).");

            ss  = 1 << BitConverter.ToUInt16(d, 30);
            mss = 1 << BitConverter.ToUInt16(d, 32);
            uint numFat       = BitConverter.ToUInt32(d, 44);
            uint dirStart     = BitConverter.ToUInt32(d, 48);
            cutoff            = BitConverter.ToUInt32(d, 56);
            uint miniFatStart = BitConverter.ToUInt32(d, 60);
            uint numMiniFat   = BitConverter.ToUInt32(d, 64);
            uint difatStart   = BitConverter.ToUInt32(d, 68);
            uint numDifat     = BitConverter.ToUInt32(d, 72);

            List<uint> difat = new List<uint>();
            for (int i = 0; i < 109; i++)
            {
                uint v = BitConverter.ToUInt32(d, 76 + 4 * i);
                if (v < MaxRegSect) difat.Add(v);
            }
            int per = ss / 4;
            uint s = difatStart;
            for (uint k = 0; k < numDifat && s < MaxRegSect; k++)
            {
                int off = Off(s);
                for (int i = 0; i < per - 1; i++)
                {
                    uint v = BitConverter.ToUInt32(d, off + 4 * i);
                    if (v < MaxRegSect) difat.Add(v);
                }
                s = BitConverter.ToUInt32(d, off + 4 * (per - 1));
            }

            int nf = (int)Math.Min((long)numFat, (long)difat.Count);
            fat = new uint[nf * per];
            for (int i = 0; i < nf; i++)
            {
                int off = Off(difat[i]);
                for (int j = 0; j < per; j++) fat[i * per + j] = BitConverter.ToUInt32(d, off + 4 * j);
            }

            byte[] dir = Chain(dirStart, -1);
            for (int o = 0; o + 128 <= dir.Length; o += 128)
            {
                int nameLen = BitConverter.ToUInt16(dir, o + 64);
                byte type = dir[o + 66];
                uint start = BitConverter.ToUInt32(dir, o + 116);
                long size = (long)BitConverter.ToUInt64(dir, o + 120);
                if (ss == 512) size &= 0xFFFFFFFFL;
                string name = Encoding.Unicode.GetString(dir, o, Math.Max(0, Math.Min(nameLen, 64) - 2));
                if (type == 5) mini = Chain(start, size);
                else if (type == 2 && !streams.ContainsKey(name))
                {
                    Entry e = new Entry(); e.Start = start; e.Size = size;
                    streams[name] = e;
                }
            }

            if (numMiniFat > 0 && miniFatStart < MaxRegSect)
            {
                byte[] mf = Chain(miniFatStart, -1);
                miniFat = new uint[mf.Length / 4];
                for (int i = 0; i < miniFat.Length; i++) miniFat[i] = BitConverter.ToUInt32(mf, 4 * i);
            }
        }

        public ICollection<string> Names { get { return streams.Keys; } }
        public bool Has(string n) { return streams.ContainsKey(n); }

        public byte[] Read(string n)
        {
            Entry e = streams[n];
            if (e.Size >= cutoff) return Chain(e.Start, e.Size);

            byte[] r = new byte[e.Size];
            uint s = e.Start; long pos = 0, guard = 0;
            while (pos < e.Size && s < MaxRegSect)
            {
                if (++guard > miniFat.Length + 1L) throw new InvalidDataException("Mini FAT loop detected.");
                long off = (long)s * mss;
                int cnt = (int)Math.Min((long)mss, e.Size - pos);
                if (off + cnt > mini.Length) throw new InvalidDataException("Mini stream reference out of range.");
                Buffer.BlockCopy(mini, (int)off, r, (int)pos, cnt);
                pos += cnt;
                if (pos >= e.Size) break;
                if (s >= miniFat.Length) throw new InvalidDataException("Invalid mini FAT reference.");
                s = miniFat[s];
            }
            return r;
        }

        private int Off(uint s)
        {
            long off = ((long)s + 1) * ss;
            if (off + ss > d.Length) throw new InvalidDataException("Sector " + s + " beyond end of file (truncated archive?).");
            return (int)off;
        }

        private byte[] Chain(uint start, long size)
        {
            int cap = size > 0 ? (int)Math.Min(size, (long)d.Length) : 0;
            MemoryStream ms = new MemoryStream(cap);
            uint s = start; long guard = 0;
            while (s < MaxRegSect)
            {
                if (++guard > fat.Length + 1L) throw new InvalidDataException("FAT chain loop detected.");
                long off = ((long)s + 1) * ss;
                if (off >= d.Length) throw new InvalidDataException("Sector beyond end of file (truncated archive?).");
                ms.Write(d, (int)off, (int)Math.Min((long)ss, d.Length - off));
                if (size >= 0 && ms.Length >= size) break;
                if (s >= fat.Length) throw new InvalidDataException("Invalid FAT reference.");
                s = fat[s];
            }
            byte[] r = ms.ToArray();
            if (size >= 0 && r.Length > size) Array.Resize(ref r, (int)size);
            return r;
        }
    }

    public static class VwhConverter
    {
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private const string TsFormat = "yyyy-MM-dd HH:mm:ss.fff";

        // ---------- parsing ----------
        public static Archive Parse(byte[] data)
        {
            CompoundFile cf = new CompoundFile(data);
            Archive a = new Archive();

            List<int> idx = new List<int>();
            foreach (string n in cf.Names)
            {
                int k;
                if (n.StartsWith("T_", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(n.Substring(2), NumberStyles.None, Inv, out k)) idx.Add(k);
            }
            if (idx.Count == 0) throw new InvalidDataException("No trend streams (T_n) found - not a VisiWin trend archive?");
            idx.Sort();

            Dictionary<int, string[]> names = cf.Has("CONFIG")
                ? ReadConfig(cf.Read("CONFIG"), idx)
                : new Dictionary<int, string[]>();

            // Plausible record times: from 2000 (or the archive start) to one day from now.
            // Values outside mean an unknown archive layout, which must not give a CSV with wrong values.
            double minTime = new DateTime(2000, 1, 1).ToOADate();
            double maxTime = DateTime.Now.AddDays(1).ToOADate();
            if (cf.Has("ARCHIVE"))
            {
                byte[] ab = cf.Read("ARCHIVE");
                if (ab.Length < 20) throw new InvalidDataException("Unknown archive layout: ARCHIVE stream is too short - not converted to avoid wrong values.");
                double start = BitConverter.ToDouble(ab, 12);
                if (!(start >= minTime && start <= maxTime))
                    throw new InvalidDataException("Unknown archive layout: implausible archive start " + FormatOaDate(start) + " - not converted to avoid wrong values.");
                minTime = start - 1.0 / 86400;
            }

            foreach (int k in idx)
            {
                Trend t = ParseTrend(cf.Read("T_" + k), k, minTime, maxTime);
                string[] nv;
                if (names.TryGetValue(k, out nv)) { t.Name = nv[0]; t.Variable = nv[1]; }
                else { t.Name = "T_" + k; t.Variable = ""; }
                a.Trends.Add(t);
            }

            if (cf.Has(SamplePointStream)) ParseSamplePoints(cf.Read(SamplePointStream), a.SamplePoints);
            return a;
        }

        private static Trend ParseTrend(byte[] b, int k, double minTime, double maxTime)
        {
            if (b.Length < 52) throw new InvalidDataException("Stream T_" + k + " is too short.");
            int hs = (int)BitConverter.ToUInt32(b, 8);
            long count = BitConverter.ToUInt32(b, 32);
            int vs = (int)BitConverter.ToUInt32(b, 40);
            uint tc = BitConverter.ToUInt32(b, 48);
            uint version = BitConverter.ToUInt32(b, 0);
            if (version != 2 || hs < 52 || hs > b.Length)
                throw Unknown(k, "header version " + version + ", header size " + hs);

            string dt;
            switch ((tc << 4) | (uint)vs)
            {
                case (296 << 4) | 8: dt = "double"; break;
                case (310 << 4) | 4: dt = "int32"; break;
                case (307 << 4) | 2: dt = "int16"; break;
                case (305 << 4) | 1: dt = "byte"; break;
                default: throw Unknown(k, "data type " + tc + " with " + vs + " byte values");
            }

            // Older archives (e.g. 2018) prefix each record with the marker FE EF EF FE and 2 further bytes
            int pre = IsRecordMarker(b, hs) ? 6 : 0;
            int rs = pre + 12 + vs;                 // [prefix] + 8 byte time + 4 byte flags + value
            if (b.Length != hs + count * rs)
                throw Unknown(k, "stream size " + b.Length + " does not match " + count + " records of " + rs + " bytes");

            int n = (int)count;
            Trend t = new Trend();
            t.Index = k; t.DataType = dt;
            t.Times = new double[n]; t.Flags = new uint[n]; t.Values = new double[n];
            bool sorted = true;
            for (int i = 0; i < n; i++)
            {
                int o = hs + i * rs + pre;
                if (pre > 0 && !IsRecordMarker(b, o - pre))
                    throw Unknown(k, "record " + i + " has no FE EF EF FE marker");
                t.Times[i] = BitConverter.ToDouble(b, o);
                t.Flags[i] = BitConverter.ToUInt32(b, o + 8);
                if (!(t.Times[i] >= minTime && t.Times[i] <= maxTime))
                    throw Unknown(k, "record " + i + " has implausible time " + FormatOaDate(t.Times[i]));
                if ((t.Flags[i] & 0x00FFFFFFu) != 0)
                    throw Unknown(k, "record " + i + " has unknown flags 0x" + t.Flags[i].ToString("X8", Inv));
                switch (vs)
                {
                    case 8: t.Values[i] = BitConverter.ToDouble(b, o + 12); break;
                    case 4: t.Values[i] = BitConverter.ToInt32(b, o + 12); break;
                    case 2: t.Values[i] = BitConverter.ToInt16(b, o + 12); break;
                    default: t.Values[i] = b[o + 12]; break;
                }
                if (i > 0 && t.Times[i] < t.Times[i - 1]) sorted = false;
            }
            if (!sorted)
            {
                int[] perm = new int[n];
                for (int i = 0; i < n; i++) perm[i] = i;
                double[] keys = (double[])t.Times.Clone();
                Array.Sort(keys, perm);
                uint[] f2 = new uint[n]; double[] v2 = new double[n];
                for (int i = 0; i < n; i++) { f2[i] = t.Flags[perm[i]]; v2[i] = t.Values[perm[i]]; }
                t.Times = keys; t.Flags = f2; t.Values = v2;
            }
            return t;
        }

        private static bool IsRecordMarker(byte[] b, int p)
        {
            return p + 4 <= b.Length && b[p] == 0xFE && b[p + 1] == 0xEF && b[p + 2] == 0xEF && b[p + 3] == 0xFE;
        }

        private static InvalidDataException Unknown(int k, string detail)
        {
            return new InvalidDataException("Unknown archive layout in T_" + k + ": " + detail + " - not converted to avoid wrong values.");
        }

        private static string FormatOaDate(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d) || d < -657434 || d > 2958465) return d.ToString("R", Inv);
            return DateTime.FromOADate(d).ToString(TsFormat, Inv);
        }

        // CONFIG holds fixed-size records: [uint index][name, 58 wchar][variable ...]
        private static Dictionary<int, string[]> ReadConfig(byte[] c, List<int> indices)
        {
            int maxIndex = indices[indices.Count - 1];
            Dictionary<int, string[]> res = new Dictionary<int, string[]>();
            int p1 = -1, stride = 0;

            for (int p = 4; p + 120 <= c.Length && p1 < 0; p += 2)
            {
                if (!IsRecord(c, p, 1)) continue;
                if (maxIndex < 2) { p1 = p; break; }
                for (int q = p + 120; q + 120 <= c.Length && q - p <= 65536; q += 2)
                {
                    if (!IsRecord(c, q, 2)) continue;
                    int s = q - p;
                    if (maxIndex < 3 || (p + 2L * s + 120 <= c.Length && IsRecord(c, p + 2 * s, 3))) { p1 = p; stride = s; }
                    break;
                }
            }

            foreach (int k in indices)
            {
                int p = -1;
                if (p1 >= 0)
                {
                    long cand = p1 + (long)(k - 1) * stride;
                    if (cand + 120 <= c.Length && IsRecord(c, (int)cand, k)) p = (int)cand;
                }
                if (p < 0) p = Scan(c, k);
                if (p < 0) continue;
                res[k] = new string[] { ReadWStr(c, p, 58), ReadWStr(c, p + 116, 1024) };
            }
            return res;
        }

        private static int Scan(byte[] c, int k)
        {
            for (int p = 4; p + 120 <= c.Length; p += 2) if (IsRecord(c, p, k)) return p;
            return -1;
        }

        private static bool IsRecord(byte[] c, int p, int k)
        {
            if (p < 4 || p + 120 > c.Length) return false;
            if (BitConverter.ToUInt32(c, p - 4) != (uint)k) return false;
            return IsWChar(c, p) && IsWChar(c, p + 116);
        }

        private static bool IsWChar(byte[] c, int p)
        {
            return c[p] >= 0x20 && c[p] <= 0x7E && c[p + 1] == 0;
        }

        private static string ReadWStr(byte[] b, int p, int maxChars)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < maxChars && p + 2 * i + 1 < b.Length; i++)
            {
                char ch = (char)BitConverter.ToUInt16(b, p + 2 * i);
                if (ch == '\0') break;
                sb.Append(ch);
            }
            return sb.ToString();
        }

        // Name of the archive stream that holds the sample points (fixed by the VisiWin file format)
        private const string SamplePointStream = "NOTES";

        // Best effort - layout verified on an archive with a single sample point only
        private static void ParseSamplePoints(byte[] n, List<SamplePoint> list)
        {
            try
            {
                if (n.Length < 24) return;
                int count = (int)BitConverter.ToUInt32(n, 0);
                int pos = 24;
                for (int i = 0; i < count && pos + 20 <= n.Length; i++)
                {
                    double ts = BitConverter.ToDouble(n, pos + 8);
                    int len = (int)BitConverter.ToUInt32(n, pos + 16);
                    if (len < 0 || pos + 20 + 2L * len > n.Length) break;
                    SamplePoint sp = new SamplePoint();
                    sp.Time = ts;
                    sp.Text = Encoding.Unicode.GetString(n, pos + 20, len * 2).TrimEnd('\0');
                    list.Add(sp);
                    pos += 20 + len * 2;
                }
            }
            catch { }
        }

        // ---------- writing ----------
        public static long WriteVisiWin(Trend[] trends, int[] decimals, string path, string[] headers, long start, long end)
        {
            const long second = TimeSpan.TicksPerSecond;
            SortedSet<long> seconds = new SortedSet<long>();
            long[][] ticks = new long[trends.Length][];
            string[] formats = new string[trends.Length];
            for (int j = 0; j < trends.Length; j++)
            {
                Trend t = trends[j];
                ticks[j] = new long[t.Count];
                formats[j] = "F" + decimals[j].ToString(Inv);
                for (int i = 0; i < t.Count; i++)
                {
                    long tick = ToTicks(t.Times[i]);
                    if (tick != long.MinValue) tick -= tick % second;
                    ticks[j][i] = tick;
                    if (tick >= start && tick <= end) seconds.Add(tick);
                }
            }
            if (seconds.Count == 0) throw new InvalidDataException("No trend data in the VisiWin export range.");

            int[] ptr = new int[trends.Length];
            string[] values = new string[trends.Length];
            string tmp = path + ".tmp";
            try
            {
                using (StreamWriter w = new StreamWriter(tmp, false, Encoding.Unicode, 1 << 20))
                {
                    w.NewLine = "\r\n";
                    w.WriteLine(headers[0]);
                    w.WriteLine(headers[1]);
                    w.Write("Description:");
                    foreach (Trend t in trends) { w.Write(';'); w.Write(Q(t.Description, ';')); }
                    w.WriteLine();
                    foreach (long tick in seconds)
                    {
                        w.Write(new DateTime(tick).ToString("dd.MM.yyyy HH:mm:ss", Inv));
                        for (int j = 0; j < trends.Length; j++)
                        {
                            int p = ptr[j];
                            while (p < ticks[j].Length && ticks[j][p] <= tick)
                            {
                                if (ticks[j][p] != long.MinValue)
                                {
                                    double rounded = Math.Round(trends[j].Values[p], decimals[j], MidpointRounding.AwayFromZero);
                                    values[j] = " " + (rounded == 0 ? 0 : rounded).ToString(formats[j], Inv);
                                }
                                p++;
                            }
                            ptr[j] = p;
                            w.Write(';');
                            w.Write(values[j]);
                        }
                        w.WriteLine();
                    }
                }
                Commit(tmp, path);
            }
            catch { TryDelete(tmp); throw; }
            return seconds.Count;
        }

        public static long WriteLong(Archive a, string path, char d) { return WriteLong(a, path, d, true); }

        // samplePointColumn: append "Sample Point" column. A sample point goes to the first value row with exactly its
        // timestamp; if no value was recorded at that time, the sample point gets its own row.
        public static long WriteLong(Archive a, string path, char d, bool samplePointColumn)
        {
            int total = 0;
            foreach (Trend t in a.Trends) total += t.Count;

            double[] ts = new double[total];
            int[] ti = new int[total], ri = new int[total];
            int n = 0;
            for (int j = 0; j < a.Trends.Count; j++)
            {
                Trend t = a.Trends[j];
                for (int i = 0; i < t.Count; i++) { ts[n] = t.Times[i]; ti[n] = j; ri[n] = i; n++; }
            }
            int[] order = new int[total];
            for (int i = 0; i < total; i++) order[i] = i;
            Array.Sort(order, (x, y) => { int c = ts[x].CompareTo(ts[y]); return c != 0 ? c : x.CompareTo(y); });

            int m = a.Trends.Count;
            string[] tn = new string[m], tdesc = new string[m], tv = new string[m];
            for (int j = 0; j < m; j++)
            {
                tn[j] = Q(a.Trends[j].Name, d);
                tdesc[j] = Q(a.Trends[j].Description, d);
                tv[j] = Q(a.Trends[j].Variable, d);
            }

            string tmp = path + ".tmp";
            try
            {
                using (StreamWriter w = Open(tmp))
                {
                    string head = string.Join(d.ToString(), new string[] { "Timestamp", "Trend", "Description", "Variable", "Value", "Status" });
                    w.WriteLine(samplePointColumn ? head + d + "Sample Point" : head);

                    long[] nt; string[] nx;
                    SortedSamplePoints(a, out nt, out nx);
                    int np = 0;
                    long lastAttached = long.MinValue;
                    string empty = new string(d, 4);   // Trend..Status empty, then Sample Point

                    foreach (int x in order)
                    {
                        Trend t = a.Trends[ti[x]]; int i = ri[x];
                        string sp = "";
                        if (samplePointColumn)
                        {
                            long T = ToTicks(t.Times[i]);
                            // sample points before this row's time without own value row
                            while (np < nt.Length && T != long.MinValue && nt[np] < T)
                            {
                                w.WriteLine(new DateTime(nt[np]).ToString(TsFormat, Inv) + d + empty + d + Q(nx[np], d));
                                np++;
                            }
                            // sample points exactly at this time go to the first row of this timestamp
                            if (T != lastAttached)
                            {
                                while (np < nt.Length && nt[np] == T) { sp = JoinSamplePoint(sp, nx[np]); np++; }
                                if (sp.Length > 0) lastAttached = T;
                            }
                        }
                        w.Write(Ts(t.Times[i]));   w.Write(d);
                        w.Write(tn[ti[x]]);        w.Write(d);
                        w.Write(tdesc[ti[x]]);     w.Write(d);
                        w.Write(tv[ti[x]]);        w.Write(d);
                        w.Write(Num(t.Values[i])); w.Write(d);
                        if (samplePointColumn) { w.Write(Status(t.Flags[i])); w.Write(d); w.WriteLine(Q(sp, d)); }
                        else w.WriteLine(Status(t.Flags[i]));
                    }
                    // sample points after the last value
                    while (samplePointColumn && np < nt.Length)
                    {
                        w.WriteLine(new DateTime(nt[np]).ToString(TsFormat, Inv) + d + empty + d + Q(nx[np], d));
                        np++;
                    }
                }
                Commit(tmp, path);
            }
            catch { TryDelete(tmp); throw; }
            return total;
        }

        public static long WriteWide(Archive a, string path, char d, double intervalSeconds)
        { return WriteWide(a, path, d, intervalSeconds, true); }

        // samplePointColumn: append "Sample Point" column. With an interval, a sample point goes to the first row at or
        // after its timestamp (the row that contains everything recorded up to that time).
        public static long WriteWide(Archive a, string path, char d, double intervalSeconds, bool samplePointColumn)
        {
            if (intervalSeconds <= 0) return WriteWideEvents(a, path, d, samplePointColumn);
            double min = double.MaxValue, max = double.MinValue;
            foreach (Trend t in a.Trends)
                for (int i = 0; i < t.Count; i++)
                {
                    double v = t.Times[i];
                    if (v >= -657434.0 && v <= 2958465.0) { if (v < min) min = v; if (v > max) max = v; }
                }
            if (min > max) throw new InvalidDataException("Archive contains no valid timestamps.");

            long step = (long)Math.Round(intervalSeconds * TimeSpan.TicksPerSecond);
            long first = DateTime.FromOADate(min).Ticks; first = ((first + step - 1) / step) * step;
            long last = (DateTime.FromOADate(max).Ticks / step) * step;
            if (last < first) last = first;
            long rows = (last - first) / step + 1;
            if (rows > 20000000) throw new InvalidOperationException("Too many rows (" + rows + "); use a larger -IntervalSeconds.");

            int m = a.Trends.Count;
            int[] ptr = new int[m];
            for (int j = 0; j < m; j++) ptr[j] = -1;

            string tmp = path + ".tmp";
            try
            {
                using (StreamWriter w = Open(tmp))
                {
                    w.Write("Timestamp");
                    foreach (Trend t in a.Trends)
                    {
                        string h = !string.IsNullOrEmpty(t.Header) ? t.Header
                                 : (t.Variable.Length > 0 ? t.Name + " | " + t.Variable : t.Name);
                        w.Write(d);
                        w.Write(Q(h, d));
                    }
                    if (samplePointColumn) { w.Write(d); w.Write("Sample Point"); }
                    w.WriteLine();

                    // sample points -> row index (first row at or after the sample point time, clamped to the file)
                    Dictionary<long, string> rowSamplePoints = new Dictionary<long, string>();
                    if (samplePointColumn)
                    {
                        long[] nt; string[] nx;
                        SortedSamplePoints(a, out nt, out nx);
                        for (int q = 0; q < nt.Length; q++)
                        {
                            long r0 = nt[q] <= first ? 0 : (nt[q] - first + step - 1) / step;
                            if (r0 > rows - 1) r0 = rows - 1;
                            string cur0;
                            rowSamplePoints.TryGetValue(r0, out cur0);
                            rowSamplePoints[r0] = JoinSamplePoint(cur0, nx[q]);
                        }
                    }

                    for (long r = 0; r < rows; r++)
                    {
                        DateTime dt = new DateTime(first + r * step);
                        double oa = dt.ToOADate();
                        w.Write(dt.ToString(TsFormat, Inv));
                        for (int j = 0; j < m; j++)
                        {
                            Trend t = a.Trends[j];
                            int p = ptr[j];
                            while (p + 1 < t.Count && t.Times[p + 1] <= oa) p++;
                            ptr[j] = p;
                            w.Write(d);
                            if (p >= 0) w.Write(Num(t.Values[p]));
                        }
                        if (samplePointColumn)
                        {
                            string nv;
                            w.Write(d);
                            if (rowSamplePoints.TryGetValue(r, out nv)) w.Write(Q(nv, d));
                        }
                        w.WriteLine();
                    }
                }
                Commit(tmp, path);
            }
            catch { TryDelete(tmp); throw; }
            return rows;
        }

        // One row per recorded timestamp (all trends, rounded to 1 ms), one column per trend.
        // Each cell holds the trend's value at that time (last recorded value carried forward,
        // VisiWin stores values on change only). Cells before a trend's first value stay empty.
        private static long WriteWideEvents(Archive a, string path, char d, bool samplePointColumn)
        {
            long[] nt = new long[0]; string[] nx = new string[0];
            if (samplePointColumn) SortedSamplePoints(a, out nt, out nx);
            int m = a.Trends.Count;
            long[][] ticks = new long[m][];
            int total = 0;
            for (int j = 0; j < m; j++)
            {
                Trend t = a.Trends[j];
                long[] k = new long[t.Count];
                for (int i = 0; i < t.Count; i++) { k[i] = ToTicks(t.Times[i]); if (k[i] != long.MinValue) total++; }
                ticks[j] = k;
            }
            if (total == 0) throw new InvalidDataException("Archive contains no valid timestamps.");

            // every sample point timestamp also gets a row (values carried forward to that time)
            long[] all = new long[total + nt.Length];
            int n = 0;
            for (int j = 0; j < m; j++)
                foreach (long k in ticks[j]) if (k != long.MinValue) all[n++] = k;
            foreach (long k in nt) all[n++] = k;
            Array.Sort(all);
            int rows = 0;
            for (int i = 0; i < all.Length; i++)
                if (i == 0 || all[i] != all[i - 1]) all[rows++] = all[i];

            int[] ptr = new int[m];
            string[] cur = new string[m];
            for (int j = 0; j < m; j++) { ptr[j] = -1; cur[j] = ""; }
            string ds = d.ToString();

            string tmp = path + ".tmp";
            try
            {
                using (StreamWriter w = Open(tmp))
                {
                    w.Write("Timestamp");
                    foreach (Trend t in a.Trends)
                    {
                        string h = !string.IsNullOrEmpty(t.Header) ? t.Header
                                 : (t.Variable.Length > 0 ? t.Name + " | " + t.Variable : t.Name);
                        w.Write(d);
                        w.Write(Q(h, d));
                    }
                    if (samplePointColumn) { w.Write(d); w.Write("Sample Point"); }
                    w.WriteLine();
                    int np = 0;

                    for (int r = 0; r < rows; r++)
                    {
                        long T = all[r];
                        w.Write(new DateTime(T).ToString(TsFormat, Inv));
                        for (int j = 0; j < m; j++)
                        {
                            long[] k = ticks[j];
                            int p = ptr[j];
                            int last = -1;
                            while (p + 1 < k.Length && (k[p + 1] == long.MinValue || k[p + 1] <= T))
                            {
                                p++;
                                if (k[p] != long.MinValue) last = p;
                            }
                            ptr[j] = p;
                            if (last >= 0) cur[j] = Num(a.Trends[j].Values[last]);
                            w.Write(ds);
                            w.Write(cur[j]);
                        }
                        if (samplePointColumn)
                        {
                            string sp = "";
                            while (np < nt.Length && nt[np] <= T) { sp = JoinSamplePoint(sp, nx[np]); np++; }
                            w.Write(ds);
                            w.Write(Q(sp, d));
                        }
                        w.WriteLine();
                    }
                }
                Commit(tmp, path);
            }
            catch { TryDelete(tmp); throw; }
            return rows;
        }

        private static long ToTicks(double oa)
        {
            if (double.IsNaN(oa) || oa < -657434.0 || oa > 2958465.0) return long.MinValue;
            try { return DateTime.FromOADate(oa).Ticks; }   // FromOADate rounds to 1 ms
            catch (ArgumentException) { return long.MinValue; }
        }

        // Separate sample points file; nothing is written (and 0 returned) when the archive has no sample points
        public static int WriteSamplePoints(Archive a, string path, char d)
        {
            if (a.SamplePoints.Count == 0) return 0;
            List<SamplePoint> points = new List<SamplePoint>(a.SamplePoints);
            points.Sort((x, y) => x.Time.CompareTo(y.Time));
            string tmp = path + ".tmp";
            try
            {
                using (StreamWriter w = Open(tmp))
                {
                    w.WriteLine("Timestamp" + d + "Sample Point");
                    foreach (SamplePoint n in points) w.WriteLine(Ts(n.Time) + d + Q(n.Text, d));
                }
                Commit(tmp, path);
            }
            catch { TryDelete(tmp); throw; }
            return points.Count;
        }

        // Valid sample points sorted by time (1 ms resolution, same as the data timestamps)
        private static void SortedSamplePoints(Archive a, out long[] ticks, out string[] texts)
        {
            List<KeyValuePair<long, string>> l = new List<KeyValuePair<long, string>>();
            foreach (SamplePoint n in a.SamplePoints)
            {
                long k = ToTicks(n.Time);
                if (k != long.MinValue) l.Add(new KeyValuePair<long, string>(k, n.Text ?? ""));
            }
            l.Sort((x, y) => x.Key.CompareTo(y.Key));
            ticks = new long[l.Count]; texts = new string[l.Count];
            for (int i = 0; i < l.Count; i++) { ticks[i] = l[i].Key; texts[i] = l[i].Value; }
        }

        // Several sample points on the same row are joined with " | "
        private static string JoinSamplePoint(string current, string add)
        {
            return string.IsNullOrEmpty(current) ? add : current + " | " + add;
        }

        // ---------- helpers ----------
        private static StreamWriter Open(string path)
        {
            // CRLF on every platform, so CSV files are identical on Windows and Linux
            StreamWriter w = new StreamWriter(path, false, new UTF8Encoding(true), 1 << 20);
            w.NewLine = "\r\n";
            return w;
        }

        private static void Commit(string tmp, string path)
        {
            if (File.Exists(path)) File.Delete(path);
            File.Move(tmp, path);
        }

        private static void TryDelete(string p)
        {
            try { if (File.Exists(p)) File.Delete(p); } catch { }
        }

        private static string Ts(double oa)
        {
            if (double.IsNaN(oa) || double.IsInfinity(oa)) return "";
            try { return DateTime.FromOADate(oa).ToString(TsFormat, Inv); }
            catch (ArgumentException) { return ""; }
        }

        // Values are written exactly as the PLC delivered them - no rounding, no scientific notation,
        // no localised decimal separator. VisiWin stores REAL (float32) process values as double; the
        // float32 value is written in its shortest exact form (20.3434, not 20.343399047851562).
        private static string Num(double v)
        {
            if (double.IsNaN(v)) return "NaN";
            if (double.IsPositiveInfinity(v)) return "Infinity";
            if (double.IsNegativeInfinity(v)) return "-Infinity";
            if (v == 0) return "0";
            if (v == Math.Floor(v) && Math.Abs(v) < 1e15) return ((long)v).ToString(Inv);

            float f = (float)v;
            if ((double)f == v)
            {
                for (int p = 6; p <= 9; p++)
                {
                    string s = f.ToString("G" + p, Inv);
                    float back;
                    if (float.TryParse(s, NumberStyles.Float, Inv, out back) && back == f) return Plain(s);
                }
            }
            for (int p = 15; p <= 17; p++)
            {
                string s = v.ToString("G" + p, Inv);
                double back;
                if (double.TryParse(s, NumberStyles.Float, Inv, out back) && back == v) return Plain(s);
            }
            return Plain(v.ToString("G17", Inv));
        }

        // "1.2345E-05" -> "0.000012345", "1.5E+15" -> "1500000000000000"
        private static string Plain(string s)
        {
            int e = s.IndexOfAny(new char[] { 'E', 'e' });
            if (e < 0) return s;
            bool neg = s[0] == '-';
            string m = s.Substring(neg ? 1 : 0, e - (neg ? 1 : 0));
            int exp = int.Parse(s.Substring(e + 1), NumberStyles.AllowLeadingSign, Inv);
            int dot = m.IndexOf('.');
            string digits = dot < 0 ? m : m.Remove(dot, 1);
            int intLen = (dot < 0 ? m.Length : dot) + exp;
            string r;
            if (intLen <= 0) r = "0." + new string('0', -intLen) + digits;
            else if (intLen >= digits.Length) r = digits + new string('0', intLen - digits.Length);
            else r = digits.Substring(0, intLen) + "." + digits.Substring(intLen);
            return (neg ? "-" : "") + r;
        }

        private static string Status(uint f)
        {
            if (f == 0) return "";
            if (f == 0x90000000u) return "archive_start";
            if (f == 0x80000000u) return "interruption";
            return "0x" + f.ToString("X8", Inv);
        }

        private static string Q(string s, char d)
        {
            if (string.IsNullOrEmpty(s)) return "";
            if (s.IndexOf(d) >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\n') >= 0 || s.IndexOf('\r') >= 0)
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }
    }
}
'@

    Add-Type -AssemblyName System.IO.Compression
    if (-not ('VisiWin7.VwhConverter' -as [type])) {
        Add-Type -TypeDefinition $source -Language CSharp
    }

    # ---------- helper functions ----------

    function Test-OleSignature([byte[]] $Data) {
        return ($Data.Length -ge 8 -and $Data[0] -eq 0xD0 -and $Data[1] -eq 0xCF -and $Data[2] -eq 0x11 -and $Data[3] -eq 0xE0)
    }

    # Returns the OLE container bytes, unpacking a .zip if necessary
    function Read-AllBytesShared([string] $File) {
        for ($attempt = 1; ; $attempt++) {
            try {
                # FileShare.ReadWrite|Delete: also reads archives VisiWin still has open
                $fs = New-Object System.IO.FileStream($File, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read,
                                                      ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete),
                                                      1048576)
                try {
                    $ms = New-Object System.IO.MemoryStream([int][Math]::Min($fs.Length, [int]::MaxValue))
                    $fs.CopyTo($ms, 1048576)
                    return , $ms.ToArray()
                }
                finally { $fs.Dispose() }
            }
            catch [System.IO.FileNotFoundException], [System.UnauthorizedAccessException] { throw }
            catch [System.IO.IOException] {
                if ($attempt -ge $RetryCount) { throw }
                Write-Log -Level Debug "Read failed ($($_.Exception.Message)), retry $attempt/$($RetryCount - 1): $File"
                Start-Sleep -Seconds (2 * $attempt)
            }
        }
    }

    function Get-VwhOleBytes([string] $File) {
        $bytes = Read-AllBytesShared $File
        if ($bytes.Length -ge 4 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B -and $bytes[2] -eq 3 -and $bytes[3] -eq 4) {
            $zip = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $bytes)),
                                                               [System.IO.Compression.ZipArchiveMode]::Read)
            try {
                $entries = @($zip.Entries | Sort-Object { $_.Name -notmatch '(?i)\.vwh$' }, { - $_.Length })
                foreach ($entry in $entries) {
                    if ($entry.Length -lt 512) { continue }
                    $src = $entry.Open()
                    $ms = New-Object System.IO.MemoryStream
                    try { $src.CopyTo($ms) } finally { $src.Dispose() }
                    $data = $ms.ToArray()
                    if (Test-OleSignature $data) { return , $data }
                }
            }
            finally { $zip.Dispose() }
            throw 'ZIP contains no VisiWin trend archive (OLE compound file).'
        }
        return , $bytes
    }

    # Finds the XML trend definition for an archive (or $null)
    function Find-TrendXml([System.IO.FileInfo] $File, [string] $BaseName) {
        if ($XmlDescriptions -eq 'Off') { return $null }
        $candidates = New-Object System.Collections.Generic.List[string]
        if ($xmlRoot) {
            if ([System.IO.File]::Exists($xmlRoot)) { return $xmlRoot }
            $candidates.Add([System.IO.Path]::Combine($xmlRoot, $BaseName + '.xml'))
        }
        $candidates.Add([System.IO.Path]::Combine($File.DirectoryName, $BaseName + '.xml'))
        $candidates.Add([System.IO.Path]::Combine($File.DirectoryName, $BaseName + '.vwh.xml'))
        foreach ($c in $candidates) { if ([System.IO.File]::Exists($c)) { return $c } }
        return $null
    }

    function Read-TrendCurves([string] $XmlFile) {
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.Load($XmlFile)                       # detects UTF-8 / UTF-16 automatically
        return $doc.SelectNodes("//*[local-name()='TrendCurve']")
    }

    # Reads <TrendCurve><Trend>..</Trend><Description>..</Description></TrendCurve> into a hashtable
    $xmlCache = @{}
    function Get-TrendDescriptions([string] $XmlFile) {
        if ($xmlCache.ContainsKey($XmlFile)) { return $xmlCache[$XmlFile] }
        $map = @{}
        foreach ($node in (Read-TrendCurves $XmlFile)) {
            $n = $node.SelectSingleNode("*[local-name()='Trend']")
            $d = $node.SelectSingleNode("*[local-name()='Description']")
            if ($null -ne $n -and $null -ne $d) {
                $name = $n.InnerText.Trim(); $desc = $d.InnerText.Trim()
                if ($name -and $desc) { $map[$name] = $desc }
            }
        }
        $xmlCache[$XmlFile] = $map
        return $map
    }

    function Get-VisiWinProfile($Archive, [string] $XmlFile, [string[]] $Headers) {
        $byName = @{}
        foreach ($t in $Archive.Trends) { $byName[$t.Name] = $t }
        $selected = New-Object 'System.Collections.Generic.List[VisiWin7.Trend]'
        $decimals = New-Object 'System.Collections.Generic.List[int]'
        foreach ($node in (Read-TrendCurves $XmlFile)) {
            $name = $node.SelectSingleNode("*[local-name()='Trend']")
            $desc = $node.SelectSingleNode("*[local-name()='Description']")
            $precision = $node.SelectSingleNode("*[local-name()='DecPointValue']")
            $digits = 0
            if ($null -eq $name) { throw "XML profile '$XmlFile' contains a trend curve without a Trend element." }
            $key = $name.InnerText.Trim()
            if (-not $byName.ContainsKey($key)) {
                throw "XML profile '$XmlFile' contains trend '$key', which was not found in the archive."
            }
            if ($null -eq $precision -or -not [int]::TryParse($precision.InnerText, [ref]$digits) -or $digits -lt 0 -or $digits -gt 15) {
                throw "Invalid DecPointValue for '$key' in '$XmlFile' (expected 0-15)."
            }
            $trend = $byName[$key]
            if ($null -ne $desc) { $trend.Description = $desc.InnerText }
            $selected.Add($trend)
            $decimals.Add($digits)
        }
        if ($selected.Count -eq 0) { throw "XML profile '$XmlFile' contains no trend curves." }
        foreach ($line in $Headers) {
            if (($line -split ';(?=(?:[^"]*"[^"]*")*[^"]*$)').Count -ne ($selected.Count + 1)) {
                throw "VisiWin header column count does not match the $($selected.Count) trends in '$XmlFile'."
            }
        }
        return @{ Trends = $selected.ToArray(); Decimals = $decimals.ToArray() }
    }

    # "Active.ActProcVal.All<.Feeder[0].ActFeedRate>" -> "Feeder[0].ActFeedRate"
    function Get-ShortVariable([string] $Variable) {
        if ($Variable -match '[<{]\.?(.*?)[>}]') { return $Matches[1] }
        return $Variable
    }

    # Sets Description and Header on every trend
    function Set-TrendHeaders($Archive, [hashtable] $Descriptions) {
        $trends = @($Archive.Trends)
        foreach ($t in $trends) {
            if ($Descriptions -and $Descriptions.ContainsKey($t.Name)) { $t.Description = $Descriptions[$t.Name] }
        }

        $labels = @{}
        $descCount = @{}
        foreach ($t in $trends) { if ($t.Description) { $descCount[$t.Description] = 1 + [int]$descCount[$t.Description] } }

        foreach ($t in $trends) {
            $short = Get-ShortVariable $t.Variable
            if (-not $short) { $short = $t.Name }
            switch ($ColumnHeader) {
                'Description' {
                    if ($t.Description) {
                        if ($descCount[$t.Description] -gt 1) { $h = "$($t.Description) ($short)" } else { $h = $t.Description }
                    }
                    else { $h = $short }
                }
                'NameAndDescription' {
                    if ($t.Description) { $h = "$($t.Name) | $($t.Description)" } else { $h = "$($t.Name) | $short" }
                }
                'Name'     { $h = $t.Name }
                'Variable' { $h = $short }
            }
            $labels[$t.Index] = $h
        }

        # guarantee unique headers
        $seenHeaders = @{}
        foreach ($t in $trends) { $h = $labels[$t.Index]; $seenHeaders[$h] = 1 + [int]$seenHeaders[$h] }
        foreach ($t in $trends) {
            $h = $labels[$t.Index]
            if ($seenHeaders[$h] -gt 1 -and $h -ne $t.Name) { $h = "$h [$($t.Name)]" }
            $t.Header = $h
        }
    }

    # ---------- path handling (local, mapped drive, UNC) ----------

    # Converts any user path into a plain file-system path, independent of the current PS location
    function Resolve-FsPath([string] $InputPath) {
        # Spaces inside the path are kept as they are; only surrounding whitespace and quotes are removed
        $p = $InputPath.Trim()
        if ($p.Length -ge 2 -and (($p[0] -eq '"' -and $p[-1] -eq '"') -or ($p[0] -eq "'" -and $p[-1] -eq "'"))) {
            $p = $p.Substring(1, $p.Length - 2).Trim()
        }
        $p = $p.Trim('"')        # cmd / Task Scheduler: "\\srv\my share\" arrives as \\srv\my share"
        if ($p.Contains('"')) {
            throw ("Invalid path '$InputPath'. A quoted path ending in a backslash (""\\srv\my share\"") swallows the " +
                   "following arguments (cmd / Task Scheduler / program call). " +
                   "Remove the trailing backslash or double it (""\\srv\my share\\"").")
        }
        $p = $p.Replace([char]0x00A0, ' ')    # non-breaking spaces from copied e-mail / web text
        if ($p -match '^(?i)file:') {
            # file://server/my%20share/folder or file:///C:/my%20folder (copied from browser / Explorer)
            $uri = $null
            if ([System.Uri]::TryCreate($p, [System.UriKind]::Absolute, [ref]$uri) -and $uri.IsFile) { $p = $uri.LocalPath }
        }
        elseif ($p -match '%20' -and -not (Test-Path -LiteralPath ('Microsoft.PowerShell.Core\FileSystem::' + $p))) {
            $p = $p -replace '%20', ' '      # URL-encoded spaces, only if the literal name does not exist
        }
        $p = $p -replace '^(?i)(Microsoft\.PowerShell\.Core\\)?FileSystem::', ''
        if (-not $onWindows) {
            # Linux / macOS: no UNC paths (mount SMB shares, e.g. /mnt/trend); relative and ~ paths are resolved
            if (-not [System.IO.Path]::IsPathRooted($p)) {
                $p = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
            }
            if ($p.Length -gt 1) { $p = $p.TrimEnd('/') }
            return $p
        }
        if ($p -match '^(?i)[\\/]{2}\?[\\/]UNC[\\/]') { $p = '\\' + $p.Substring(8) }   # \\?\UNC\server\share
        elseif ($p -match '^[\\/]{2}\?[\\/]') { $p = $p.Substring(4) }                  # \\?\C:\...
        if ($p -match '^[\\/]{2}[^\\/?]') {                                             # \\server\... or //server/...
            $p = '\\' + ($p.Substring(2) -replace '/', '\')
        }
        elseif (-not [System.IO.Path]::IsPathRooted($p) -or $p -match '^[\\/][^\\/]') {
            # relative or "\folder": resolve against the current FileSystem location
            $p = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
        }
        if ($p.Length -gt 3 -and $p -notmatch '^\\\\[^\\]+\\[^\\]+\\?$') { $p = $p.TrimEnd('\', '/') }
        return $p
    }

    function Test-UncPath([string] $P) { return $onWindows -and $P.StartsWith('\\') }

    # "\\server\share\a\b" -> "\\server\share"
    function Get-UncShare([string] $P) {
        if ($P -match '^(\\\\[^\\]+\\[^\\]+)') { return $Matches[1] }
        return $null
    }

    # With -Credential: authenticate once per server/share via a temporary PSDrive
    $connectedShares = @{}
    $tempDrives = New-Object System.Collections.Generic.List[string]
    function Connect-UncShare([string] $P) {
        if ($Credential -eq [System.Management.Automation.PSCredential]::Empty) { return }
        if (-not (Test-UncPath $P)) { return }
        $share = Get-UncShare $P
        if (-not $share -or $connectedShares.ContainsKey($share)) { return }
        $connectedShares[$share] = $true
        $name = 'VwhShare' + $connectedShares.Count + '_' + $PID
        try {
            New-PSDrive -Name $name -PSProvider FileSystem -Root $share -Credential $Credential -Scope Script `
                        -ErrorAction Stop | Out-Null
            $tempDrives.Add($name)
            Write-Log -Level Debug "Connected $share as $($Credential.UserName)"
        }
        catch {
            Write-Log -Level Warning ("Could not connect '$share' as $($Credential.UserName): $($_.Exception.Message)" +
                           " (error 1219 = already connected with other credentials; use 'net use' to disconnect first)")
        }
    }

    function Get-AccessHint([string] $P) {
        $h = ''
        if ($P.Contains('  ') -or $P -ne $P.Trim()) { $h = ' Hint: the path contains double or leading/trailing spaces - check the exact folder name.' }
        if (Test-UncPath $P) {
            return ' - check server name, share name, permissions and network/VPN; use -User for another account.' + $h
        }
        if ($P -match '^[A-Za-z]:' -and -not (Test-Path -LiteralPath ($P.Substring(0, 2) + '\'))) {
            return " - drive $($P.Substring(0, 2)) is not mapped in this session (elevated sessions do not see user drive mappings; use the UNC path)." + $h
        }
        return $h
    }

    # Relative folder of $Dir below $Root ('' if not below it)
    function Get-RelativeDir([string] $Root, [string] $Dir) {
        $r = $Root.TrimEnd($sep); $d = $Dir.TrimEnd($sep)
        if ($d.Length -gt $r.Length -and $d.StartsWith($r + $sep, $pathComparison)) {
            return $d.Substring($r.Length + 1)
        }
        return ''
    }

    # ---------- -User: ask for the password once ----------
    if ($User -and -not $onWindows) {
        Write-Log -Level Warning "-User is only supported on Windows and is ignored. Mount the share with the required account instead (e.g. mount -t cifs)."
        $User = $null
    }
    if ($User -and $Credential -eq [System.Management.Automation.PSCredential]::Empty) {
        $Credential = $null
        try { $Credential = Get-Credential -UserName $User -Message "Password for $User (network shares)" } catch { }
        if (-not $Credential) {
            Write-Log -Level Error "No password entered for $User - aborted."
            throw "No password entered for $User."
        }
        Write-Log "Network account: $($Credential.UserName)"
    }

    # ---------- resolve output / XML locations ----------

    $scriptDir = Get-AppFolder

    $outRoot = $null
    if (-not $NextToSource) {
        if ($OutputDirectory) {
            $outRoot = Resolve-FsPath $OutputDirectory
            Connect-UncShare $outRoot
        }
        else {
            $outRoot = [System.IO.Path]::Combine($scriptDir, 'CSV')
        }
    }

    $xmlRoot = $null
    if ($XmlPath -and $XmlDescriptions -ne 'Off') {
        $xmlRoot = Resolve-FsPath $XmlPath
        Connect-UncShare $xmlRoot
        if (-not ([System.IO.File]::Exists($xmlRoot) -or [System.IO.Directory]::Exists($xmlRoot))) {
            Write-Log -Level Warning "XmlPath not found or not accessible: $xmlRoot$(Get-AccessHint $xmlRoot)"
        }
    }

    if ($Format -eq 'VisiWin') {
        $visiWinHeaderFile = Resolve-FsPath $VisiWinHeaderPath
        Connect-UncShare $visiWinHeaderFile
        $reader = [System.IO.File]::OpenText($visiWinHeaderFile)
        try { $visiWinHeaders = [string[]]@($reader.ReadLine(), $reader.ReadLine()) }
        finally { $reader.Dispose() }
        if (-not $visiWinHeaders[0] -or -not $visiWinHeaders[1] -or
            -not $visiWinHeaders[0].StartsWith('Name:;', [StringComparison]::Ordinal) -or
            -not $visiWinHeaders[1].StartsWith('Unit:;', [StringComparison]::Ordinal)) {
            throw "VisiWin header file '$visiWinHeaderFile' must begin with Name: and Unit: rows."
        }
    }

    # ---------- open log file ----------
    if (-not $NoLog) {
        if ($LogPath) { $logTarget = Resolve-FsPath $LogPath; Connect-UncShare $logTarget }
        else          { $logTarget = [System.IO.Path]::Combine($scriptDir, 'Logs') }
        Open-Log $logTarget
        if ($logFile) { Write-Host "Log file: $logFile" -ForegroundColor DarkGray }
    }
    Write-Log ('Params {0}' -f (Format-Parameters $PSBoundParameters))
    if ($outRoot) { Write-Log "Output folder: $outRoot" } else { Write-Log 'Output folder: next to each archive' }
    if ($xmlRoot) { Write-Log "XML path: $xmlRoot" }

    $pattern = '(?i)\.vwh(\.zip)?$'
    $jobs = New-Object System.Collections.Generic.List[object]

    # Queues the archives of the given sources (from process, or from end when process did not run)
    function Add-SourceJobs([string[]] $Path) {
        $pathList = @($Path)
        if ($RemainingArguments -and -not $script:remainingHandled) {
            $script:remainingHandled = $true
            $unknown = @($RemainingArguments | Where-Object { $_ -match '^-[A-Za-z]' })
            if ($unknown.Count -gt 0) {
                Write-Log -Level Error ("Unknown parameter(s): {0}" -f ($unknown -join ', '))
                throw ("Unknown parameter(s): {0}. See: {1} -Help" -f ($unknown -join ', '), $ScriptName)
            }
            # several sources given as separate arguments: "\\hmi01\Trend Data" "\\hmi02\Trend Data"
            $allPaths = $true
            foreach ($r in $RemainingArguments) {
                $t = $null
                try { $t = Resolve-FsPath $r } catch { }
                if (-not ($t -and ([System.IO.Directory]::Exists($t) -or [System.IO.File]::Exists($t) -or $t -match '[\*\?]'))) { $allPaths = $false; break }
            }
            $joined = (@($pathList)[-1] + ' ' + ($RemainingArguments -join ' '))
            $test = $null
            try { $test = Resolve-FsPath $joined } catch { }
            if ($allPaths) {
                $pathList = @($pathList) + @($RemainingArguments)
                Write-Log -Level Debug ("Additional sources: {0}" -f ($RemainingArguments -join ' | '))
            }
            elseif ($test -and ([System.IO.Directory]::Exists($test) -or [System.IO.File]::Exists($test))) {
                Write-Log -Level Warning ("Unquoted path with spaces detected, using '$joined'. " +
                                          'Please put paths with spaces in double quotes: "\\server\my share\folder".')
                $pathList[-1] = $joined
            }
            else {
                $pieces = (@(@($pathList)[-1]) + @($RemainingArguments)) -join "', '"
                $msg = "Path not found or path with spaces not quoted. Received separate pieces: '$pieces'. Use for example: $ScriptName ""$joined"" (or check that each source exists)"
                Write-Log -Level Error $msg
                throw $msg
            }
        }

        foreach ($raw in $pathList) {
            if ([string]::IsNullOrWhiteSpace($raw)) { continue }
            $p = Resolve-FsPath $raw
            Connect-UncShare $p

            $items = @()
            if ([System.IO.Directory]::Exists($p)) {
                $items = @(New-Object System.IO.DirectoryInfo($p))
            }
            elseif ([System.IO.File]::Exists($p)) {
                $items = @(New-Object System.IO.FileInfo($p))
            }
            elseif ($p -match '[\*\?\[]') {
                # wildcard; provider-qualified so it works on UNC from any current location
                $items = @(Get-Item -Path ('Microsoft.PowerShell.Core\FileSystem::' + $p) -Force -ErrorAction SilentlyContinue)
            }

            if ($items.Count -eq 0) { Write-Log -Level Warning "Path not found or not accessible: $p$(Get-AccessHint $p)"; continue }

            foreach ($item in $items) {
                if ($item -is [System.IO.DirectoryInfo]) {
                    $root = $item.FullName
                    $enumErrors = $null
                    Get-ChildItem -LiteralPath ('Microsoft.PowerShell.Core\FileSystem::' + $root) -File -Recurse:$Recurse -Force `
                                  -ErrorAction SilentlyContinue -ErrorVariable enumErrors |
                        Where-Object { $_.Name -match $pattern } |
                        ForEach-Object { $jobs.Add([pscustomobject]@{ File = $_; Root = $root }) }
                    Write-Log "Scanned $root (recurse: $([bool]$Recurse))" -Level Debug
                    foreach ($e in @($enumErrors)) {
                        if ($e) { Write-Log -Level Warning "Not readable, skipped: $($e.TargetObject) ($($e.Exception.Message))" }
                    }
                }
                elseif ($item.Name -match $pattern) {
                    $jobs.Add([pscustomobject]@{ File = $item; Root = $item.DirectoryName })
                    Write-Log "Queued: $($item.FullName)" -Level Debug
                }
                else {
                    Write-Log -Level Warning "Not a *.vwh / *.vwh.zip file, skipped: $($item.FullName)"
                }
            }
        }
    }
    $script:processRan = $false
}

process {
    if ($script:helpMode) { return }
    $script:processRan = $true
    Add-SourceJobs $Path
}

end {
    if ($script:helpMode) { return }
    # Windows PowerShell 5.1 started with -File expects pipeline input; without input objects the process block
    # does not run, so the -Path arguments are queued here
    if (-not $script:processRan) { Add-SourceJobs $Path }
    try {
    Write-Log "Files found: $($jobs.Count)"
    if ($jobs.Count -eq 0) { Write-Log -Level Warning 'No *.vwh / *.vwh.zip files found.'; return }

    if ($outRoot) { Write-Log -Level Debug "Output folder: $outRoot" }
    $seen  = New-Object 'System.Collections.Generic.HashSet[string]' ($pathComparer)
    $delim = [char]$Delimiter
    $n = 0

    foreach ($job in $jobs) {
        $n++
        $f = $job.File
        Write-Progress -Activity 'Converting VisiWin archives' -Status "$n / $($jobs.Count): $($f.Name)" `
                       -PercentComplete (100 * ($n - 1) / $jobs.Count)

        $base = $f.Name -replace $pattern, ''

        if ($outRoot) {
            $rel = Get-RelativeDir $job.Root $f.DirectoryName
            $outDir = [System.IO.Path]::Combine($outRoot, $rel)
        }
        else { $outDir = $f.DirectoryName }

        $csv = [System.IO.Path]::Combine($outDir, $base + '.csv')

        if ($Format -eq 'VisiWin' -and $csv.Equals($visiWinHeaderFile, $pathComparison)) {
            throw "Output '$csv' would overwrite the VisiWin header file. Choose another output directory."
        }

        if (-not $seen.Add($csv)) { $stats.Skipped++; Write-Log -Level Warning "Skipped '$($f.FullName)': another archive already maps to '$csv'."; continue }
        # ---------- already converted? ----------
        $action = 'Convert'
        if ([System.IO.File]::Exists($csv)) {
            $csvTime = [System.IO.File]::GetLastWriteTimeUtc($csv)
            $srcTime = $f.LastWriteTimeUtc
            if ($ForceOverride) {
                $action = 'Override'
            }
            elseif ($SkipExisting -or $csvTime -ge $srcTime) {
                $stats.UpToDate++
                Write-Log -Level Debug ('SKIP   {0} (already converted: {1}, CSV {2:yyyy-MM-dd HH:mm:ss}, archive {3:yyyy-MM-dd HH:mm:ss})' -f `
                                        $f.FullName, $csv, $csvTime.ToLocalTime(), $srcTime.ToLocalTime())
                continue
            }
            else {
                $action = 'Update'
                Write-Log -Level Debug ('Archive changed after conversion (archive {0:yyyy-MM-dd HH:mm:ss} > CSV {1:yyyy-MM-dd HH:mm:ss}): {2}' -f `
                                        $srcTime.ToLocalTime(), $csvTime.ToLocalTime(), $f.FullName)
            }
        }

        $whatIfText = switch ($action) { 'Override' { "Overwrite $csv" } 'Update' { "Update $csv (archive changed)" } default { "Convert to $csv" } }
        if (-not $PSCmdlet.ShouldProcess($f.FullName, $whatIfText)) { $stats.Skipped++; Write-Log "WHATIF $($f.FullName) -> $whatIfText"; continue }

        # ---------- start message (console + log) ----------
        $actionText = switch ($action) { 'Override' { 'Overwriting' } 'Update' { 'Updating (archive changed)' } default { 'Converting' } }
        $sizeText   = '{0:N1} MB' -f ($f.Length / 1MB)
        $fmtText    = if ($Format -ne 'Wide') { $Format } elseif ($IntervalSeconds -gt 0) { "Wide, every $IntervalSeconds s" } else { 'Wide, every timestamp' }
        Write-Host ('{0:HH:mm:ss}  [{1}/{2}] {3}: {4} ({5})' -f (Get-Date), $n, $jobs.Count, $actionText, $f.FullName, $sizeText) -ForegroundColor Cyan
        Write-Host ('          -> {0}  [{1}]' -f $csv, $fmtText) -ForegroundColor DarkGray
        Write-Log ('BEGIN  [{0}/{1}] {2} {3} ({4}) -> {5} [{6}]' -f $n, $jobs.Count, $actionText, $f.FullName, $sizeText, $csv, $fmtText)
        Write-Progress -Activity 'Converting VisiWin archives' -Status "$n / $($jobs.Count): $actionText $($f.Name)" `
                       -PercentComplete (100 * ($n - 1) / $jobs.Count)

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $xmlFile = $null
        try {
            $ole = Get-VwhOleBytes $f.FullName
            $archive = [VisiWin7.VwhConverter]::Parse($ole)

            $descriptions = $null
            $xmlFile = Find-TrendXml $f $base
            if ($Format -eq 'VisiWin') {
                if (-not $xmlFile) { throw "No XML trend profile found for '$($f.FullName)'." }
                $visiWinProfile = Get-VisiWinProfile $archive $xmlFile $visiWinHeaders
            }
            elseif ($xmlFile) {
                try {
                    $descriptions = Get-TrendDescriptions $xmlFile
                    Write-Log -Level Debug "Descriptions: $($descriptions.Count) from $xmlFile"
                }
                catch {
                    Write-Log -Level Warning "Could not read XML '$xmlFile': $($_.Exception.Message)"
                    $xmlFile = $null
                }
            }
            if ($Format -ne 'VisiWin') { Set-TrendHeaders $archive $descriptions }

            [void][System.IO.Directory]::CreateDirectory($outDir)

            # Sample points: default = "Sample Point" column at the end of the CSV (matching timestamp);
            #                -IncludeSamplePoints = separate "<archive name>.samplepoints.csv" (only if any exist)
            $samplePointColumn = -not $IncludeSamplePoints
            $trendCount = $archive.Trends.Count
            switch ($Format) {
                'Wide' { $rows = [VisiWin7.VwhConverter]::WriteWide($archive, $csv, $delim, $IntervalSeconds, $samplePointColumn) }
                'Long' { $rows = [VisiWin7.VwhConverter]::WriteLong($archive, $csv, $delim, $samplePointColumn) }
                'VisiWin' {
                    $rows = [VisiWin7.VwhConverter]::WriteVisiWin($visiWinProfile.Trends, $visiWinProfile.Decimals,
                        $csv, $visiWinHeaders, $startTicks, $endTicks)
                    $trendCount = $visiWinProfile.Trends.Length
                }
            }

            $samplePointCount = $archive.SamplePoints.Count
            $samplePointText = ''
            if ($IncludeSamplePoints) {
                $samplePointCsv = [System.IO.Path]::Combine($outDir, $base + '.samplepoints.csv')
                if ($samplePointCount -gt 0) {
                    [void][VisiWin7.VwhConverter]::WriteSamplePoints($archive, $samplePointCsv, $delim)
                    $samplePointText = " | $samplePointCount sample point(s) -> $samplePointCsv"
                }
                else {
                    $samplePointText = ' | no sample points (no sample point file)'
                    Write-Log -Level Debug "No sample points in $($f.FullName) - $samplePointCsv not created"
                }
            }
            elseif ($Format -ne 'VisiWin' -and $samplePointCount -gt 0) { $samplePointText = " | $samplePointCount sample point(s) in column Sample Point" }

            if ($Format -eq 'Wide' -and $rows -gt 1048575) {
                Write-Log -Level Warning ("$($csv): $('{0:N0}' -f $rows) rows - Excel shows only the first 1,048,575 data rows. " +
                                          "Use -IntervalSeconds (e.g. 1 or 60) for a smaller file.")
            }
            Write-Host ('{0:HH:mm:ss}  [{1}/{2}] Done in {3:N1} s: {4} trends, {5:N0} rows{6}' -f (Get-Date), $n, $jobs.Count,
                        $sw.Elapsed.TotalSeconds, $trendCount, $rows, $samplePointText) -ForegroundColor Green
            if ($action -eq 'Convert') { $stats.Ok++ } else { $stats.Updated++ }
            $stats.Rows += $rows
            $tag = switch ($action) { 'Override' { 'OVERWR' } 'Update' { 'UPDATE' } default { 'OK    ' } }
            Write-Log ('{0} {1} -> {2} | {3} trends, {4} rows, {5:N1} s{6}{7}' -f $tag, $f.FullName, $csv, $trendCount, $rows,
                       $sw.Elapsed.TotalSeconds, $(if ($xmlFile) { " | XML $xmlFile" } else { '' }), $samplePointText)
            [pscustomobject]@{
                Source  = $f.FullName
                Output  = $csv
                Xml     = $xmlFile
                Trends  = $trendCount
                Rows    = $rows
                Seconds = [math]::Round($sw.Elapsed.TotalSeconds, 1)
                Status  = $(switch ($action) { 'Override' { 'Overwritten' } 'Update' { 'Updated' } default { 'OK' } })
            }
        }
        catch {
            $msg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
            $stats.Failed++
            Write-Host ('{0:HH:mm:ss}  [{1}/{2}] FAILED after {3:N1} s: {4}' -f (Get-Date), $n, $jobs.Count, $sw.Elapsed.TotalSeconds, $msg) -ForegroundColor Red
            Write-Log -Level Error "FAILED $($f.FullName): $msg"
            [pscustomobject]@{ Source = $f.FullName; Output = $csv; Xml = $xmlFile; Trends = $null; Rows = $null
                               Seconds = [math]::Round($sw.Elapsed.TotalSeconds, 1); Status = "Error: $msg" }
        }
    }
    Write-Progress -Activity 'Converting VisiWin archives' -Completed
    }
    catch {
        Write-Log -Level Error "Run aborted: $($_.Exception.Message)"
        throw
    }
    finally {
        foreach ($d in $tempDrives) { Remove-PSDrive -Name $d -Scope Script -Force -ErrorAction SilentlyContinue }

        $summary = 'Done: {0} converted, {1} updated/overwritten, {2} already converted (skipped), {3} failed, {4} other skipped, {5} warnings, {6:N0} rows in {7:hh\:mm\:ss}' -f `
                   $stats.Ok, $stats.Updated, $stats.UpToDate, $stats.Failed, $stats.Skipped, $stats.Warnings, $stats.Rows, $runTimer.Elapsed
        $color = if ($stats.Failed) { 'Red' } elseif ($stats.Warnings) { 'Yellow' } else { 'Green' }
        Write-Host $summary -ForegroundColor $color
        Write-Log ('END    ' + $summary + ' - ' + $ScriptName + ' v' + $ScriptVersion)
        Close-Log
    }
    if ($stats.Failed -gt 0) { exit 1 }      # exit code for Task Scheduler / calling programs
}
