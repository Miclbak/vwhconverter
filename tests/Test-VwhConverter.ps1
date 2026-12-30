<#
.SYNOPSIS
    End-to-end tests for VwhConverter.ps1 with synthetic VisiWin 7 trend archives.

.DESCRIPTION
    Builds small OLE compound files (T_n trend streams, CONFIG, NOTES) in a temporary folder,
    runs VwhConverter.ps1 in a child process of the current PowerShell (Windows PowerShell 5.1
    or pwsh on Windows / Linux / macOS) and checks the CSV output. Exit code 1 if a test fails.

.EXAMPLE
    pwsh ./tests/Test-VwhConverter.ps1
#>
[CmdletBinding()]
param(
    [string] $Script
)

$ErrorActionPreference = 'Stop'
# $PSScriptRoot is empty in parameter defaults in Windows PowerShell 5.1
if (-not $Script) { $Script = Join-Path (Split-Path -Parent $PSScriptRoot) 'VwhConverter.ps1' }
Set-StrictMode -Version 2
Add-Type -AssemblyName System.IO.Compression

$onWindows = [System.IO.Path]::DirectorySeparatorChar -eq '\'
$hostExe = (Get-Process -Id $PID).Path
$failures = New-Object System.Collections.Generic.List[string]

# hex literals > 0x7FFFFFFF are negative Int32 values in PowerShell
$EndOfChain   = [uint32]4294967294    # 0xFFFFFFFE
$FatSector    = [uint32]4294967293    # 0xFFFFFFFD
$ArchiveStart = [uint32]2415919104    # 0x90000000 (status archive_start)

function Assert([bool] $Condition, [string] $Message, [string] $Detail) {
    if ($Condition) { Write-Host "  PASS $Message" -ForegroundColor Green; return }
    Write-Host "  FAIL $Message" -ForegroundColor Red
    if ($Detail) { Write-Host $Detail }
    $failures.Add($Message)
}

# ---------- synthetic archive ----------

function Set-Bytes([byte[]] $Target, [int] $Offset, [byte[]] $Bytes) {
    [Array]::Copy($Bytes, 0, $Target, $Offset, $Bytes.Length)
}

# Minimal OLE compound file: 512 byte sectors, one FAT sector, mini stream cutoff 0 (all streams in the FAT)
function New-CompoundFile([System.Collections.Specialized.OrderedDictionary] $Streams) {
    $ss = 512
    $names = @($Streams.Keys)
    $dirSectors = [int][Math]::Ceiling(($names.Count + 1) / 4)
    $next = 1 + $dirSectors
    $fat = New-Object 'uint32[]' 128
    for ($i = 0; $i -lt 128; $i++) { $fat[$i] = [uint32]::MaxValue }
    $fat[0] = $FatSector
    for ($i = 0; $i -lt $dirSectors; $i++) { $fat[1 + $i] = $(if ($i -eq $dirSectors - 1) { $EndOfChain } else { [uint32](2 + $i) }) }

    $starts = @{}
    foreach ($n in $names) {
        $count = [int][Math]::Ceiling($Streams[$n].Length / $ss)
        $starts[$n] = [uint32]$next
        for ($i = 0; $i -lt $count; $i++) { $fat[$next + $i] = $(if ($i -eq $count - 1) { $EndOfChain } else { [uint32]($next + $i + 1) }) }
        $next += $count
    }

    $b = New-Object byte[] ((1 + $next) * $ss)
    Set-Bytes $b 0 ([byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))
    Set-Bytes $b 24 ([BitConverter]::GetBytes([uint16]0x3E))
    Set-Bytes $b 26 ([BitConverter]::GetBytes([uint16]3))
    Set-Bytes $b 28 ([BitConverter]::GetBytes([uint16]0xFFFE))
    Set-Bytes $b 30 ([BitConverter]::GetBytes([uint16]9))
    Set-Bytes $b 32 ([BitConverter]::GetBytes([uint16]6))
    Set-Bytes $b 44 ([BitConverter]::GetBytes([uint32]1))
    Set-Bytes $b 48 ([BitConverter]::GetBytes([uint32]1))
    Set-Bytes $b 56 ([BitConverter]::GetBytes([uint32]0))
    Set-Bytes $b 60 ([BitConverter]::GetBytes($EndOfChain))
    Set-Bytes $b 68 ([BitConverter]::GetBytes($EndOfChain))
    for ($i = 0; $i -lt 109; $i++) { Set-Bytes $b (76 + 4 * $i) ([BitConverter]::GetBytes([uint32]$(if ($i -eq 0) { 0 } else { [uint32]::MaxValue }))) }
    for ($i = 0; $i -lt 128; $i++) { Set-Bytes $b ($ss + 4 * $i) ([BitConverter]::GetBytes($fat[$i])) }

    $entries = @(@{ Name = 'Root Entry'; Type = 5; Start = $EndOfChain; Size = 0 })
    foreach ($n in $names) { $entries += @{ Name = $n; Type = 2; Start = $starts[$n]; Size = $Streams[$n].Length } }
    for ($e = 0; $e -lt $entries.Count; $e++) {
        $o = 2 * $ss + 128 * $e
        $nb = [System.Text.Encoding]::Unicode.GetBytes($entries[$e].Name)
        Set-Bytes $b $o $nb
        Set-Bytes $b ($o + 64) ([BitConverter]::GetBytes([uint16]($nb.Length + 2)))
        $b[$o + 66] = [byte]$entries[$e].Type
        Set-Bytes $b ($o + 116) ([BitConverter]::GetBytes([uint32]$entries[$e].Start))
        Set-Bytes $b ($o + 120) ([BitConverter]::GetBytes([uint64]$entries[$e].Size))
    }
    foreach ($n in $names) { Set-Bytes $b ((1 + $starts[$n]) * $ss) $Streams[$n] }
    return , $b
}

# Trend stream: 52 byte header (version 2), then [double time][uint flags][double value] records.
# -Legacy: older archives prefix each record with FE EF EF FE and 2 further bytes.
function New-TrendStream([object[]] $Records, [switch] $Legacy, [uint32] $Type = 296) {
    $ms = New-Object System.IO.MemoryStream
    $bw = New-Object System.IO.BinaryWriter($ms)
    $h = New-Object byte[] 52
    Set-Bytes $h 0 ([BitConverter]::GetBytes([uint32]2))
    Set-Bytes $h 8 ([BitConverter]::GetBytes([uint32]52))
    Set-Bytes $h 32 ([BitConverter]::GetBytes([uint32]$Records.Count))
    Set-Bytes $h 40 ([BitConverter]::GetBytes([uint32]8))
    Set-Bytes $h 48 ([BitConverter]::GetBytes($Type))
    $bw.Write($h)
    foreach ($r in $Records) {
        if ($Legacy) { $bw.Write([byte[]](0xFE, 0xEF, 0xEF, 0xFE, 0x00, 0xC0)) }
        $bw.Write([double]$r.Time); $bw.Write([uint32]$r.Flags); $bw.Write([double]$r.Value) }
    $bw.Flush()
    return , $ms.ToArray()
}

# CONFIG: [uint index][name, 58 wchar][variable] records
function New-ConfigStream([object[]] $Trends) {
    $stride = 320
    $c = New-Object byte[] ($stride * $Trends.Count)
    for ($k = 0; $k -lt $Trends.Count; $k++) {
        $o = $k * $stride
        Set-Bytes $c $o ([BitConverter]::GetBytes([uint32]($k + 1)))
        Set-Bytes $c ($o + 4) ([System.Text.Encoding]::Unicode.GetBytes($Trends[$k][0]))
        Set-Bytes $c ($o + 120) ([System.Text.Encoding]::Unicode.GetBytes($Trends[$k][1]))
    }
    return , $c
}

# NOTES: [uint count] ... at 24: [8 bytes][double time][uint length][wchar text]
function New-NotesStream([double] $Time, [string] $Text) {
    $t = [System.Text.Encoding]::Unicode.GetBytes($Text)
    $b = New-Object byte[] (44 + $t.Length)
    Set-Bytes $b 0 ([BitConverter]::GetBytes([uint32]1))
    Set-Bytes $b 32 ([BitConverter]::GetBytes($Time))
    Set-Bytes $b 40 ([BitConverter]::GetBytes([uint32]$Text.Length))
    Set-Bytes $b 44 $t
    return , $b
}

$t0 = ([datetime]'2026-12-10T07:40:00').ToOADate()
function OA([double] $Seconds) { return $t0 + $Seconds / 86400.0 }

function New-TestArchive([switch] $Legacy) {
    $s = New-Object System.Collections.Specialized.OrderedDictionary
    $s['T_1'] = New-TrendStream -Legacy:$Legacy @(
        @{ Time = (OA 0); Flags = $ArchiveStart; Value = [double][float]20.3434 },
        @{ Time = (OA 1); Flags = 0; Value = 21.5 })
    $s['T_2'] = New-TrendStream -Legacy:$Legacy @(
        @{ Time = (OA 2); Flags = 0; Value = 0.0000123 },
        @{ Time = (OA 0.5); Flags = 0; Value = 150 })    # unsorted on purpose
    $s['CONFIG'] = New-ConfigStream @(
        , @('Trend001', 'Active.ActProcVal.All<.Feeder[0].ActFeedRate>')
        , @('Trend002', 'Active.ActProcVal.All<.Line.Speed>'))
    $s['NOTES'] = New-NotesStream (OA 1) 'Recipe changed'
    return , (New-CompoundFile $s)
}

function Save-Zip([string] $File, [string] $EntryName, [byte[]] $Data) {
    $fs = [System.IO.File]::Create($File)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        $s = $zip.CreateEntry($EntryName).Open()
        $s.Write($Data, 0, $Data.Length)
        $s.Dispose()
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

function Invoke-Converter([string[]] $Arguments) {
    $all = @('-NoProfile')
    if ($onWindows) { $all += @('-ExecutionPolicy', 'Bypass') }
    $all += @('-File', $Script) + $Arguments
    $ErrorActionPreference = 'Continue'
    $output = & $hostExe @all 2>&1 | Out-String
    return [pscustomobject]@{ ExitCode = $LASTEXITCODE; Output = $output }
}

function Read-Csv([string] $File) { return [System.IO.File]::ReadAllText($File) }

# ---------- tests ----------

$root = Join-Path ([System.IO.Path]::GetTempPath()) ('vwhtest_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$in = Join-Path $root 'in'
$out = Join-Path $root 'out'
$logs = Join-Path $root 'logs'
$archive = New-TestArchive
$dirA = Join-Path (Join-Path $in 'LineA') 'sub'
$dirB = Join-Path $in 'LineB'
[void][System.IO.Directory]::CreateDirectory($dirA)
[void][System.IO.Directory]::CreateDirectory($dirB)
[System.IO.File]::WriteAllBytes((Join-Path $dirA 'a.vwh'), $archive)
Save-Zip (Join-Path $dirB 'b.VWH.zip') 'b.vwh' $archive
[System.IO.File]::WriteAllText((Join-Path $dirB 'b.xml'),
    '<?xml version="1.0" encoding="utf-8"?><Trends><TrendCurve><Trend>Trend001</Trend><Description>Main into Extruder</Description></TrendCurve></Trends>')

Write-Host "PowerShell $($PSVersionTable.PSVersion) $($PSVersionTable.PSEdition) on $([Environment]::OSVersion.Platform), host $hostExe"
Write-Host "Test folder $root"

try {
    Write-Host 'Wide format, folders with -Recurse, zip and XML descriptions'
    $r = Invoke-Converter @($in, '-Recurse', '-OutputDirectory', $out, '-LogPath', $logs)
    Assert ($r.ExitCode -eq 0) "exit code 0 (got $($r.ExitCode))" $r.Output
    $csvA = Join-Path (Join-Path (Join-Path $out 'LineA') 'sub') 'a.csv'
    $csvB = Join-Path (Join-Path $out 'LineB') 'b.csv'
    Assert (Test-Path -LiteralPath $csvA) 'sub-folder structure kept (LineA/sub/a.csv)'
    Assert (Test-Path -LiteralPath $csvB) 'zip archive converted (LineB/b.csv)'
    $expected = "Timestamp;Main into Extruder;Line.Speed;Sample Point`r`n" +
                "2026-12-10 07:40:00.000;20.3434;;`r`n" +
                "2026-12-10 07:40:00.500;20.3434;150;`r`n" +
                "2026-12-10 07:40:01.000;21.5;150;Recipe changed`r`n" +
                "2026-12-10 07:40:02.000;21.5;0.0000123;`r`n"
    if (Test-Path -LiteralPath $csvB) {
        $actual = Read-Csv $csvB
        Assert ($actual -ceq $expected) 'Wide CSV content with CRLF line endings' "--- expected`n$expected--- actual`n$actual"
    }
    if (Test-Path -LiteralPath $csvA) {
        Assert ((Read-Csv $csvA).StartsWith('Timestamp;Feeder[0].ActFeedRate;Line.Speed;Sample Point')) 'header without XML uses variable names'
    }
    $logFiles = @(Get-ChildItem -LiteralPath $logs -Filter 'VwhConverter_*.log' -ErrorAction SilentlyContinue)
    Assert ($logFiles.Count -eq 1) 'daily log file written'

    Write-Host 'Already converted archives are skipped'
    if (Test-Path -LiteralPath $csvB) {
        $before = [System.IO.File]::GetLastWriteTimeUtc($csvB)
        Start-Sleep -Milliseconds 1100
        $r = Invoke-Converter @($in, '-Recurse', '-OutputDirectory', $out, '-NoLog')
        Assert ($r.ExitCode -eq 0) "exit code 0 on rerun (got $($r.ExitCode))" $r.Output
        Assert ([System.IO.File]::GetLastWriteTimeUtc($csvB) -eq $before) 'CSV not rewritten'
        Assert ($r.Output -match '2 already converted') 'summary reports 2 already converted' $r.Output
    }

    Write-Host 'Older archive layout with record prefix'
    $legacyIn = Join-Path $root 'legacy'
    [void][System.IO.Directory]::CreateDirectory($legacyIn)
    [System.IO.File]::WriteAllBytes((Join-Path $legacyIn 'old.vwh'), (New-TestArchive -Legacy))
    [System.IO.File]::Copy((Join-Path $dirB 'b.xml'), (Join-Path $legacyIn 'old.xml'))
    $r = Invoke-Converter @($legacyIn, '-OutputDirectory', (Join-Path $root 'legacyout'), '-NoLog')
    Assert ($r.ExitCode -eq 0) "exit code 0 (got $($r.ExitCode))" $r.Output
    $csvOld = Join-Path (Join-Path $root 'legacyout') 'old.csv'
    if (Test-Path -LiteralPath $csvOld) {
        $actual = Read-Csv $csvOld
        Assert ($actual -ceq $expected) 'same Wide CSV as the current layout' "--- expected`n$expected--- actual`n$actual"
    }

    Write-Host 'Long format, relative paths, comma delimiter'
    Push-Location $root
    try { $r = Invoke-Converter @((Join-Path 'in' 'LineB'), '-Format', 'Long', '-Delimiter', ',', '-OutputDirectory', 'long', '-NoLog') }
    finally { Pop-Location }
    Assert ($r.ExitCode -eq 0) "exit code 0 (got $($r.ExitCode))" $r.Output
    $csvL = Join-Path (Join-Path $root 'long') 'b.csv'
    Assert (Test-Path -LiteralPath $csvL) 'relative -Path / -OutputDirectory resolved against the current folder'
    if (Test-Path -LiteralPath $csvL) {
        $lines = (Read-Csv $csvL) -split "`r`n"
        Assert ($lines[0] -ceq 'Timestamp,Trend,Description,Variable,Value,Status,Sample Point') "Long header: $($lines[0])"
        Assert ($lines[1] -ceq '2026-12-10 07:40:00.000,Trend001,Main into Extruder,Active.ActProcVal.All<.Feeder[0].ActFeedRate>,20.3434,archive_start,') "Long first row: $($lines[1])"
        Assert ($lines.Count -eq 6) "header + 4 value rows (got $($lines.Count - 1) lines in total)"
    }

    Write-Host 'Invalid archive gives exit code 1'
    $bad = Join-Path $root 'bad'
    [void][System.IO.Directory]::CreateDirectory($bad)
    [System.IO.File]::WriteAllBytes((Join-Path $bad 'broken.vwh'), (New-Object byte[] 600))
    $r = Invoke-Converter @($bad, '-OutputDirectory', (Join-Path $root 'badout'), '-NoLog')
    Assert ($r.ExitCode -eq 1) "exit code 1 (got $($r.ExitCode))" $r.Output

    Write-Host 'Unknown archive layouts are rejected instead of giving wrong values'
    $ok = @(@{ Time = (OA 0); Flags = 0; Value = 1.5 }, @{ Time = (OA 1); Flags = 0; Value = 2.5 })
    $noMarker = New-TrendStream -Legacy $ok
    $noMarker[52] = 0    # first record no longer starts with FE EF EF FE
    $unknown = [ordered]@{
        'type'     = New-TrendStream -Type 999 $ok
        'year1999' = New-TrendStream @(@{ Time = ([datetime]'1999-12-31T23:59:59').ToOADate(); Flags = 0; Value = 1 })
        'flags'    = New-TrendStream @(@{ Time = (OA 0); Flags = 0x1234; Value = 1 })
        'marker'   = $noMarker
    }
    foreach ($name in $unknown.Keys) {
        $dir = Join-Path (Join-Path $root 'unknown') $name
        [void][System.IO.Directory]::CreateDirectory($dir)
        $s = New-Object System.Collections.Specialized.OrderedDictionary
        $s['T_1'] = $unknown[$name]
        [System.IO.File]::WriteAllBytes((Join-Path $dir "$name.vwh"), (New-CompoundFile $s))
        $o = Join-Path $dir 'out'
        $r = Invoke-Converter @($dir, '-OutputDirectory', $o, '-NoLog')
        Assert ($r.ExitCode -eq 1 -and $r.Output -match 'Unknown archive layout' -and -not (Test-Path -LiteralPath (Join-Path $o "$name.csv"))) "$name rejected, no CSV (exit code $($r.ExitCode))" $r.Output
    }

    Write-Host 'VisiWin export uses profile order, fixed decimals and inclusive whole-second bounds'
    $profile = Join-Path $root 'profile.xml'
    [System.IO.File]::WriteAllText($profile,
        '<TrendProfile><TrendCurve><Trend>Trend002</Trend><Description>Line</Description><DecPointValue>0</DecPointValue></TrendCurve>' +
        '<TrendCurve><Trend>Trend001</Trend><Description/><DecPointValue>0</DecPointValue></TrendCurve></TrendProfile>')
    $header = Join-Path $root 'header.csv'
    [System.IO.File]::WriteAllText($header, "Name:;Line speed;Feed rate`r`nUnit:;rpm;kg/h`r`nignored")
    $visOut = Join-Path $root 'visiwin'
    $r = Invoke-Converter @($dirB, '-Format', 'VisiWin', '-XmlPath', $profile, '-VisiWinHeaderPath', $header,
        '-StartTime', '2026-12-10T07:40:01', '-EndTime', '2026-12-10T07:40:01', '-OutputDirectory', $visOut, '-NoLog')
    Assert ($r.ExitCode -eq 0) "VisiWin export exit code 0 (got $($r.ExitCode))" $r.Output
    $visCsv = Join-Path $visOut 'b.csv'
    if (Test-Path -LiteralPath $visCsv) {
        $expected = "Name:;Line speed;Feed rate`r`nUnit:;rpm;kg/h`r`nDescription:;Line;`r`n10.12.2026 07:40:01; 150; 22`r`n"
        $bytes = [System.IO.File]::ReadAllBytes($visCsv)
        Assert (($bytes[0] -eq 255) -and ($bytes[1] -eq 254) -and ((Read-Csv $visCsv) -ceq $expected)) 'VisiWin CSV content and UTF-16LE BOM'
    }
    else { Assert $false 'VisiWin CSV written' }

    if (-not $onWindows) {
        Write-Host 'Case-sensitive file names (Linux / macOS)'
        $cs = Join-Path $root 'case'
        [void][System.IO.Directory]::CreateDirectory($cs)
        [System.IO.File]::WriteAllBytes((Join-Path $cs 'x.vwh'), $archive)
        [System.IO.File]::WriteAllBytes((Join-Path $cs 'X.vwh'), $archive)
        $r = Invoke-Converter @($cs, '-NextToSource', '-NoLog')
        Assert ($r.ExitCode -eq 0) "exit code 0 (got $($r.ExitCode))" $r.Output
        Assert ((Test-Path -LiteralPath (Join-Path $cs 'x.csv')) -and (Test-Path -LiteralPath (Join-Path $cs 'X.csv'))) 'x.csv and X.csv both written'

        Write-Host '-User is ignored with a warning'
        $r = Invoke-Converter @((Join-Path $dirA 'a.vwh'), '-User', 'CORP\svc', '-OutputDirectory', (Join-Path $root 'user'), '-NoLog')
        Assert ($r.ExitCode -eq 0) "exit code 0 (got $($r.ExitCode))" $r.Output
        Assert ($r.Output -match 'only supported on Windows') 'warning shown' $r.Output
    }
}
finally {
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}

if ($failures.Count -gt 0) { Write-Host "$($failures.Count) test(s) failed." -ForegroundColor Red; exit 1 }
Write-Host 'All tests passed.' -ForegroundColor Green
exit 0
