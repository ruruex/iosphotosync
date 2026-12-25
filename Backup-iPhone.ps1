[CmdletBinding()]
param(
    [string]$Source,
    [string]$Nas,
    [switch]$Copy,
    [string]$PreviewReport,
    [string]$ReportPath,
    [string]$StopFile
)

$ErrorActionPreference = 'Stop'
$config = & (Join-Path $PSScriptRoot 'Get-MigrationConfig.ps1')
if (-not $PSBoundParameters.ContainsKey('Source')) { $Source = $config.DcimDirectory }
if (-not $PSBoundParameters.ContainsKey('Nas')) { $Nas = $config.NasShare }
if ([string]::IsNullOrWhiteSpace($Nas)) {
    throw 'Set NasShare in vars/MigrationConfig.local.json or supply -Nas before running the backup.'
}
$sourceRoot = (Get-Item -LiteralPath $Source).FullName.TrimEnd('\')
$nasRoot = (Get-Item -LiteralPath $Nas).FullName.TrimEnd('\')
$photoExtensions = @('.jpg', '.jpeg', '.heic', '.heif', '.png', '.gif', '.tif', '.tiff', '.bmp', '.dng', '.webp')
$videoExtensions = @('.mov', '.mp4', '.m4v', '.avi', '.3gp')
$extensions = $photoExtensions + $videoExtensions + @('.aae')
$currentYear = (Get-Date).Year
$shell = New-Object -ComObject Shell.Application
$shellFolders = @{}
$photoYears = @{}

function Assert-NotStopped {
    if ($StopFile -and [IO.File]::Exists($StopFile)) {
        throw [OperationCanceledException]::new('Backup stopped at the requested file boundary. Completed copies remain verified.')
    }
}

function Get-NasFiles([string]$Path) {
    foreach ($item in Get-ChildItem -LiteralPath $Path -Force) {
        Assert-NotStopped
        if ($item.PSIsContainer) {
            if ($item.Name -notin @('@eaDir', '#recycle', '#snapshot') -and
                -not ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                Get-NasFiles $item.FullName
            }
        } elseif ($item.Name -notlike '.iphone-import-*.partial') {
            $item
        }
    }
}

function Get-ShellDateYear([IO.FileInfo]$File, [string]$Property) {
    try {
        if (-not $shellFolders.ContainsKey($File.DirectoryName)) {
            $shellFolders[$File.DirectoryName] = $shell.NameSpace($File.DirectoryName)
        }
        $item = $shellFolders[$File.DirectoryName].ParseName($File.Name)
        $value = $item.ExtendedProperty($Property)
        $date = [DateTime]::MinValue
        if ($null -ne $value -and [DateTime]::TryParse([string]$value, [ref]$date) -and
            $date.Year -ge 1900 -and $date.Year -le $currentYear + 1) {
            return $date.Year
        }
    } catch {
        # Unsupported metadata is handled by the dated DCIM folder fallback.
    }
    return $null
}

function Get-PhotoYear([IO.FileInfo]$File) {
    if (-not $photoYears.ContainsKey($File.FullName)) {
        $photoYears[$File.FullName] = Get-ShellDateYear $File 'System.Photo.DateTaken'
    }
    return $photoYears[$File.FullName]
}

function Get-QuickTimeYear([IO.FileInfo]$File) {
    # Inspect the movie metadata atom for Apple's original creation-date tag.
    # Accept an unambiguous ISO date year and avoid reading the video payload.
    if ($File.Extension -notin @('.mov', '.mp4', '.m4v', '.3gp')) { return $null }
    $stream = [IO.File]::OpenRead($File.FullName)
    try {
        $header = [byte[]]::new(8)
        while ($stream.Position + 8 -le $stream.Length) {
            $start = $stream.Position
            if ($stream.Read($header, 0, 8) -ne 8) { break }
            $size = [long]$header[0] * 16777216 + [long]$header[1] * 65536 + [long]$header[2] * 256 + $header[3]
            $type = [Text.Encoding]::ASCII.GetString($header, 4, 4)
            $headerSize = 8
            if ($size -eq 1) {
                if ($stream.Read($header, 0, 8) -ne 8) { break }
                $size = 0L
                foreach ($value in $header) { $size = $size * 256 + $value }
                $headerSize = 16
            } elseif ($size -eq 0) {
                $size = $stream.Length - $start
            }
            if ($size -lt $headerSize -or $size -gt $stream.Length - $start) { break }
            if ($type -eq 'moov') {
                $length = $size - $headerSize
                if ($length -gt 32MB) { break }
                $buffer = [byte[]]::new([int]$length)
                $offset = 0
                while ($offset -lt $buffer.Length) {
                    $read = $stream.Read($buffer, $offset, $buffer.Length - $offset)
                    if ($read -eq 0) { return $null }
                    $offset += $read
                }
                $text = [Text.Encoding]::ASCII.GetString($buffer)
                if ($text.Contains('com.apple.quicktime.creationdate')) {
                    $years = @([regex]::Matches($text, '(?<!\d)(19\d{2}|20\d{2})-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}') |
                        ForEach-Object { [int]$_.Groups[1].Value } | Sort-Object -Unique)
                    if ($years.Count -eq 1 -and $years[0] -le $currentYear + 1) { return $years[0] }
                }
                break
            }
            $stream.Position = $start + $size
        }
    } finally {
        $stream.Dispose()
    }
    return $null
}

function Get-CaptureYear([IO.FileInfo]$File, [string]$Relative) {
    $folderYear = $null
    if ($Relative -match '^(19\d{2}|20\d{2})(0[1-9]|1[0-2])[^\\]*\\' -and [int]$Matches[1] -le $currentYear + 1) {
        $folderYear = [int]$Matches[1]
    }
    if ($File.Extension -in $photoExtensions) {
        $year = Get-PhotoYear $File
        if ($year) { return [pscustomobject]@{ Year = $year; Basis = 'Photo date taken' } }
    } else {
        # Live Photos and edit sidecars follow the related photo where possible.
        foreach ($extension in $photoExtensions) {
            $companion = Join-Path $File.DirectoryName ($File.BaseName + $extension)
            if ([IO.File]::Exists($companion)) {
                $year = Get-PhotoYear ([IO.FileInfo]::new($companion))
                if ($year) { return [pscustomobject]@{ Year = $year; Basis = 'Companion photo date' } }
            }
        }
        if ($File.Extension -in $videoExtensions) {
            $year = Get-QuickTimeYear $File
            if ($year) { return [pscustomobject]@{ Year = $year; Basis = 'QuickTime creation date' } }
        }
    }
    # The dated DCIM folder reflects the asset date. Windows creation time often
    # reflects the USB import, and videos may have been re-encoded later.
    if ($folderYear) { return [pscustomobject]@{ Year = $folderYear; Basis = 'DCIM folder date' } }
    if ($File.Extension -in $videoExtensions) {
        $year = Get-ShellDateYear $File 'System.Media.DateEncoded'
        if ($year) { return [pscustomobject]@{ Year = $year; Basis = 'Video encoded date' } }
    }
    return [pscustomobject]@{ Year = $File.LastWriteTime.Year; Basis = 'File modified date' }
}

function Read-Preview([string]$Path) {
    $text = [IO.File]::ReadAllText((Get-Item -LiteralPath $Path).FullName)
    if ($text.TrimStart().StartsWith('{')) {
        $plan = ConvertFrom-Json $text
        if ($plan.Version -ne 1 -or $plan.Source -ne $sourceRoot -or $plan.Nas -ne $nasRoot) {
            throw 'The comparison plan does not match the current source and NAS paths.'
        }
        if (@($plan.Files).Count -ne $plan.New) { throw 'The comparison plan is incomplete.' }
        return @($plan.Files)
    }

    # Accept the original human-readable preview produced by this project.
    $entries = @($text -split '\r?\n' | Where-Object { $_.StartsWith('Would copy ') } | ForEach-Object {
        $value = $_.Substring(11)
        $separator = $value.IndexOf(' -> ')
        if ($separator -lt 1 -or -not $value.Substring($separator + 4).StartsWith($nasRoot + '\', [StringComparison]::OrdinalIgnoreCase)) {
            throw 'The preview contains an invalid source or a different NAS destination.'
        }
        [pscustomobject]@{ RelativePath = $value.Substring(0, $separator); Hash = $null; Year = $null; DateSource = $null }
    })
    $summary = [regex]::Match($text, '(?m)^Compared: \d+ \| Duplicates: \d+ \| New: (\d+)\s*$')
    if (-not $summary.Success -or $entries.Count -ne [int]$summary.Groups[1].Value) {
        throw 'The preview is incomplete. Run a fresh comparison first.'
    }
    return $entries
}

$known = @{}
$expected = @{}
if ($PreviewReport) {
    $entries = @(Read-Preview $PreviewReport)
    $files = @(foreach ($entry in $entries) {
        $relative = [string]$entry.RelativePath
        if ([IO.Path]::IsPathRooted($relative)) { throw "Invalid relative path in preview: $relative" }
        $path = [IO.Path]::GetFullPath((Join-Path $sourceRoot $relative))
        if (-not $path.StartsWith($sourceRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Preview path is outside the source directory.' }
        if ($expected.ContainsKey($path)) { throw "Repeated source file in comparison plan: $relative" }
        $file = Get-Item -LiteralPath $path
        if ($file.PSIsContainer -or $file.Extension -notin $extensions) { throw "Invalid backup file: $relative" }
        $expected[$path] = $entry
        $file
    })
    Write-Host "Using completed comparison: $($files.Count) unique-file candidates."
} else {
    $files = @(Get-ChildItem -LiteralPath $sourceRoot -File -Recurse -Force | Where-Object { $_.Extension -in $extensions })
    if ($files.Count -eq 0) { throw "No photos or videos found in $sourceRoot." }
    $sizes = @{}
    foreach ($file in $files) { $sizes[$file.Length] = $true }
    $scanned = 0
    $hashed = 0
    $lastLog = [DateTime]::UtcNow
    Write-Host 'Scanning NAS for files of matching sizes...'
    Get-NasFiles $nasRoot | ForEach-Object {
        $scanned++
        if ($sizes.ContainsKey($_.Length)) {
            $hash = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
            $known[$hash] = $true
            $hashed++
        }
        if (([DateTime]::UtcNow - $lastLog).TotalSeconds -ge 15) {
            Write-Host "NAS scan: $scanned files checked, $hashed matching-size files hashed."
            $lastLog = [DateTime]::UtcNow
        }
    }
    Write-Host "NAS scan complete. $scanned files checked, $hashed files hashed."
}

$duplicates = 0
$new = 0
$processed = 0
$newBytes = 0L
$reserved = @{}
$yearCounts = @{}
$dateSources = @{}
$renamed = 0
$planFiles = New-Object 'System.Collections.Generic.List[object]'
foreach ($file in $files) {
    Assert-NotStopped
    $processed++
    if ($processed % 100 -eq 0) { Write-Host "Progress: $processed/$($files.Count) files checked." }
    $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
    $relative = $file.FullName.Substring($sourceRoot.Length).TrimStart('\')
    $entry = $expected[$file.FullName]
    if ($entry -and $entry.Hash -and $entry.Hash -ne $hash) {
        throw "Source file changed since the comparison: $relative. Run a fresh comparison."
    }
    if ($known.ContainsKey($hash)) {
        $duplicates++
        continue
    }

    $date = if ($entry -and $entry.Hash -and $entry.Year) {
        [pscustomobject]@{ Year = [int]$entry.Year; Basis = [string]$entry.DateSource }
    } else { Get-CaptureYear $file $relative }
    $year = [string]$date.Year
    if ($year -notmatch '^\d{4}$' -or $date.Year -lt 1900 -or $date.Year -gt $currentYear + 1) {
        throw "Could not determine a valid year for $relative."
    }
    $parent = Join-Path $nasRoot $year
    $target = Join-Path $parent $file.Name
    $suffix = 0
    $alreadyPresent = $false
    while ($reserved.ContainsKey($target) -or (Test-Path -LiteralPath $target)) {
        if (-not $reserved.ContainsKey($target) -and [IO.File]::Exists($target)) {
            $existing = Get-Item -LiteralPath $target
            if ($existing.Length -eq $file.Length -and (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -eq $hash) {
                $alreadyPresent = $true
                break
            }
        }
        $suffix++
        $target = Join-Path $parent ('{0}_{1}{2}' -f $file.BaseName, $suffix, $file.Extension)
    }
    if ($alreadyPresent) {
        $known[$hash] = $true
        $duplicates++
        continue
    }
    if ($suffix -gt 0) { $renamed++ }

    if ($Copy) {
        [IO.Directory]::CreateDirectory($parent) | Out-Null
        $temp = Join-Path $parent ('.iphone-import-' + [guid]::NewGuid().ToString('N') + '.partial')
        try {
            [IO.File]::Copy($file.FullName, $temp, $false)
            if ((Get-FileHash -LiteralPath $temp -Algorithm SHA256).Hash -ne $hash) {
                throw "Copy verification failed for $relative"
            }
            [IO.File]::Move($temp, $target)
            Write-Host "Copied $relative -> $target"
        } finally {
            if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
        }
    } else {
        Write-Host "Would copy $relative -> $target"
        $planFiles.Add([pscustomobject]@{ RelativePath = $relative; Hash = $hash; Length = $file.Length; Year = [int]$year; DateSource = $date.Basis; Target = $target })
    }
    $reserved[$target] = $true
    $known[$hash] = $true
    $new++
    $newBytes += $file.Length
    $yearCounts[$year] = 1 + [int]$yearCounts[$year]
    $dateSources[$date.Basis] = 1 + [int]$dateSources[$date.Basis]
}

Write-Host "Compared: $($files.Count) | Duplicates: $duplicates | New: $new"
Write-Host "Unique data: $([Math]::Round($newBytes / 1GB, 2)) GiB; filename conflicts resolved: $renamed"
foreach ($year in @($yearCounts.Keys | Sort-Object)) { Write-Host "Year $year : $($yearCounts[$year]) files" }
foreach ($basis in @($dateSources.Keys | Sort-Object)) { Write-Host "Date source $basis : $($dateSources[$basis]) files" }
if (-not $Copy) {
    if ($ReportPath) {
        $plan = [pscustomobject]@{ Version = 1; Source = $sourceRoot; Nas = $nasRoot; CreatedUtc = [DateTime]::UtcNow.ToString('o'); Compared = $files.Count; Duplicates = $duplicates; New = $new; Bytes = $newBytes; Files = @($planFiles.ToArray()) }
        $plan | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
        Write-Host "Comparison plan saved: $ReportPath"
    }
    Write-Host 'Preview only. Use -Copy to back up the unique files.'
}
