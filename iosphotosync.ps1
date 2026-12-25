# iosphotosync — Windows PowerShell 5.1 iPhone import and Synology backup tool.
# Run with --help for available subcommands and their options.

$ErrorActionPreference = 'Stop'
$script:EntryScript = $PSCommandPath
$cliArguments = @($args)


# ---------------------------------------------------------------------------
# Configuration loading and validation
# ---------------------------------------------------------------------------

function Get-MigrationConfig {
    [CmdletBinding()]
    param(
        [string]$LocalConfigPath = (Join-Path (Join-Path $PSScriptRoot 'vars') 'MigrationConfig.local.json')
    )

    $ErrorActionPreference = 'Stop'

    function Read-SettingsObject([string]$Path) {
        $data = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($Path))
        if ($data -isnot [pscustomobject]) { throw "Configuration must be a JSON object: $Path" }
        return $data
    }

    $defaults = Read-SettingsObject (Join-Path (Join-Path $PSScriptRoot 'vars') 'MigrationConfig.json')
    $settings = @{}
    foreach ($property in $defaults.PSObject.Properties) {
        $settings[$property.Name] = $property.Value
    }

    # Existing installations may still have an ignored root-level override.
    # Prefer vars/ and use the legacy location only when no new override exists.
    if (-not $PSBoundParameters.ContainsKey('LocalConfigPath') -and -not (Test-Path -LiteralPath $LocalConfigPath -PathType Leaf)) {
        $legacyLocalConfigPath = Join-Path $PSScriptRoot 'MigrationConfig.local.json'
        if (Test-Path -LiteralPath $legacyLocalConfigPath -PathType Leaf) { $LocalConfigPath = $legacyLocalConfigPath }
    }

    if (Test-Path -LiteralPath $LocalConfigPath -PathType Leaf) {
        $overrides = Read-SettingsObject $LocalConfigPath
        foreach ($property in $overrides.PSObject.Properties) {
            if (-not $settings.ContainsKey($property.Name)) {
                throw "Unknown migration configuration setting: $($property.Name)"
            }
            $settings[$property.Name] = $property.Value
        }
    }

    foreach ($key in @('DcimDirectory', 'PlanPath')) {
        $path = [string]$settings[$key]
        if ([string]::IsNullOrWhiteSpace($path)) { throw "$key must contain a valid path." }
        if (-not [IO.Path]::IsPathRooted($path)) { $path = Join-Path $PSScriptRoot $path }
        $settings[$key] = [IO.Path]::GetFullPath($path)
    }

    foreach ($key in @('PhoneName', 'PhoneStorageName', 'PhoneDcimName', 'EnglishFont', 'EnglishHeadingFont', 'EnglishLogFont', 'ChineseFont')) {
        if ([string]::IsNullOrWhiteSpace([string]$settings[$key])) { throw "$key must not be empty." }
    }
    $settings.NasShare = ([string]$settings.NasShare).Trim()
    $settings.BatchSize = [int]$settings.BatchSize
    $settings.StallSeconds = [int]$settings.StallSeconds
    if ($settings.BatchSize -lt 1 -or $settings.BatchSize -gt 100) { throw 'BatchSize must be between 1 and 100.' }
    if ($settings.StallSeconds -lt 30 -or $settings.StallSeconds -gt 3600) { throw 'StallSeconds must be between 30 and 3600.' }
    if ($settings.Language -notin @('en', 'zh-CN')) { throw 'Language must be en or zh-CN.' }

    [pscustomobject]$settings
}

# ---------------------------------------------------------------------------
# USB import and DCIM folder discovery
# ---------------------------------------------------------------------------

function Invoke-IPhoneImport {
    [CmdletBinding()]
    param(
        [string]$Destination,
        [ValidateRange(1, 100)]
        [int]$BatchSize,
        [ValidateRange(30, 3600)]
        [int]$StallSeconds,
        [string]$PhoneName,
        [string[]]$FolderNames,
        [switch]$ListFolders,
        [switch]$LogProgress,
        [string]$StopFile
    )

    $ErrorActionPreference = 'Stop'
    $config = Get-MigrationConfig
    if (-not $PSBoundParameters.ContainsKey('Destination')) { $Destination = $config.DcimDirectory }
    if (-not $PSBoundParameters.ContainsKey('BatchSize')) { $BatchSize = $config.BatchSize }
    if (-not $PSBoundParameters.ContainsKey('StallSeconds')) { $StallSeconds = $config.StallSeconds }
    if (-not $PSBoundParameters.ContainsKey('PhoneName')) { $PhoneName = $config.PhoneName }

    function Get-ShellChild($Folder, [string]$Name) {
        if ($null -eq $Folder) { throw "Cannot open parent folder for '$Name'." }
        $matches = @($Folder.Items() | Where-Object { $_.Name -eq $Name })
        if ($matches.Count -ne 1) {
            throw "Cannot find a unique '$Name' folder or device. Unlock the iPhone and check File Explorer."
        }
        return $matches[0]
    }

    function Get-PhoneFiles($Folder, [string]$RelativeFolder) {
        if ($null -eq $Folder) { throw "Cannot open '$RelativeFolder' on the iPhone." }
        $items = $Folder.Items()
        if ($null -eq $items) { throw "Cannot enumerate '$RelativeFolder' on the iPhone." }
        foreach ($item in $items) {
            if ($item.IsFolder) {
                Get-PhoneFiles $item.GetFolder (Join-Path $RelativeFolder $item.Name)
                continue
            }

            # The displayed name can omit a known file extension in Explorer.
            $name = [string]$item.ExtendedProperty('System.FileName')
            if (-not $name) {
                $name = [string]$item.Name
                $extension = [string]$item.ExtendedProperty('System.FileExtension')
                if ($extension -and -not $name.EndsWith($extension, [StringComparison]::OrdinalIgnoreCase)) {
                    $name += $extension
                }
            }
            if (-not $name -or $name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0) {
                throw "Cannot determine a valid filename in '$RelativeFolder'."
            }

            # System.Size supports large videos; FolderItem.Size may be zero or 32-bit.
            $size = $item.ExtendedProperty('System.Size')
            if ($null -eq $size -or [string]::IsNullOrEmpty([string]$size)) {
                throw "Cannot read the size of '$RelativeFolder\$name'. Check that the original is stored on the iPhone."
            }
            $length = [long]$size
            if ($length -lt 0) { throw "Invalid file size for '$RelativeFolder\$name'." }
            [pscustomobject]@{
                RelativePath = Join-Path $RelativeFolder $name
                Length = $length
            }
        }
    }

    function Test-FileSize([string]$Path, [long]$Length) {
        $file = [IO.FileInfo]::new($Path)
        return $file.Exists -and $file.Length -eq $Length
    }

    function Wait-ForCopy([string]$Stage, [object[]]$Expected) {
        $lastProgress = [DateTime]::UtcNow
        $previousBytes = -1L
        $previousCount = -1
        $lastLog = [DateTime]::MinValue

        while ($true) {
            $bytes = 0L
            $complete = 0
            foreach ($entry in $Expected) {
                $path = Join-Path $Stage $entry.RelativePath
                $info = [IO.FileInfo]::new($path)
                if ($info.Exists) {
                    $bytes += $info.Length
                    if ($info.Length -eq $entry.Length) { $complete++ }
                }
            }

            if ($bytes -ne $previousBytes -or $complete -ne $previousCount) {
                $lastProgress = [DateTime]::UtcNow
                $previousBytes = $bytes
                $previousCount = $complete
            }
            Write-Progress -Activity 'Copying iPhone folders' -Status "$complete of $($Expected.Count) files have the expected size" -PercentComplete (100 * $complete / $Expected.Count)
            if ($LogProgress -and ([DateTime]::UtcNow - $lastLog).TotalSeconds -ge 10) {
                Write-Host "  Transfer progress: $complete/$($Expected.Count) files ($([Math]::Round($bytes / 1MB, 1)) MB)"
                $lastLog = [DateTime]::UtcNow
            }

            # CopyHere is asynchronous. Also check that the copied files are closed.
            if ($complete -eq $Expected.Count) {
                $ready = $true
                foreach ($entry in $Expected) {
                    $path = Join-Path $Stage $entry.RelativePath
                    try {
                        $stream = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None)
                        $stream.Dispose()
                    } catch {
                        $ready = $false
                        break
                    }
                }
                if ($ready) {
                    Write-Progress -Activity 'Copying iPhone folders' -Completed
                    return
                }
            }

            if (([DateTime]::UtcNow - $lastProgress).TotalSeconds -gt $StallSeconds) {
                Write-Progress -Activity 'Copying iPhone folders' -Completed
                $pending = @($Expected | Where-Object { -not (Test-FileSize (Join-Path $Stage $_.RelativePath) $_.Length) } | Select-Object -First 5 -ExpandProperty RelativePath)
                throw "Transfer stalled with $complete/$($Expected.Count) files complete. Pending examples: $($pending -join ', '). Partial transfer is in $Stage. Check the phone and any Explorer error, then run the script again."
            }
            Start-Sleep -Seconds 2
        }
    }

    function Save-VerifiedFiles([string]$Stage, [object[]]$Expected, [string]$Target, [string]$Conflicts) {
        foreach ($entry in $Expected) {
            $from = Join-Path $Stage $entry.RelativePath
            $to = Join-Path $Target $entry.RelativePath
            if (-not (Test-FileSize $from $entry.Length)) {
                throw "Transfer verification failed: $($entry.RelativePath)"
            }
            if (Test-FileSize $to $entry.Length) { continue }

            [IO.Directory]::CreateDirectory((Split-Path -Parent $to)) | Out-Null
            if ([IO.File]::Exists($to)) {
                # Keep the prior local file if its size differs from the phone.
                $old = Join-Path $Conflicts $entry.RelativePath
                [IO.Directory]::CreateDirectory((Split-Path -Parent $old)) | Out-Null
                [IO.File]::Move($to, $old)
                Write-Warning "Preserved previous local file in $old"
            }
            [IO.File]::Move($from, $to)
        }
    }

    $shell = New-Object -ComObject Shell.Application
    $phone = Get-ShellChild ($shell.NameSpace(17)) $PhoneName
    $storage = Get-ShellChild $phone.GetFolder $config.PhoneStorageName
    $dcim = (Get-ShellChild $storage.GetFolder $config.PhoneDcimName).GetFolder
    $folders = @($dcim.Items() | Where-Object { $_.IsFolder } | Sort-Object Name)
    if ($folders.Count -eq 0) { throw 'No DCIM folders found. Unlock the iPhone and reconnect the USB cable.' }
    if ($PSBoundParameters.ContainsKey('FolderNames')) {
        if ($FolderNames.Count -eq 0) { throw 'Select at least one DCIM folder.' }
        $availableNames = @($folders | ForEach-Object { [string]$_.Name })
        $unknown = @($FolderNames | Where-Object { $_ -notin $availableNames })
        if ($unknown.Count -gt 0) { throw "Selected DCIM folders are unavailable: $($unknown -join ', '). Refresh the folder list." }
        $folders = @($folders | Where-Object { $_.Name -in $FolderNames })
    }
    if ($ListFolders) {
        $folders | ForEach-Object { [string]$_.Name }
        return
    }

    $Destination = [IO.Path]::GetFullPath($Destination).TrimEnd('\')
    [IO.Directory]::CreateDirectory($Destination) | Out-Null
    $parent = Split-Path -Parent $Destination
    $runId = [guid]::NewGuid().ToString('N')
    $stageRoot = Join-Path $parent ('.iphone-transfer-' + $runId)
    $conflicts = Join-Path $parent ('iPhone-Import-Conflicts-' + $runId)
    $totalBatches = [int][Math]::Ceiling($folders.Count / [double]$BatchSize)
    $finished = 0
    $stopped = $false
    Write-Host "Found $($folders.Count) DCIM folders; batch size $BatchSize. Destination: $Destination"

    for ($start = 0; $start -lt $folders.Count; $start += $BatchSize) {
        if ($StopFile -and [IO.File]::Exists($StopFile)) {
            $stopped = $true
            break
        }
        $batch = @($folders | Select-Object -Skip $start -First $BatchSize)
        $batchNumber = [int]($start / $BatchSize) + 1
        Write-Host "`nBatch $batchNumber/$totalBatches - $($batch.Name -join ', ')"

        $pending = @()
        foreach ($folder in $batch) {
            $manifest = @(Get-PhoneFiles $folder.GetFolder $folder.Name)
            $seen = @{}
            foreach ($entry in $manifest) {
                if ($seen.ContainsKey($entry.RelativePath)) {
                    throw "The iPhone exposes multiple files with the same name: $($entry.RelativePath)"
                }
                $seen[$entry.RelativePath] = $true
            }

            $missing = @($manifest | Where-Object { -not (Test-FileSize (Join-Path $Destination $_.RelativePath) $_.Length) })
            if ($missing.Count -eq 0) {
                [IO.Directory]::CreateDirectory((Join-Path $Destination $folder.Name)) | Out-Null
                Write-Host "  Already complete: $($folder.Name) ($($manifest.Count) files)"
                $finished++
            } else {
                $pending += [pscustomobject]@{ Folder = $folder; Files = $manifest }
                Write-Host "  To copy: $($folder.Name) ($($missing.Count) missing or different-size files)"
            }
        }
        if ($pending.Count -eq 0) { continue }

        $stage = Join-Path $stageRoot ('batch-' + $batchNumber)
        [IO.Directory]::CreateDirectory($stage) | Out-Null
        $targetFolder = $shell.NameSpace($stage)
        if ($null -eq $targetFolder) { throw "Cannot open staging folder $stage" }

        # Some Shell providers support wildcard filtering of multiple folder names.
        # Verify the selected set before submitting a single multi-folder copy.
        $selected = $null
        $names = @($pending | ForEach-Object { $_.Folder.Name })
        if ($pending.Count -gt 1) {
            try {
                $selection = $dcim.Items()
                $selection.Filter(32, ($names -join ';')) | Out-Null
                $selectedNames = @($selection | ForEach-Object { $_.Name })
                if ($selectedNames.Count -eq $names.Count -and -not (Compare-Object $names $selectedNames)) {
                    $selected = $selection
                }
            } catch {
                Write-Host '  Multi-folder selection unavailable; using individual folder copies.'
            }
        }

        # Explorer CopyHere: suppress progress/error UI and folder creation prompts.
        # Transfer completion is verified by the polling loop above.
        $copyFlags = 4 + 512 + 1024
        if ($null -ne $selected) {
            $expected = @($pending | ForEach-Object { $_.Files })
            $targetFolder.CopyHere($selected, $copyFlags)
            Wait-ForCopy $stage $expected
            Save-VerifiedFiles $stage $expected $Destination $conflicts
            $finished += $pending.Count
        } else {
            foreach ($group in $pending) {
                Write-Host "  Copying $($group.Folder.Name)..."
                $targetFolder.CopyHere($group.Folder, $copyFlags)
                Wait-ForCopy $stage $group.Files
                Save-VerifiedFiles $stage $group.Files $Destination $conflicts
                $finished++
            }
        }

        # Only remove the private staging directory after all copies are verified.
        Remove-Item -LiteralPath $stage -Recurse -Force
        Write-Host "  Completed $finished/$($folders.Count) folders."
        Start-Sleep -Seconds 2
    }

    if ([IO.Directory]::Exists($stageRoot)) { Remove-Item -LiteralPath $stageRoot }
    if ($stopped) {
        Write-Host "`nImport stopped after the last completed batch. Verified $finished/$($folders.Count) folders in $Destination."
    } else {
        Write-Host "`nImport complete. Verified $finished/$($folders.Count) folders in $Destination."
    }
}

# ---------------------------------------------------------------------------
# NAS comparison and verified year-based backup
# ---------------------------------------------------------------------------

function Invoke-NasBackup {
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
    $config = Get-MigrationConfig
    if (-not $PSBoundParameters.ContainsKey('Source')) { $Source = $config.DcimDirectory }
    if (-not $PSBoundParameters.ContainsKey('Nas')) { $Nas = $config.NasShare }
    if ([string]::IsNullOrWhiteSpace($Nas)) {
        throw 'Set NasShare in vars/MigrationConfig.local.json or supply --nas before running the backup.'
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
        Write-Host 'Preview only. Use the backup command to copy the unique files.'
    }
}

# ---------------------------------------------------------------------------
# Windows Forms import interface
# ---------------------------------------------------------------------------

function Show-ImportGui {
    param([switch]$ValidateOnly)

    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()

    $importScript = $script:EntryScript
    $config = Get-MigrationConfig

    $script:language = $config.Language
    $chineseText = @{
        'Language' = '语言 / Language'
        'iPhone DCIM Import' = 'iPhone DCIM 导入'
        'iPhone photo import' = 'iPhone 照片导入'
        'Connect and unlock your iPhone.' = '请连接并解锁 iPhone。'
        'Save to' = '保存位置'
        'Browse...' = '浏览...'
        'Batch size' = '每批文件夹数'
        'DCIM folders' = 'DCIM 文件夹'
        'Select all' = '全选'
        'Clear' = '取消全选'
        'Refresh' = '刷新'
        'Import activity' = '导入日志'
        'Ready' = '就绪'
        'Ready to import' = '准备导入'
        'Start import' = '开始导入'
        'Stop after batch' = '本批完成后停止'
        'Reading DCIM folders...' = '正在读取 DCIM 文件夹...'
        'iPhone unavailable - unlock it and click Refresh.' = '无法访问 iPhone，请解锁后点击刷新。'
        'Could not read DCIM folders' = '无法读取 DCIM 文件夹'
        'Import running...' = '正在导入...'
        'Could not start import' = '无法启动导入'
        'Stopping after the current batch...' = '将在当前批次完成后停止...'
        'Stop requested. The current batch will finish first.' = '已请求停止，当前批次完成后将停止导入。'
        'Import stopped. Completed batches are saved.' = '导入已停止，已完成的批次已保存。'
        'Import complete' = '导入完成'
        'Choose the local DCIM import folder' = '请选择本地 DCIM 导入文件夹'
        'Stop after the current batch and close when it finishes?' = '是否在当前批次完成后停止导入并关闭窗口？'
        'Import running' = '正在导入'
        'Enter an absolute destination path.' = '请输入完整的目标路径。'
        '  Multi-folder selection unavailable; using individual folder copies.' = '  无法同时选择多个文件夹，将逐个复制文件夹。'
        'GUI progress log test' = 'GUI 进度日志测试'
    }

    # Keep filenames, folder names, counts and paths intact when translating activity.
    $chinesePatterns = @(
        @{ Pattern = '^([0-9]+) of ([0-9]+) folders selected$'; Replacement = '已选择 $1 / $2 个文件夹' },
        @{ Pattern = '^(.+) connected - ([0-9]+) DCIM folders$'; Replacement = '$1 已连接，共 $2 个 DCIM 文件夹' },
        @{ Pattern = '^Starting import of ([0-9]+) selected folders to (.+)$'; Replacement = '开始将 $1 个选定文件夹导入 $2' },
        @{ Pattern = '^Found ([0-9]+) DCIM folders; batch size ([0-9]+)\. Destination: (.+)$'; Replacement = '找到 $1 个 DCIM 文件夹，每批 $2 个，目标位置：$3' },
        @{ Pattern = '^Batch ([0-9]+)/([0-9]+) - (.+)$'; Replacement = '批次 $1/$2 - $3' },
        @{ Pattern = '^([ ]*)Already complete: (.+) \(([0-9]+) files\)$'; Replacement = '${1}已完成：$2（$3 个文件）' },
        @{ Pattern = '^([ ]*)To copy: (.+) \(([0-9]+) missing or different-size files\)$'; Replacement = '${1}待复制：$2（$3 个缺失或大小不同的文件）' },
        @{ Pattern = '^([ ]*)Copying (.+)\.\.\.$'; Replacement = '${1}正在复制 $2...' },
        @{ Pattern = '^([ ]*)Transfer progress: ([0-9]+)/([0-9]+) files \((.+) MB\)$'; Replacement = '${1}传输进度：$2/$3 个文件（$4 MB）' },
        @{ Pattern = '^([ ]*)Completed ([0-9]+)/([0-9]+) folders\.$'; Replacement = '${1}已完成 $2/$3 个文件夹。' },
        @{ Pattern = '^Import complete\. Verified ([0-9]+)/([0-9]+) folders in (.+)\.$'; Replacement = '导入完成。已在 $3 验证 $1/$2 个文件夹。' },
        @{ Pattern = '^Import stopped after the last completed batch\. Verified ([0-9]+)/([0-9]+) folders in (.+)\.$'; Replacement = '导入已停止。已在 $3 验证 $1/$2 个文件夹。' },
        @{ Pattern = '^Import failed \(exit code ([0-9]+)\)\. See activity\.$'; Replacement = '导入失败（退出代码 $1），请查看导入日志。' },
        @{ Pattern = '^WARNING: Preserved previous local file in (.+)$'; Replacement = '警告：已保留原本地文件 $1' },
        @{ Pattern = '^WARNING: GUI warning log test$'; Replacement = '警告：GUI 警告日志测试' },
        @{ Pattern = '^WARNING: (.+)$'; Replacement = '警告：$1' },
        @{ Pattern = '^ERROR: (.+)$'; Replacement = '错误：$1' },
        @{ Pattern = '^Could not read process output: (.+)$'; Replacement = '无法读取进程输出：$1' },
        @{ Pattern = '^Could not request stop: (.+)$'; Replacement = '无法请求停止：$1' }
    )

    function Convert-DisplayText([string]$Text) {
        if ($script:language -eq 'en') { return $Text }
        if ($chineseText.ContainsKey($Text)) { return $chineseText[$Text] }
        foreach ($entry in $chinesePatterns) {
            if ($Text -match $entry.Pattern) { return $Text -replace $entry.Pattern, $entry.Replacement }
        }
        return $Text
    }

    $form = New-Object Windows.Forms.Form
    $form.Text = 'iPhone DCIM Import'
    $form.StartPosition = 'CenterScreen'
    $form.ClientSize = New-Object Drawing.Size(1000, 670)
    $form.MinimumSize = New-Object Drawing.Size(820, 560)
    $form.Font = New-Object Drawing.Font($config.EnglishFont, 10)
    $form.BackColor = [Drawing.Color]::FromArgb(244, 247, 250)
    $form.ForeColor = [Drawing.Color]::FromArgb(28, 40, 54)
    $form.AutoScaleMode = [Windows.Forms.AutoScaleMode]::Dpi

    $menu = New-Object Windows.Forms.MenuStrip
    $languageMenu = New-Object Windows.Forms.ToolStripMenuItem('Language')
    $englishMenuItem = New-Object Windows.Forms.ToolStripMenuItem('English')
    $chineseMenuItem = New-Object Windows.Forms.ToolStripMenuItem('简体中文')
    [void]$languageMenu.DropDownItems.Add($englishMenuItem)
    [void]$languageMenu.DropDownItems.Add($chineseMenuItem)
    [void]$menu.Items.Add($languageMenu)
    $form.MainMenuStrip = $menu
    $form.Controls.Add($menu)

    function New-Button([string]$Text, [int]$Width) {
        $button = New-Object Windows.Forms.Button
        $button.Text = $Text
        $button.Size = New-Object Drawing.Size($Width, 32)
        $button.Margin = New-Object Windows.Forms.Padding(0, 0, 6, 0)
        $button.UseVisualStyleBackColor = $true
        return $button
    }

    function New-Label([string]$Text) {
        $label = New-Object Windows.Forms.Label
        $label.Text = $Text
        $label.Dock = 'Fill'
        $label.TextAlign = 'MiddleLeft'
        return $label
    }

    function Add-Row($Table, [string]$Style, [float]$Height) {
        [void]$Table.RowStyles.Add((New-Object Windows.Forms.RowStyle($Style, $Height)))
    }

    function Add-Column($Table, [string]$Style, [float]$Width) {
        [void]$Table.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle($Style, $Width)))
    }

    $layout = New-Object Windows.Forms.TableLayoutPanel
    $layout.Dock = 'Fill'
    $layout.Padding = New-Object Windows.Forms.Padding(18, 14, 18, 14)
    $layout.ColumnCount = 1
    $layout.RowCount = 4
    Add-Column $layout 'Percent' 100
    Add-Row $layout 'Absolute' 65
    Add-Row $layout 'Absolute' 48
    Add-Row $layout 'Percent' 100
    Add-Row $layout 'Absolute' 48
    $form.Controls.Add($layout)
    $layout.BringToFront()

    $header = New-Object Windows.Forms.Panel
    $header.Dock = 'Fill'
    $title = New-Object Windows.Forms.Label
    $title.Text = 'iPhone photo import'
    $title.Font = New-Object Drawing.Font($config.EnglishHeadingFont, 21)
    $title.AutoSize = $true
    $title.Location = New-Object Drawing.Point(0, 0)
    $header.Controls.Add($title)
    $connection = New-Object Windows.Forms.Label
    $connection.Text = 'Connect and unlock your iPhone.'
    $connection.ForeColor = [Drawing.Color]::FromArgb(83, 98, 113)
    $connection.AutoSize = $true
    $connection.Location = New-Object Drawing.Point(2, 40)
    $header.Controls.Add($connection)
    $layout.Controls.Add($header, 0, 0)

    $settings = New-Object Windows.Forms.TableLayoutPanel
    $settings.Dock = 'Fill'
    $settings.ColumnCount = 5
    $settings.RowCount = 1
    Add-Column $settings 'Absolute' 90
    Add-Column $settings 'Percent' 100
    Add-Column $settings 'Absolute' 95
    Add-Column $settings 'Absolute' 95
    Add-Column $settings 'Absolute' 66
    Add-Row $settings 'Percent' 100
    $destinationLabel = New-Label 'Save to'
    $settings.Controls.Add($destinationLabel, 0, 0)
    $destinationBox = New-Object Windows.Forms.TextBox
    $destinationBox.Text = $config.DcimDirectory
    $destinationBox.Dock = 'Fill'
    $destinationBox.Margin = New-Object Windows.Forms.Padding(3, 7, 8, 0)
    $settings.Controls.Add($destinationBox, 1, 0)
    $browseButton = New-Button 'Browse...' 84
    $browseButton.Margin = New-Object Windows.Forms.Padding(0, 3, 8, 0)
    $settings.Controls.Add($browseButton, 2, 0)
    $batchLabel = New-Label 'Batch size'
    $settings.Controls.Add($batchLabel, 3, 0)
    $batchBox = New-Object Windows.Forms.NumericUpDown
    $batchBox.Minimum = 1
    $batchBox.Maximum = 100
    $batchBox.Value = $config.BatchSize
    $batchBox.Dock = 'Fill'
    $batchBox.Margin = New-Object Windows.Forms.Padding(0, 7, 0, 0)
    $settings.Controls.Add($batchBox, 4, 0)
    $layout.Controls.Add($settings, 0, 1)

    $body = New-Object Windows.Forms.SplitContainer
    $body.Dock = 'Fill'
    $body.Size = New-Object Drawing.Size(940, 460)
    $body.Panel1MinSize = 270
    $body.Panel2MinSize = 280
    $body.SplitterDistance = 335
    $body.SplitterWidth = 10
    $layout.Controls.Add($body, 0, 2)

    $left = New-Object Windows.Forms.TableLayoutPanel
    $left.Dock = 'Fill'
    $left.ColumnCount = 1
    $left.RowCount = 4
    Add-Column $left 'Percent' 100
    Add-Row $left 'Absolute' 32
    Add-Row $left 'Absolute' 38
    Add-Row $left 'Percent' 100
    Add-Row $left 'Absolute' 30
    $body.Panel1.Controls.Add($left)
    $foldersTitle = New-Label 'DCIM folders'
    $foldersTitle.Font = New-Object Drawing.Font($config.EnglishHeadingFont, 13)
    $left.Controls.Add($foldersTitle, 0, 0)
    $folderActions = New-Object Windows.Forms.FlowLayoutPanel
    $folderActions.Dock = 'Fill'
    $folderActions.WrapContents = $false
    $folderActions.Margin = New-Object Windows.Forms.Padding(0)
    $allButton = New-Button 'Select all' 91
    $noneButton = New-Button 'Clear' 75
    $refreshButton = New-Button 'Refresh' 88
    $folderActions.Controls.AddRange(@($allButton, $noneButton, $refreshButton))
    $left.Controls.Add($folderActions, 0, 1)

    $folderList = New-Object Windows.Forms.CheckedListBox
    $folderList.Dock = 'Fill'
    $folderList.CheckOnClick = $true
    $folderList.IntegralHeight = $false
    $folderList.Margin = New-Object Windows.Forms.Padding(0)
    $folderList.BackColor = [Drawing.Color]::White
    $left.Controls.Add($folderList, 0, 2)
    $selectionLabel = New-Label '0 folders selected'
    $selectionLabel.ForeColor = [Drawing.Color]::FromArgb(83, 98, 113)
    $left.Controls.Add($selectionLabel, 0, 3)

    $right = New-Object Windows.Forms.TableLayoutPanel
    $right.Dock = 'Fill'
    $right.ColumnCount = 1
    $right.RowCount = 2
    Add-Column $right 'Percent' 100
    Add-Row $right 'Absolute' 32
    Add-Row $right 'Percent' 100
    $body.Panel2.Controls.Add($right)
    $logTitle = New-Label 'Import activity'
    $logTitle.Font = New-Object Drawing.Font($config.EnglishHeadingFont, 13)
    $right.Controls.Add($logTitle, 0, 0)
    $activity = New-Object Windows.Forms.TextBox
    $activity.Dock = 'Fill'
    $activity.Multiline = $true
    $activity.ReadOnly = $true
    $activity.WordWrap = $false
    $activity.ScrollBars = 'Both'
    $activity.BackColor = [Drawing.Color]::White
    $activity.Font = New-Object Drawing.Font($config.EnglishLogFont, 10)
    $activity.Margin = New-Object Windows.Forms.Padding(0)
    $right.Controls.Add($activity, 0, 1)

    $footer = New-Object Windows.Forms.TableLayoutPanel
    $footer.Dock = 'Fill'
    $footer.ColumnCount = 4
    $footer.RowCount = 1
    Add-Column $footer 'Percent' 100
    Add-Column $footer 'Absolute' 105
    Add-Column $footer 'Absolute' 165
    Add-Column $footer 'Absolute' 130
    Add-Row $footer 'Percent' 100
    $status = New-Label 'Ready'
    $status.AutoEllipsis = $true
    $footer.Controls.Add($status, 0, 0)
    $progress = New-Object Windows.Forms.ProgressBar
    $progress.Dock = 'Fill'
    $progress.Style = 'Blocks'
    $progress.Margin = New-Object Windows.Forms.Padding(0, 13, 12, 13)
    $footer.Controls.Add($progress, 1, 0)
    $stopButton = New-Button 'Stop after batch' 155
    $stopButton.Enabled = $false
    $stopButton.Margin = New-Object Windows.Forms.Padding(0, 8, 8, 0)
    $footer.Controls.Add($stopButton, 2, 0)
    $startButton = New-Button 'Start import' 130
    $startButton.BackColor = [Drawing.Color]::FromArgb(33, 102, 181)
    $startButton.ForeColor = [Drawing.Color]::White
    $startButton.UseVisualStyleBackColor = $false
    $startButton.FlatStyle = 'Flat'
    $startButton.FlatAppearance.BorderSize = 0
    $startButton.Margin = New-Object Windows.Forms.Padding(0, 8, 0, 0)
    $startButton.Enabled = $false
    $footer.Controls.Add($startButton, 3, 0)
    $layout.Controls.Add($footer, 0, 3)

    $script:worker = $null
    $script:stdoutTask = $null
    $script:stderrTask = $null
    $script:selectionFile = $null
    $script:stopFile = $null
    $script:stopRequested = $false
    $script:stopped = $false
    $script:closeWhenDone = $false
    $script:connectionText = 'Connect and unlock your iPhone.'
    $script:statusText = 'Ready'
    $script:activityLines = New-Object 'System.Collections.Generic.List[string]'
    $timer = New-Object Windows.Forms.Timer
    $timer.Interval = 250

    function Add-Activity([string]$Line) {
        $script:activityLines.Add($Line)
        $activity.AppendText((Convert-DisplayText $Line) + [Environment]::NewLine)
        $activity.SelectionStart = $activity.TextLength
        $activity.ScrollToCaret()
    }

    function Set-ConnectionText([string]$Text) {
        $script:connectionText = $Text
        $connection.Text = Convert-DisplayText $Text
    }

    function Set-StatusText([string]$Text) {
        $script:statusText = $Text
        $status.Text = Convert-DisplayText $Text
    }

    function Update-Selection([int]$Count = -1) {
        if ($Count -lt 0) { $Count = $folderList.CheckedItems.Count }
        $selectionLabel.Text = Convert-DisplayText "$Count of $($folderList.Items.Count) folders selected"
        $startButton.Enabled = ($null -eq $script:worker -and $Count -gt 0)
    }

    function Set-Language([string]$Language) {
        $script:language = $Language
        $englishMenuItem.Checked = ($Language -eq 'en')
        $chineseMenuItem.Checked = ($Language -eq 'zh-CN')
        $languageMenu.Text = if ($Language -eq 'en') { 'Language / 语言' } else { Convert-DisplayText 'Language' }

        if ($Language -eq 'zh-CN') {
            $form.Font = New-Object Drawing.Font($config.ChineseFont, 10)
            $title.Font = New-Object Drawing.Font($config.ChineseFont, 21, [Drawing.FontStyle]::Bold)
            $foldersTitle.Font = New-Object Drawing.Font($config.ChineseFont, 13, [Drawing.FontStyle]::Bold)
            $logTitle.Font = $foldersTitle.Font
            $activity.Font = New-Object Drawing.Font($config.ChineseFont, 10)
        } else {
            $form.Font = New-Object Drawing.Font($config.EnglishFont, 10)
            $title.Font = New-Object Drawing.Font($config.EnglishHeadingFont, 21)
            $foldersTitle.Font = New-Object Drawing.Font($config.EnglishHeadingFont, 13)
            $logTitle.Font = $foldersTitle.Font
            $activity.Font = New-Object Drawing.Font($config.EnglishLogFont, 10)
        }
        $menu.Font = $form.Font

        $form.Text = Convert-DisplayText 'iPhone DCIM Import'
        $title.Text = Convert-DisplayText 'iPhone photo import'
        $destinationLabel.Text = Convert-DisplayText 'Save to'
        $browseButton.Text = Convert-DisplayText 'Browse...'
        $batchLabel.Text = Convert-DisplayText 'Batch size'
        $foldersTitle.Text = Convert-DisplayText 'DCIM folders'
        $allButton.Text = Convert-DisplayText 'Select all'
        $noneButton.Text = Convert-DisplayText 'Clear'
        $refreshButton.Text = Convert-DisplayText 'Refresh'
        $logTitle.Text = Convert-DisplayText 'Import activity'
        $stopButton.Text = Convert-DisplayText 'Stop after batch'
        $startButton.Text = Convert-DisplayText 'Start import'
        Set-ConnectionText $script:connectionText
        Set-StatusText $script:statusText
        Update-Selection

        $activity.Clear()
        foreach ($line in $script:activityLines) {
            $activity.AppendText((Convert-DisplayText $line) + [Environment]::NewLine)
        }
        $activity.SelectionStart = $activity.TextLength
        $activity.ScrollToCaret()
    }

    function Set-Running([bool]$Running) {
        foreach ($control in @($folderList, $allButton, $noneButton, $refreshButton, $destinationBox, $browseButton, $batchBox)) {
            $control.Enabled = -not $Running
        }
        $stopButton.Enabled = $Running
        if ($Running) {
            $progress.Style = 'Marquee'
            $progress.MarqueeAnimationSpeed = 30
        } else {
            $progress.Style = 'Blocks'
            $progress.Value = 0
        }
        Update-Selection
    }

    function Refresh-Folders {
        $previous = @($folderList.CheckedItems | ForEach-Object { [string]$_ })
        $selectAll = ($folderList.Items.Count -eq 0 -or $previous.Count -eq $folderList.Items.Count)
        Set-ConnectionText 'Reading DCIM folders...'
        $form.Cursor = [Windows.Forms.Cursors]::WaitCursor
        try {
            $names = @(Invoke-IPhoneImport -ListFolders)
            $folderList.BeginUpdate()
            try {
                $folderList.Items.Clear()
                foreach ($name in $names) {
                    [void]$folderList.Items.Add([string]$name, ($selectAll -or $name -in $previous))
                }
            } finally {
                $folderList.EndUpdate()
            }
            Set-ConnectionText "$($config.PhoneName) connected - $($names.Count) DCIM folders"
            Set-StatusText 'Ready to import'
        } catch {
            $folderList.Items.Clear()
            Set-ConnectionText 'iPhone unavailable - unlock it and click Refresh.'
            Set-StatusText 'Could not read DCIM folders'
            Add-Activity $_.Exception.Message
        } finally {
            $form.Cursor = [Windows.Forms.Cursors]::Default
            Update-Selection
        }
    }

    function ConvertTo-Literal([string]$Value) {
        return "'" + $Value.Replace("'", "''") + "'"
    }

    function Remove-WorkerFiles {
        foreach ($path in @($script:selectionFile, $script:stopFile)) {
            if ($path -and [IO.File]::Exists($path)) { [IO.File]::Delete($path) }
        }
        $script:selectionFile = $null
        $script:stopFile = $null
    }

    function Start-Import {
        if ($null -ne $script:worker) { return }
        $names = @($folderList.CheckedItems | ForEach-Object { [string]$_ })
        if ($names.Count -eq 0) { return }
        try {
            $destinationText = $destinationBox.Text.Trim()
            if (-not $destinationText -or -not [IO.Path]::IsPathRooted($destinationText)) {
                throw 'Enter an absolute destination path.'
            }
            $destination = [IO.Path]::GetFullPath($destinationText)
            $id = [guid]::NewGuid().ToString('N')
            $script:selectionFile = Join-Path ([IO.Path]::GetTempPath()) "iphone-selection-$id.txt"
            $script:stopFile = Join-Path ([IO.Path]::GetTempPath()) "iphone-stop-$id.txt"
            [IO.File]::WriteAllLines($script:selectionFile, [string[]]$names, [Text.UTF8Encoding]::new($false))

            # A separate STA PowerShell process keeps the GUI responsive during USB copies.
            $workerMode = if ($ValidateOnly) { 'list-folders' } else { 'import' }
            $workerArguments = "--folder-file $(ConvertTo-Literal $script:selectionFile)"
            if (-not $ValidateOnly) {
                $workerArguments += " --destination $(ConvertTo-Literal $destination) --batch-size $([int]$batchBox.Value) --log-progress --stop-file $(ConvertTo-Literal $script:stopFile)"
            }
            $testLog = if ($ValidateOnly) {
                "Write-Host 'GUI progress log test'`n        Write-Warning 'GUI warning log test'"
            } else { '' }
            $command = @"
    `$ErrorActionPreference = 'Stop'
    `$ProgressPreference = 'SilentlyContinue'
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false)
    try {
        & {
            & $(ConvertTo-Literal $importScript) $workerMode $workerArguments
            $testLog
        } 3>&1 6>&1 | ForEach-Object {
            if (`$_ -is [System.Management.Automation.WarningRecord]) {
                [Console]::WriteLine('WARNING: ' + `$_.Message)
            } else {
                [Console]::WriteLine([string]`$_)
            }
        }
        exit 0
    } catch {
        [Console]::Error.WriteLine(`$_.Exception.Message)
        exit 1
    }
"@
            $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
            $info = New-Object Diagnostics.ProcessStartInfo
            $info.FileName = Join-Path $PSHOME 'powershell.exe'
            $info.Arguments = "-NoLogo -NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded"
            $info.WorkingDirectory = $PSScriptRoot
            $info.UseShellExecute = $false
            $info.CreateNoWindow = $true
            $info.RedirectStandardOutput = $true
            $info.RedirectStandardError = $true
            $info.StandardOutputEncoding = [Text.Encoding]::UTF8
            $info.StandardErrorEncoding = [Text.Encoding]::UTF8

            $script:worker = New-Object Diagnostics.Process
            $script:worker.StartInfo = $info
            [void]$script:worker.Start()
            $script:stdoutTask = $script:worker.StandardOutput.ReadLineAsync()
            $script:stderrTask = $script:worker.StandardError.ReadLineAsync()
            $script:stopRequested = $false
            $script:stopped = $false
            Add-Activity "Starting import of $($names.Count) selected folders to $destination"
            Set-StatusText 'Import running...'
            Set-Running $true
            $timer.Start()
        } catch {
            if ($null -ne $script:worker) { $script:worker.Dispose(); $script:worker = $null }
            Remove-WorkerFiles
            Set-Running $false
            Set-StatusText 'Could not start import'
            Add-Activity $_.Exception.Message
        }
    }

    function Receive-WorkerLines($Reader, [ref]$Task, [string]$Prefix) {
        # Only read completed tasks, so polling never blocks the form's UI thread.
        for ($i = 0; $i -lt 100 -and $null -ne $Task.Value -and $Task.Value.IsCompleted; $i++) {
            try {
                $line = $Task.Value.GetAwaiter().GetResult()
                if ($null -eq $line) { $Task.Value = $null; break }
                Add-Activity ($Prefix + $line)
                if ($line -like 'Import stopped after*') { $script:stopped = $true }
                if (-not $script:stopRequested -and ($line -like 'Batch */*' -or $line -like '*Transfer progress:*')) {
                    Set-StatusText ($line.Trim())
                }
                $Task.Value = $Reader.ReadLineAsync()
            } catch {
                Add-Activity ('Could not read process output: ' + $_.Exception.Message)
                $Task.Value = $null
            }
        }
    }

    function Request-Stop {
        if ($null -eq $script:worker -or $script:stopRequested) { return }
        try {
            [IO.File]::WriteAllText($script:stopFile, 'stop')
            $script:stopRequested = $true
            $stopButton.Enabled = $false
            Set-StatusText 'Stopping after the current batch...'
            Add-Activity 'Stop requested. The current batch will finish first.'
        } catch {
            Add-Activity ('Could not request stop: ' + $_.Exception.Message)
        }
    }

    $timer.Add_Tick({
        if ($null -eq $script:worker) { return }
        Receive-WorkerLines $script:worker.StandardOutput ([ref]$script:stdoutTask) ''
        Receive-WorkerLines $script:worker.StandardError ([ref]$script:stderrTask) 'ERROR: '
        if ($script:worker.HasExited -and $null -eq $script:stdoutTask -and $null -eq $script:stderrTask) {
            $timer.Stop()
            $exitCode = $script:worker.ExitCode
            $script:worker.Dispose()
            $script:worker = $null
            Remove-WorkerFiles
            Set-Running $false
            if ($exitCode -ne 0) {
                Set-StatusText "Import failed (exit code $exitCode). See activity."
            } elseif ($script:stopped) {
                Set-StatusText 'Import stopped. Completed batches are saved.'
            } else {
                Set-StatusText 'Import complete'
                $progress.Value = 100
            }
            Add-Activity $script:statusText
            if ($script:closeWhenDone) { $form.Close() }
        }
    })

    $folderList.Add_ItemCheck({
        param($sender, $event)
        $count = $folderList.CheckedItems.Count
        if ($event.CurrentValue -ne $event.NewValue) {
            if ($event.NewValue -eq [Windows.Forms.CheckState]::Checked) { $count++ } else { $count-- }
        }
        Update-Selection $count
    })
    $allButton.Add_Click({
        for ($i = 0; $i -lt $folderList.Items.Count; $i++) { $folderList.SetItemChecked($i, $true) }
        Update-Selection
    })
    $noneButton.Add_Click({
        for ($i = 0; $i -lt $folderList.Items.Count; $i++) { $folderList.SetItemChecked($i, $false) }
        Update-Selection
    })
    $refreshButton.Add_Click({ Refresh-Folders })
    $englishMenuItem.Add_Click({ Set-Language 'en' })
    $chineseMenuItem.Add_Click({ Set-Language 'zh-CN' })
    $browseButton.Add_Click({
        $dialog = New-Object Windows.Forms.FolderBrowserDialog
        $dialog.Description = Convert-DisplayText 'Choose the local DCIM import folder'
        if ([IO.Directory]::Exists($destinationBox.Text)) { $dialog.SelectedPath = $destinationBox.Text }
        if ($dialog.ShowDialog($form) -eq [Windows.Forms.DialogResult]::OK) { $destinationBox.Text = $dialog.SelectedPath }
        $dialog.Dispose()
    })
    $startButton.Add_Click({ Start-Import })
    $stopButton.Add_Click({ Request-Stop })
    $form.Add_FormClosing({
        param($sender, $event)
        if ($null -ne $script:worker) {
            $event.Cancel = $true
            $choice = [Windows.Forms.MessageBox]::Show($form, (Convert-DisplayText 'Stop after the current batch and close when it finishes?'), (Convert-DisplayText 'Import running'), 'YesNo', 'Question')
            if ($choice -eq [Windows.Forms.DialogResult]::Yes) {
                $script:closeWhenDone = $true
                Request-Stop
            }
        }
    })

    Set-Language $config.Language
    if ($ValidateOnly) {
        Set-Language 'en'
        Refresh-Folders
        $form.PerformLayout()
        if ($layout.Top -lt $menu.Bottom) { throw 'Language menu overlaps the main layout.' }
        Write-Output "GUI initialized. $($folderList.Items.Count) folders listed; $($folderList.CheckedItems.Count) checked."
        if ($folderList.Items.Count -gt 1) {
            for ($i = 0; $i -lt $folderList.Items.Count; $i++) { $folderList.SetItemChecked($i, $false) }
            if ($folderList.CheckedItems.Count -ne 0 -or $startButton.Enabled) { throw 'Clear selection failed.' }
            $folderList.SetItemChecked(0, $true)
            $folderList.SetItemChecked($folderList.Items.Count - 1, $true)
            $selectedNames = @($folderList.CheckedItems | ForEach-Object { [string]$_ })
            if ($selectedNames.Count -ne 2 -or -not $startButton.Enabled) { throw 'Selective folder check failed.' }
            Start-Import
            $deadline = [DateTime]::UtcNow.AddSeconds(30)
            while ($null -ne $script:worker -and [DateTime]::UtcNow -lt $deadline) {
                [Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 100
            }
            if ($null -ne $script:worker -or $status.Text -ne 'Import complete') { throw "Read-only worker test failed: $($activity.Text)" }
            foreach ($name in $selectedNames) {
                if ($name -notin $activity.Lines) { throw "Selected folder was not returned by worker: $name" }
            }
            if ('GUI progress log test' -notin $activity.Lines -or 'WARNING: GUI warning log test' -notin $activity.Lines -or
                $activity.Text -match 'ERROR:|<Objs|#< CLIXML') {
                throw "Worker log formatting test failed: $($activity.Text)"
            }
            Write-Output 'Selective-folder worker and plain-text log tests passed (read-only listing).'
        }
        Set-Language 'zh-CN'
        if ($startButton.Text -ne '开始导入' -or $englishMenuItem.Checked -or -not $chineseMenuItem.Checked -or
            (Convert-DisplayText 'Batch 1/15 - 100APPLE') -ne '批次 1/15 - 100APPLE') {
            throw 'Chinese language selection test failed.'
        }
        if ($folderList.Items.Count -gt 1 -and ('GUI 进度日志测试' -notin $activity.Lines -or '警告：GUI 警告日志测试' -notin $activity.Lines)) {
            throw 'Chinese activity translation test failed.'
        }
        Set-Language 'en'
        if ($startButton.Text -ne 'Start import' -or -not $englishMenuItem.Checked -or $chineseMenuItem.Checked -or
            ($folderList.Items.Count -gt 1 -and 'GUI progress log test' -notin $activity.Lines)) {
            throw 'English language selection test failed.'
        }
        Write-Output 'English and Simplified Chinese language-switching tests passed.'
        $timer.Dispose()
        $form.Dispose()
        return
    }
    $form.Add_Shown({ Refresh-Folders })
    [void]$form.ShowDialog()
    $timer.Dispose()
    $form.Dispose()
}

# ---------------------------------------------------------------------------
# Windows Forms backup interface
# ---------------------------------------------------------------------------

function Show-BackupGui {
    param([switch]$ValidateOnly)

    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()
    $backupScript = $script:EntryScript
    $config = Get-MigrationConfig

    $script:language = $config.Language
    $zh = @{
        'NAS photo backup' = 'NAS 照片备份'; 'Language / 语言' = '语言 / Language'
        'Local photos' = '本地照片'; 'NAS share' = 'NAS 共享'; 'Comparison plan' = '比对计划'
        'Browse...' = '浏览...'; 'Compare NAS' = '比对 NAS'; 'Copy unique files' = '复制不重复文件'
        'Stop after file' = '当前文件后停止'; 'Files by year' = '按年份统计'; 'Year' = '年份'
        'Files' = '文件数'; 'Size (GiB)' = '大小 (GiB)'; 'Backup activity' = '备份日志'
        'No comparison plan loaded.' = '尚未加载比对计划。'; 'Ready' = '就绪'
        'Comparing NAS files...' = '正在比对 NAS 文件...'; 'Copying unique files...' = '正在复制不重复文件...'
        'Comparison complete' = '比对完成'; 'Backup complete' = '备份完成'
        'Stopped. Completed copies are verified.' = '已停止，已完成的复制均已验证。'
        'Paths changed. Compare again or load a matching plan.' = '路径已更改，请重新比对或加载匹配的计划。'
        'The plan does not match the current paths.' = '比对计划与当前路径不匹配。'
        'Could not start operation' = '无法启动操作'; 'Stopping at the next file boundary...' = '将在当前文件完成后停止...'
        'Stop requested.' = '已请求停止。'; 'Choose the local DCIM source folder' = '请选择本地 DCIM 源文件夹'
        'A backup operation is running' = '备份任务正在运行'; 'Stop after the current file and close when finished?' = '是否在当前文件完成后停止并关闭窗口？'
        'Scanning NAS for files of matching sizes...' = '正在扫描 NAS 中大小匹配的文件...'
        'Preview only. Use the backup command to copy the unique files.' = '预览完成，可以复制不重复文件。'
    }
    $patterns = @(
        @{ P='^Plan loaded: ([0-9]+) files, (.+) GiB, ([0-9]+) years$'; R='已加载计划：$1 个文件，$2 GiB，共 $3 个年份' },
        @{ P='^NAS scan: ([0-9]+) files checked, ([0-9]+) matching-size files hashed\.$'; R='NAS 扫描：已检查 $1 个文件，已计算 $2 个匹配大小文件的哈希值。' },
        @{ P='^NAS scan complete\. ([0-9]+) files checked, ([0-9]+) files hashed\.$'; R='NAS 扫描完成。已检查 $1 个文件，已计算 $2 个文件的哈希值。' },
        @{ P='^Progress: ([0-9]+)/([0-9]+) files checked\.$'; R='进度：已检查 $1/$2 个文件。' },
        @{ P='^Using completed comparison: ([0-9]+) unique-file candidates\.$'; R='使用已完成的比对结果：$1 个不重复文件。' },
        @{ P='^Would copy (.+)$'; R='计划复制 $1' },
        @{ P='^Copied (.+)$'; R='已复制 $1' },
        @{ P='^Compared: ([0-9]+) \| Duplicates: ([0-9]+) \| New: ([0-9]+)$'; R='已比对：$1 | 重复：$2 | 新文件：$3' },
        @{ P='^Year ([0-9]+) : ([0-9]+) files$'; R='年份 $1：$2 个文件' },
        @{ P='^Unique data: (.+) GiB; filename conflicts resolved: ([0-9]+)$'; R='不重复数据：$1 GiB；已解决 $2 个文件名冲突' },
        @{ P='^Comparison plan saved: (.+)$'; R='比对计划已保存：$1' },
        @{ P='^Operation failed \(exit code ([0-9]+)\)\.$'; R='操作失败（退出代码 $1）。' },
        @{ P='^ERROR: (.+)$'; R='错误：$1' },
        @{ P='^WARNING: (.+)$'; R='警告：$1' }
    )
    function T([string]$Text) {
        if ($script:language -eq 'en') { return $Text }
        if ($zh.ContainsKey($Text)) { return $zh[$Text] }
        foreach ($pattern in $patterns) {
            if ($Text -match $pattern.P) { return $Text -replace $pattern.P,$pattern.R }
        }
        return $Text
    }
    function New-Label([string]$Text) {
        $c=New-Object Windows.Forms.Label; $c.Text=$Text; $c.Dock='Fill'; $c.TextAlign='MiddleLeft'; return $c
    }
    function New-Button([string]$Text) {
        $c=New-Object Windows.Forms.Button; $c.Text=$Text; $c.Dock='Fill'; $c.Margin=New-Object Windows.Forms.Padding(3,4,3,4); return $c
    }
    function Add-Row($Table,[string]$Style,[float]$Size) { [void]$Table.RowStyles.Add((New-Object Windows.Forms.RowStyle($Style,$Size))) }
    function Add-Column($Table,[string]$Style,[float]$Size) { [void]$Table.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle($Style,$Size))) }

    $form=New-Object Windows.Forms.Form
    $form.Text='NAS photo backup'; $form.StartPosition='CenterScreen'; $form.ClientSize=New-Object Drawing.Size(1000,680)
    $form.MinimumSize=New-Object Drawing.Size(800,560); $form.Font=New-Object Drawing.Font($config.EnglishFont,10)
    $form.BackColor=[Drawing.Color]::FromArgb(244,247,250); $form.AutoScaleMode='Dpi'
    $menu=New-Object Windows.Forms.MenuStrip
    $languageMenu=New-Object Windows.Forms.ToolStripMenuItem('Language / 语言')
    $enMenu=New-Object Windows.Forms.ToolStripMenuItem('English'); $cnMenu=New-Object Windows.Forms.ToolStripMenuItem('简体中文')
    [void]$languageMenu.DropDownItems.Add($enMenu); [void]$languageMenu.DropDownItems.Add($cnMenu); [void]$menu.Items.Add($languageMenu)
    $form.MainMenuStrip=$menu; $form.Controls.Add($menu)

    $root=New-Object Windows.Forms.TableLayoutPanel
    $root.Dock='Fill'; $root.Padding=New-Object Windows.Forms.Padding(18,12,18,12); $root.ColumnCount=1; $root.RowCount=5
    Add-Column $root 'Percent' 100
    Add-Row $root 'Absolute' 45; Add-Row $root 'Absolute' 115; Add-Row $root 'Absolute' 40; Add-Row $root 'Percent' 100; Add-Row $root 'Absolute' 48
    $form.Controls.Add($root); $root.BringToFront()
    $title=New-Label 'NAS photo backup'; $title.Font=New-Object Drawing.Font($config.EnglishHeadingFont,21); $root.Controls.Add($title,0,0)

    $settings=New-Object Windows.Forms.TableLayoutPanel
    $settings.Dock='Fill'; $settings.ColumnCount=3; $settings.RowCount=3
    Add-Column $settings 'Absolute' 145; Add-Column $settings 'Percent' 100; Add-Column $settings 'Absolute' 95
    for($i=0;$i -lt 3;$i++){ Add-Row $settings 'Percent' 33.33 }
    $sourceLabel=New-Label 'Local photos'; $nasLabel=New-Label 'NAS share'; $planLabel=New-Label 'Comparison plan'
    $sourceBox=New-Object Windows.Forms.TextBox; $sourceBox.Text=$config.DcimDirectory; $sourceBox.Dock='Fill'
    $nasBox=New-Object Windows.Forms.TextBox; $nasBox.Text=$config.NasShare; $nasBox.Dock='Fill'
    $planBox=New-Object Windows.Forms.TextBox; $planBox.Text=$config.PlanPath; $planBox.Dock='Fill'
    foreach($box in @($sourceBox,$nasBox,$planBox)){ $box.Margin=New-Object Windows.Forms.Padding(3,7,3,0) }
    $sourceBrowse=New-Button 'Browse...'; $planBrowse=New-Button 'Browse...'
    $settings.Controls.Add($sourceLabel,0,0); $settings.Controls.Add($sourceBox,1,0); $settings.Controls.Add($sourceBrowse,2,0)
    $settings.Controls.Add($nasLabel,0,1); $settings.Controls.Add($nasBox,1,1)
    $settings.Controls.Add($planLabel,0,2); $settings.Controls.Add($planBox,1,2); $settings.Controls.Add($planBrowse,2,2)
    $root.Controls.Add($settings,0,1)
    $planStatus=New-Label 'No comparison plan loaded.'; $root.Controls.Add($planStatus,0,2)

    $split=New-Object Windows.Forms.SplitContainer; $split.Dock='Fill'; $split.Size=New-Object Drawing.Size(940,410)
    $split.Panel1MinSize=245; $split.Panel2MinSize=280; $split.SplitterDistance=290; $split.SplitterWidth=10; $root.Controls.Add($split,0,3)
    $left=New-Object Windows.Forms.TableLayoutPanel; $left.Dock='Fill'; $left.ColumnCount=1; $left.RowCount=2
    Add-Column $left 'Percent' 100; Add-Row $left 'Absolute' 32; Add-Row $left 'Percent' 100; $split.Panel1.Controls.Add($left)
    $yearsTitle=New-Label 'Files by year'; $yearsTitle.Font=New-Object Drawing.Font($config.EnglishHeadingFont,13); $left.Controls.Add($yearsTitle,0,0)
    $yearList=New-Object Windows.Forms.ListView; $yearList.Dock='Fill'; $yearList.View='Details'; $yearList.FullRowSelect=$true; $yearList.GridLines=$true
    [void]$yearList.Columns.Add('Year',75); [void]$yearList.Columns.Add('Files',70); [void]$yearList.Columns.Add('Size (GiB)',100); $left.Controls.Add($yearList,0,1)
    $right=New-Object Windows.Forms.TableLayoutPanel; $right.Dock='Fill'; $right.ColumnCount=1; $right.RowCount=2
    Add-Column $right 'Percent' 100; Add-Row $right 'Absolute' 32; Add-Row $right 'Percent' 100; $split.Panel2.Controls.Add($right)
    $logTitle=New-Label 'Backup activity'; $logTitle.Font=New-Object Drawing.Font($config.EnglishHeadingFont,13); $right.Controls.Add($logTitle,0,0)
    $activity=New-Object Windows.Forms.TextBox; $activity.Dock='Fill'; $activity.Multiline=$true; $activity.ReadOnly=$true; $activity.WordWrap=$false; $activity.ScrollBars='Both'; $activity.BackColor=[Drawing.Color]::White; $activity.Font=New-Object Drawing.Font($config.EnglishLogFont,10); $right.Controls.Add($activity,0,1)

    $footer=New-Object Windows.Forms.TableLayoutPanel; $footer.Dock='Fill'; $footer.ColumnCount=5; $footer.RowCount=1
    Add-Column $footer 'Percent' 100; Add-Column $footer 'Absolute' 90; Add-Column $footer 'Absolute' 138; Add-Column $footer 'Absolute' 125; Add-Column $footer 'Absolute' 157
    $status=New-Label 'Ready'; $status.AutoEllipsis=$true; $footer.Controls.Add($status,0,0)
    $progress=New-Object Windows.Forms.ProgressBar; $progress.Dock='Fill'; $progress.Margin=New-Object Windows.Forms.Padding(3,15,8,15); $footer.Controls.Add($progress,1,0)
    $stopButton=New-Button 'Stop after file'; $stopButton.Enabled=$false; $footer.Controls.Add($stopButton,2,0)
    $compareButton=New-Button 'Compare NAS'; $footer.Controls.Add($compareButton,3,0)
    $copyButton=New-Button 'Copy unique files'; $copyButton.Enabled=$false; $copyButton.UseVisualStyleBackColor=$false; $copyButton.BackColor=[Drawing.Color]::FromArgb(33,102,181); $copyButton.ForeColor=[Drawing.Color]::White; $copyButton.FlatStyle='Flat'; $copyButton.FlatAppearance.BorderSize=0; $footer.Controls.Add($copyButton,4,0)
    $root.Controls.Add($footer,0,4)

    $script:worker=$null; $script:stdout=$null; $script:stderr=$null; $script:stopFile=$null; $script:mode=$null
    $script:plan=$null; $script:planText='No comparison plan loaded.'; $script:statusText='Ready'; $script:closeWhenDone=$false; $script:stopRequested=$false
    $script:rawLines=New-Object 'System.Collections.Generic.List[string]'
    $timer=New-Object Windows.Forms.Timer; $timer.Interval=250

    function Set-Status([string]$Text) { $script:statusText=$Text; $status.Text=T $Text }
    function Set-PlanStatus([string]$Text) { $script:planText=$Text; $planStatus.Text=T $Text }
    function Add-Activity([string]$Text) {
        $script:rawLines.Add($Text); $activity.AppendText((T $Text)+[Environment]::NewLine); $activity.SelectionStart=$activity.TextLength; $activity.ScrollToCaret()
    }
    function Set-Language([string]$Language) {
        $script:language=$Language; $enMenu.Checked=$Language -eq 'en'; $cnMenu.Checked=$Language -eq 'zh-CN'
        $family=if($Language -eq 'zh-CN'){$config.ChineseFont}else{$config.EnglishFont}
        $headingFamily=if($Language -eq 'zh-CN'){$config.ChineseFont}else{$config.EnglishHeadingFont}
        $form.Font=New-Object Drawing.Font($family,10); $menu.Font=$form.Font
        $title.Font=New-Object Drawing.Font($headingFamily,21,[Drawing.FontStyle]::Bold); $yearsTitle.Font=New-Object Drawing.Font($headingFamily,13,[Drawing.FontStyle]::Bold); $logTitle.Font=$yearsTitle.Font
        $activity.Font=New-Object Drawing.Font($(if($Language -eq 'zh-CN'){$config.ChineseFont}else{$config.EnglishLogFont}),10)
        $form.Text=T 'NAS photo backup'; $title.Text=T 'NAS photo backup'; $languageMenu.Text=T 'Language / 语言'
        $sourceLabel.Text=T 'Local photos'; $nasLabel.Text=T 'NAS share'; $planLabel.Text=T 'Comparison plan'
        $sourceBrowse.Text=T 'Browse...'; $planBrowse.Text=T 'Browse...'; $yearsTitle.Text=T 'Files by year'; $logTitle.Text=T 'Backup activity'
        $yearList.Columns[0].Text=T 'Year'; $yearList.Columns[1].Text=T 'Files'; $yearList.Columns[2].Text=T 'Size (GiB)'
        $compareButton.Text=T 'Compare NAS'; $copyButton.Text=T 'Copy unique files'; $stopButton.Text=T 'Stop after file'
        Set-Status $script:statusText; Set-PlanStatus $script:planText
        $activity.Clear(); foreach($line in $script:rawLines){ $activity.AppendText((T $line)+[Environment]::NewLine) }
        $activity.SelectionStart=$activity.TextLength; $activity.ScrollToCaret()
    }
    function Refresh-Plan {
        $script:plan=$null; $yearList.Items.Clear(); $copyButton.Enabled=$false
        if (-not [IO.File]::Exists($planBox.Text)) { Set-PlanStatus 'No comparison plan loaded.'; return }
        try {
            $loaded=ConvertFrom-Json ([IO.File]::ReadAllText($planBox.Text))
            if ($loaded.Version -ne 1 -or $loaded.Source -ne $sourceBox.Text.TrimEnd('\') -or $loaded.Nas -ne $nasBox.Text.TrimEnd('\') -or @($loaded.Files).Count -ne $loaded.New) {
                Set-PlanStatus 'The plan does not match the current paths.'; return
            }
            $script:plan=$loaded
            $groups=@($loaded.Files | Group-Object Year | Sort-Object Name)
            foreach($group in $groups){
                $row=New-Object Windows.Forms.ListViewItem([string]$group.Name)
                [void]$row.SubItems.Add([string]$group.Count)
                [void]$row.SubItems.Add(('{0:F2}' -f (($group.Group | Measure-Object Length -Sum).Sum/1GB)))
                [void]$yearList.Items.Add($row)
            }
            Set-PlanStatus "Plan loaded: $($loaded.New) files, $([Math]::Round($loaded.Bytes/1GB,2)) GiB, $($groups.Count) years"
            $copyButton.Enabled=($null -eq $script:worker -and $loaded.New -gt 0)
        } catch {
            Set-PlanStatus 'The plan does not match the current paths.'; Add-Activity $_.Exception.Message
        }
    }
    function Set-Running([bool]$Running) {
        foreach($c in @($sourceBox,$nasBox,$planBox,$sourceBrowse,$planBrowse,$compareButton)){ $c.Enabled=-not $Running }
        $copyButton.Enabled=(-not $Running -and $null -ne $script:plan -and $script:plan.New -gt 0)
        $stopButton.Enabled=$Running
        if($Running){$progress.Style='Marquee';$progress.MarqueeAnimationSpeed=30}else{$progress.Style='Blocks';$progress.Value=0}
    }
    function Quote-PS([string]$Text) { return "'"+$Text.Replace("'","''")+"'" }
    function Start-Worker([string]$Mode) {
        if($null -ne $script:worker){return}
        try {
            if(-not $sourceBox.Text.Trim() -or -not $nasBox.Text.Trim() -or -not $planBox.Text.Trim()){throw 'Enter source, NAS and plan paths.'}
            $source=[IO.Path]::GetFullPath($sourceBox.Text.Trim()); $nas=$nasBox.Text.Trim(); $planPath=[IO.Path]::GetFullPath($planBox.Text.Trim())
            if(-not [IO.Directory]::Exists((Split-Path -Parent $planPath))){throw 'The comparison plan directory does not exist.'}
            if($Mode -eq 'copy' -and $null -eq $script:plan){throw 'Run a comparison or load a matching plan first.'}
            $script:mode=$Mode; $script:stopRequested=$false
            $script:stopFile=Join-Path ([IO.Path]::GetTempPath()) ('iphone-nas-stop-'+[guid]::NewGuid().ToString('N')+'.txt')
            $commandName = if ($Mode -eq 'compare') { 'compare' } else { 'backup' }
            $arguments = "--source $(Quote-PS $source) --nas $(Quote-PS $nas) --stop-file $(Quote-PS $script:stopFile)"
            if ($Mode -eq 'compare') {
                $arguments += " --report-path $(Quote-PS $planPath)"
            } else {
                $arguments += " --preview-report $(Quote-PS $planPath)"
            }
            $invoke = "& $(Quote-PS $backupScript) $commandName $arguments"
            if ($ValidateOnly) { $invoke = "& $(Quote-PS $backupScript) backup --help`n        Write-Host 'GUI backup worker test'" }
            $command=@"
    `$ErrorActionPreference = 'Stop'
    `$ProgressPreference = 'SilentlyContinue'
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false)
    try {
        & { $invoke } 3>&1 6>&1 | ForEach-Object {
            if (`$_ -is [System.Management.Automation.WarningRecord]) { [Console]::WriteLine('WARNING: ' + `$_.Message) }
            else { [Console]::WriteLine([string]`$_) }
        }
        exit 0
    } catch [OperationCanceledException] {
        [Console]::WriteLine(`$_.Exception.Message)
        exit 2
    } catch {
        [Console]::Error.WriteLine(`$_.Exception.Message)
        exit 1
    }
"@
            $encoded=[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
            $info=New-Object Diagnostics.ProcessStartInfo; $info.FileName=Join-Path $PSHOME 'powershell.exe'
            $info.Arguments="-NoLogo -NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded"
            $info.WorkingDirectory=$PSScriptRoot; $info.UseShellExecute=$false; $info.CreateNoWindow=$true
            $info.RedirectStandardOutput=$true; $info.RedirectStandardError=$true; $info.StandardOutputEncoding=[Text.Encoding]::UTF8; $info.StandardErrorEncoding=[Text.Encoding]::UTF8
            $script:worker=New-Object Diagnostics.Process; $script:worker.StartInfo=$info; [void]$script:worker.Start()
            $script:stdout=$script:worker.StandardOutput.ReadLineAsync(); $script:stderr=$script:worker.StandardError.ReadLineAsync()
            if($Mode -eq 'compare'){Set-Status 'Comparing NAS files...'}else{Set-Status 'Copying unique files...'}
            Set-Running $true; $timer.Start()
        } catch {
            if($null -ne $script:worker){$script:worker.Dispose();$script:worker=$null}
            Set-Running $false; Set-Status 'Could not start operation'; Add-Activity $_.Exception.Message
        }
    }
    function Receive-Lines($Reader,[ref]$Task,[string]$Prefix) {
        for($i=0;$i -lt 100 -and $null -ne $Task.Value -and $Task.Value.IsCompleted;$i++){
            try{
                $line=$Task.Value.GetAwaiter().GetResult()
                if($null -eq $line){$Task.Value=$null;break}
                Add-Activity ($Prefix+$line)
                if(-not $script:stopRequested -and ($line -like 'Progress:*' -or $line -like 'NAS scan:*')){Set-Status $line}
                $Task.Value=$Reader.ReadLineAsync()
            }catch{Add-Activity $_.Exception.Message;$Task.Value=$null}
        }
    }
    function Request-Stop {
        if($null -eq $script:worker -or $script:stopRequested){return}
        [IO.File]::WriteAllText($script:stopFile,'stop');$script:stopRequested=$true;$stopButton.Enabled=$false
        Set-Status 'Stopping at the next file boundary...';Add-Activity 'Stop requested.'
    }
    $timer.Add_Tick({
        if($null -eq $script:worker){return}
        Receive-Lines $script:worker.StandardOutput ([ref]$script:stdout) ''
        Receive-Lines $script:worker.StandardError ([ref]$script:stderr) 'ERROR: '
        if($script:worker.HasExited -and $null -eq $script:stdout -and $null -eq $script:stderr){
            $timer.Stop();$exitCode=$script:worker.ExitCode;$script:worker.Dispose();$script:worker=$null
            if($script:stopFile -and [IO.File]::Exists($script:stopFile)){[IO.File]::Delete($script:stopFile)}
            Set-Running $false;Refresh-Plan
            if($exitCode -eq 2){Set-Status 'Stopped. Completed copies are verified.'}
            elseif($exitCode -ne 0){Set-Status "Operation failed (exit code $exitCode)."}
            elseif($script:mode -eq 'compare'){Set-Status 'Comparison complete';$progress.Value=100}
            else{Set-Status 'Backup complete';$progress.Value=100}
            Add-Activity $script:statusText
            if($script:closeWhenDone){$form.Close()}
        }
    })
    $sourceBrowse.Add_Click({$d=New-Object Windows.Forms.FolderBrowserDialog;$d.Description=T 'Choose the local DCIM source folder';if([IO.Directory]::Exists($sourceBox.Text)){$d.SelectedPath=$sourceBox.Text};if($d.ShowDialog($form) -eq 'OK'){$sourceBox.Text=$d.SelectedPath;Refresh-Plan};$d.Dispose()})
    $planBrowse.Add_Click({$d=New-Object Windows.Forms.OpenFileDialog;$d.Filter='Comparison plan (*.json)|*.json';$d.InitialDirectory=$PSScriptRoot;if($d.ShowDialog($form) -eq 'OK'){$planBox.Text=$d.FileName;Refresh-Plan};$d.Dispose()})
    foreach($box in @($sourceBox,$nasBox,$planBox)){$box.Add_TextChanged({$script:plan=$null;$copyButton.Enabled=$false;$yearList.Items.Clear();Set-PlanStatus 'Paths changed. Compare again or load a matching plan.'});$box.Add_Leave({if($null -eq $script:worker){Refresh-Plan}})}
    $compareButton.Add_Click({Start-Worker 'compare'});$copyButton.Add_Click({Start-Worker 'copy'});$stopButton.Add_Click({Request-Stop})
    $enMenu.Add_Click({Set-Language 'en'});$cnMenu.Add_Click({Set-Language 'zh-CN'})
    $form.Add_FormClosing({param($sender,$event);if($null -ne $script:worker){$event.Cancel=$true;$choice=[Windows.Forms.MessageBox]::Show($form,(T 'Stop after the current file and close when finished?'),(T 'A backup operation is running'),'YesNo','Question');if($choice -eq 'Yes'){$script:closeWhenDone=$true;Request-Stop}}})
    Set-Language $config.Language;Refresh-Plan
    if($ValidateOnly){
        Set-Language 'en'
        if ([string]::IsNullOrWhiteSpace($nasBox.Text)) { $nasBox.Text = '\\TEST-NAS\photo' }
        $form.PerformLayout();if($root.Top -lt $menu.Bottom){throw 'Menu overlaps backup GUI.'}
        if($null -ne $script:plan){Write-Output "NAS GUI initialized with $($script:plan.New) files in $($yearList.Items.Count) years."}else{Write-Output 'NAS GUI initialized.'}
        Start-Worker 'compare';$deadline=[DateTime]::UtcNow.AddSeconds(30)
        while($null -ne $script:worker -and [DateTime]::UtcNow -lt $deadline){[Windows.Forms.Application]::DoEvents();Start-Sleep -Milliseconds 100}
        if($null -ne $script:worker -or 'GUI backup worker test' -notin $activity.Lines -or $status.Text -ne 'Comparison complete'){throw "Worker validation failed: $($activity.Text)"}
        Set-Language 'zh-CN';if($compareButton.Text -ne '比对 NAS' -or -not $cnMenu.Checked){throw 'Chinese mode failed.'}
        Set-Language 'en';if($copyButton.Text -ne 'Copy unique files' -or -not $enMenu.Checked){throw 'English mode failed.'}
        Write-Output 'NAS GUI worker, plan display and language tests passed.';$timer.Dispose();$form.Dispose();return
    }
    [void]$form.ShowDialog();$timer.Dispose();$form.Dispose()
}

# ---------------------------------------------------------------------------
# Command-line subcommands and argument parsing
# ---------------------------------------------------------------------------

function New-CliOption {
    param(
        [string[]]$Names,
        [string]$Parameter,
        [string]$Kind,
        [string]$Description,
        [string]$Metavar = 'VALUE',
        [switch]$Hidden
    )
    [pscustomobject]@{
        Names = $Names
        Parameter = $Parameter
        Kind = $Kind
        Description = $Description
        Metavar = $Metavar
        Hidden = [bool]$Hidden
    }
}

function Get-CliCommands {
    $folderOptions = @(
        (New-CliOption @('--phone-name') PhoneName String 'Override the configured iPhone name.' NAME),
        (New-CliOption @('--folder', '-f') FolderNames Repeat 'Select a DCIM folder. Repeat for multiple folders.' NAME),
        (New-CliOption @('--folder-file') FolderFile String 'Read selected folder names from a text file, one per line.' PATH)
    )
    $importOptions = @(
        (New-CliOption @('--destination', '-d') Destination String 'Local destination for the imported photos and videos.' PATH),
        (New-CliOption @('--batch-size', '-b') BatchSize Integer 'Number of DCIM folders per batch, from 1 to 100.' N),
        (New-CliOption @('--stall-seconds') StallSeconds Integer 'Stop a stalled transfer after this many seconds.' N),
        (New-CliOption @('--log-progress') LogProgress Flag 'Print transfer progress as text.'),
        (New-CliOption @('--stop-file') StopFile String 'Stop at a batch boundary when this file appears.' PATH)
    ) + $folderOptions
    $nasOptions = @(
        (New-CliOption @('--source', '-s') Source String 'Local DCIM source directory.' PATH),
        (New-CliOption @('--nas', '-n') Nas String 'NAS share or destination directory.' PATH),
        (New-CliOption @('--preview-report', '--plan', '-p') PreviewReport String 'Reuse an existing comparison plan or preview report.' PATH),
        (New-CliOption @('--stop-file') StopFile String 'Stop at a safe file boundary when this file appears.' PATH)
    )
    $guiOptions = @((New-CliOption @('--validate-only') ValidateOnly Flag 'Initialize the GUI and run read-only validation.' -Hidden))
    return [ordered]@{
        'import' = @{ Summary = 'Import selected iPhone DCIM folders over USB.'; Options = $importOptions }
        'list-folders' = @{ Summary = 'List DCIM folders on the connected iPhone.'; Options = $folderOptions }
        'compare' = @{ Summary = 'Compare local media against the NAS without copying.'; Options = $nasOptions + @(
            (New-CliOption @('--report-path', '--report', '-r') ReportPath String 'Save a reusable JSON comparison plan.' PATH)
        ) }
        'backup' = @{ Summary = 'Copy unique media into NAS capture-year directories.'; Options = $nasOptions }
        'import-gui' = @{ Summary = 'Open the iPhone folder-selection and import GUI.'; Options = $guiOptions }
        'backup-gui' = @{ Summary = 'Open the NAS comparison and backup GUI.'; Options = $guiOptions }
    }
}

function Show-CliHelp($Commands, [string]$Command) {
    if ($Command) {
        Write-Output "Usage: iosphotosync.ps1 $Command [options]"
        Write-Output ''
        Write-Output $Commands[$Command].Summary
        Write-Output ''
        Write-Output 'Options:'
        Write-Output ('  {0,-32} {1}' -f '-h, --help', 'Show this help message.')
        foreach ($option in $Commands[$Command].Options) {
            if ($option.Hidden) { continue }
            $names = $option.Names -join ', '
            if ($option.Kind -ne 'Flag') { $names += ' <' + $option.Metavar + '>' }
            Write-Output ('  {0,-32} {1}' -f $names, $option.Description)
        }
        return
    }
    Write-Output 'Usage: iosphotosync.ps1 <command> [options]'
    Write-Output ''
    Write-Output 'iPhone USB import and deduplicated, year-based NAS backup.'
    Write-Output ''
    Write-Output 'Commands:'
    foreach ($name in $Commands.Keys) {
        Write-Output ('  {0,-18} {1}' -f $name, $Commands[$name].Summary)
    }
    Write-Output ''
    Write-Output 'Use -h or --help after a command to see its options.'
}

function Read-CliOptions {
    param([string[]]$Tokens, [object[]]$Options)
    $lookup = @{}
    foreach ($option in $Options) {
        foreach ($name in $option.Names) { $lookup[$name] = $option }
    }
    $values = @{}
    for ($i = 0; $i -lt $Tokens.Count; $i++) {
        $name = $Tokens[$i]
        $value = $null
        if ($name.StartsWith('--') -and $name.Contains('=')) {
            $split = $name.IndexOf('=')
            $value = $name.Substring($split + 1)
            $name = $name.Substring(0, $split)
        }
        if (-not $lookup.ContainsKey($name)) { throw "Unknown option: $name. Use --help for valid options." }
        $option = $lookup[$name]
        if ($option.Kind -eq 'Flag') {
            if ($null -ne $value) { throw "Option $name does not accept a value." }
            $values[$option.Parameter] = $true
            continue
        }
        if ($null -eq $value) {
            $i++
            if ($i -ge $Tokens.Count -or $lookup.ContainsKey($Tokens[$i]) -or $Tokens[$i].StartsWith('--')) {
                throw "Option $name requires a value."
            }
            $value = $Tokens[$i]
        }
        if ([string]::IsNullOrWhiteSpace([string]$value)) { throw "Option $name requires a nonempty value." }
        switch ($option.Kind) {
            'Integer' {
                $number = 0
                if (-not [int]::TryParse($value, [ref]$number)) { throw "Option $name requires an integer." }
                $values[$option.Parameter] = $number
            }
            'Repeat' {
                if (-not $values.ContainsKey($option.Parameter)) { $values[$option.Parameter] = @() }
                $values[$option.Parameter] += [string]$value
            }
            default { $values[$option.Parameter] = [string]$value }
        }
    }
    if ($values.ContainsKey('FolderFile')) {
        $folderFilePath = (Get-Item -LiteralPath $values.FolderFile).FullName
        $fromFile = @([IO.File]::ReadAllLines($folderFilePath) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if (-not $values.ContainsKey('FolderNames')) { $values.FolderNames = @() }
        $values.FolderNames += $fromFile
        $values.Remove('FolderFile')
    }
    return $values
}

function Invoke-Cli([string[]]$Arguments) {
    $commands = Get-CliCommands
    if ($Arguments.Count -eq 0 -or $Arguments[0] -in @('-h', '--help')) {
        Show-CliHelp $commands
        return
    }
    $command = $Arguments[0]
    if (-not $commands.Contains($command)) { throw "Unknown command: $command. Use --help for available commands." }
    $remaining = @($Arguments | Select-Object -Skip 1)
    if ($remaining -contains '-h' -or $remaining -contains '--help') {
        Show-CliHelp $commands $command
        return
    }
    $options = Read-CliOptions -Tokens $remaining -Options $commands[$command].Options
    switch ($command) {
        'import' { Invoke-IPhoneImport @options }
        'list-folders' { Invoke-IPhoneImport @options -ListFolders }
        'compare' { Invoke-NasBackup @options }
        'backup' { Invoke-NasBackup @options -Copy }
        'import-gui' { Show-ImportGui @options }
        'backup-gui' { Show-BackupGui @options }
    }
}

Invoke-Cli -Arguments ([string[]]$cliArguments)
