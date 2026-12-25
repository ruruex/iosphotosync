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

    foreach ($key in @('DcimDirectory', 'PlanPath', 'CompareResultPath', 'BackupResultPath')) {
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
        [string]$ResultPath,
        [string]$StopFile
    )

    $ErrorActionPreference = 'Stop'
    $config = Get-MigrationConfig
    if (-not $PSBoundParameters.ContainsKey('Source')) { $Source = $config.DcimDirectory }
    if (-not $PSBoundParameters.ContainsKey('Nas')) { $Nas = $config.NasShare }
    if (-not $Copy -and -not $PSBoundParameters.ContainsKey('ReportPath')) { $ReportPath = $config.PlanPath }
    if (-not $PSBoundParameters.ContainsKey('ResultPath')) {
        $ResultPath = if ($Copy) { $config.BackupResultPath } else { $config.CompareResultPath }
    }
    $ResultPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ResultPath)
    if (Test-Path -LiteralPath $ResultPath -PathType Container) { throw 'The result report path must be a file.' }
    if (-not $Copy -and $ReportPath) {
        $ReportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ReportPath)
        if (Test-Path -LiteralPath $ReportPath -PathType Container) { throw 'The comparison plan path must be a file.' }
        if ($ReportPath -eq $ResultPath) { throw 'The comparison plan and result report must use different paths.' }
    }
    if ($PreviewReport) {
        $previewPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PreviewReport)
        if ($previewPath -eq $ResultPath -and ($Copy -or [IO.Path]::GetExtension($previewPath) -eq '.json')) {
            throw 'The result report must not overwrite the input comparison plan.'
        }
    }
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

    function New-OutputTempPath([string]$Path) {
        $parent = Split-Path -Parent $Path
        [IO.Directory]::CreateDirectory($parent) | Out-Null
        $name = '.' + [IO.Path]::GetFileName($Path) + '.' + [guid]::NewGuid().ToString('N') + '.partial'
        return Join-Path $parent $name
    }

    function Write-NasResult([string]$Message) {
        $resultWriter.WriteLine($Message)
        Write-Host $Message
    }

    $resultTemp = New-OutputTempPath $ResultPath
    $resultWriter = [IO.StreamWriter]::new($resultTemp, $false, [Text.UTF8Encoding]::new($false))
    $resultWriter.AutoFlush = $true
    $completed = $false
    try {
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
            Write-NasResult "Using completed comparison: $($files.Count) unique-file candidates."
        } else {
            $files = @(Get-ChildItem -LiteralPath $sourceRoot -File -Recurse -Force | Where-Object { $_.Extension -in $extensions })
            if ($files.Count -eq 0) { throw "No photos or videos found in $sourceRoot." }
            $sizes = @{}
            foreach ($file in $files) { $sizes[$file.Length] = $true }
            $scanned = 0
            $hashed = 0
            $lastLog = [DateTime]::UtcNow
            Write-NasResult 'Scanning NAS for files of matching sizes...'
            Get-NasFiles $nasRoot | ForEach-Object {
                $scanned++
                if ($sizes.ContainsKey($_.Length)) {
                    $hash = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
                    $known[$hash] = $true
                    $hashed++
                }
                if (([DateTime]::UtcNow - $lastLog).TotalSeconds -ge 15) {
                    Write-NasResult "NAS scan: $scanned files checked, $hashed matching-size files hashed."
                    $lastLog = [DateTime]::UtcNow
                }
            }
            Write-NasResult "NAS scan complete. $scanned files checked, $hashed files hashed."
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
            if ($processed % 100 -eq 0) { Write-NasResult "Progress: $processed/$($files.Count) files checked." }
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
                    Write-NasResult "Copied $relative -> $target"
                } finally {
                    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
                }
            } else {
                Write-NasResult "Would copy $relative -> $target"
                $planFiles.Add([pscustomobject]@{ RelativePath = $relative; Hash = $hash; Length = $file.Length; Year = [int]$year; DateSource = $date.Basis; Target = $target })
            }
            $reserved[$target] = $true
            $known[$hash] = $true
            $new++
            $newBytes += $file.Length
            $yearCounts[$year] = 1 + [int]$yearCounts[$year]
            $dateSources[$date.Basis] = 1 + [int]$dateSources[$date.Basis]
        }

        Write-NasResult "Compared: $($files.Count) | Duplicates: $duplicates | New: $new"
        Write-NasResult "Unique data: $([Math]::Round($newBytes / 1GB, 2)) GiB; filename conflicts resolved: $renamed"
        foreach ($year in @($yearCounts.Keys | Sort-Object)) { Write-NasResult "Year $year : $($yearCounts[$year]) files" }
        foreach ($basis in @($dateSources.Keys | Sort-Object)) { Write-NasResult "Date source $basis : $($dateSources[$basis]) files" }
        if (-not $Copy) {
            if ($ReportPath) {
                $plan = [pscustomobject]@{ Version = 1; Source = $sourceRoot; Nas = $nasRoot; CreatedUtc = [DateTime]::UtcNow.ToString('o'); Compared = $files.Count; Duplicates = $duplicates; New = $new; Bytes = $newBytes; Files = @($planFiles.ToArray()) }
                $planTemp = New-OutputTempPath $ReportPath
                try {
                    $plan | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $planTemp -Encoding UTF8
                    Move-Item -LiteralPath $planTemp -Destination $ReportPath -Force
                } finally {
                    if ([IO.File]::Exists($planTemp)) { [IO.File]::Delete($planTemp) }
                }
                Write-NasResult "Comparison plan saved: $ReportPath"
            }
            Write-NasResult 'Preview only. Use the backup command to copy the unique files.'
        }
        $completed = $true
    } catch {
        $resultWriter.WriteLine('ERROR: ' + $_.Exception.Message)
        throw
    } finally {
        $resultWriter.Dispose()
        if ($completed) {
            Move-Item -LiteralPath $resultTemp -Destination $ResultPath -Force
            Write-Host "Result report saved: $ResultPath"
        } else {
            Write-Warning "Incomplete result log retained: $resultTemp"
        }
    }
}

# ---------------------------------------------------------------------------
# Combined Windows Forms interface
# ---------------------------------------------------------------------------

function Show-PhotoSyncGui {
    param(
        [ValidateSet('import', 'backup')][string]$InitialTab = 'import',
        [switch]$ValidateOnly
    )

    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()
    $config = Get-MigrationConfig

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
     $backupText = @{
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
    $backupPatterns = @(
        @{ Pattern='^Plan loaded: ([0-9]+) files, (.+) GiB, ([0-9]+) years$'; Replacement='已加载计划：$1 个文件，$2 GiB，共 $3 个年份' },
        @{ Pattern='^NAS scan: ([0-9]+) files checked, ([0-9]+) matching-size files hashed\.$'; Replacement='NAS 扫描：已检查 $1 个文件，已计算 $2 个匹配大小文件的哈希值。' },
        @{ Pattern='^NAS scan complete\. ([0-9]+) files checked, ([0-9]+) files hashed\.$'; Replacement='NAS 扫描完成。已检查 $1 个文件，已计算 $2 个文件的哈希值。' },
        @{ Pattern='^Progress: ([0-9]+)/([0-9]+) files checked\.$'; Replacement='进度：已检查 $1/$2 个文件。' },
        @{ Pattern='^Using completed comparison: ([0-9]+) unique-file candidates\.$'; Replacement='使用已完成的比对结果：$1 个不重复文件。' },
        @{ Pattern='^Would copy (.+)$'; Replacement='计划复制 $1' },
        @{ Pattern='^Copied (.+)$'; Replacement='已复制 $1' },
        @{ Pattern='^Compared: ([0-9]+) \| Duplicates: ([0-9]+) \| New: ([0-9]+)$'; Replacement='已比对：$1 | 重复：$2 | 新文件：$3' },
        @{ Pattern='^Year ([0-9]+) : ([0-9]+) files$'; Replacement='年份 $1：$2 个文件' },
        @{ Pattern='^Unique data: (.+) GiB; filename conflicts resolved: ([0-9]+)$'; Replacement='不重复数据：$1 GiB；已解决 $2 个文件名冲突' },
        @{ Pattern='^Comparison plan saved: (.+)$'; Replacement='比对计划已保存：$1' },
        @{ Pattern='^Result report saved: (.+)$'; Replacement='结果报告已保存：$1' },
        @{ Pattern='^WARNING: Incomplete result log retained: (.+)$'; Replacement='警告：未完成的结果日志已保留：$1' },
        @{ Pattern='^Operation failed \(exit code ([0-9]+)\)\.$'; Replacement='操作失败（退出代码 $1）。' },
        @{ Pattern='^ERROR: (.+)$'; Replacement='错误：$1' },
        @{ Pattern='^WARNING: (.+)$'; Replacement='警告：$1' }
    )
    foreach ($key in $backupText.Keys) { $chineseText[$key] = $backupText[$key] }
    $chineseText['iOS Photo Sync'] = 'iOS 照片同步'
    $chineseText['iPhone Import'] = 'iPhone 导入'
    $chineseText['NAS Backup'] = 'NAS 备份'
    $chineseText['Operation running'] = '任务正在运行'
    $chineseText['Stop at the next safe boundary and close when finished?'] = '是否在当前操作安全完成后停止并关闭窗口？'
    $chinesePatterns += $backupPatterns

    $state = @{
        Language = $config.Language
        Worker = $null
        OutputTask = $null
        ErrorTask = $null
        Mode = $null
        StopFile = $null
        SelectionFile = $null
        StopRequested = $false
        ImportStopped = $false
        CloseWhenDone = $false
    }

    function T([string]$Text) {
        if ($state.Language -eq 'en') { return $Text }
        if ($chineseText.ContainsKey($Text)) { return $chineseText[$Text] }
        foreach ($pattern in $chinesePatterns) {
            if ($Text -match $pattern.Pattern) { return $Text -replace $pattern.Pattern, $pattern.Replacement }
        }
        return $Text
    }

    function New-Table([int]$Columns, [int]$Rows) {
        $table = New-Object Windows.Forms.TableLayoutPanel
        $table.Dock = 'Fill'
        $table.ColumnCount = $Columns
        $table.RowCount = $Rows
        return $table
    }

    function Add-Row($Table, [string]$Style, [float]$Size) {
        [void]$Table.RowStyles.Add((New-Object Windows.Forms.RowStyle($Style, $Size)))
    }

    function Add-Column($Table, [string]$Style, [float]$Size) {
        [void]$Table.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle($Style, $Size)))
    }

    function New-Label([string]$Text) {
        $label = New-Object Windows.Forms.Label
        $label.Text = $Text
        $label.Dock = 'Fill'
        $label.TextAlign = 'MiddleLeft'
        return $label
    }

    function New-Button([string]$Text, [int]$Width = 100) {
        $button = New-Object Windows.Forms.Button
        $button.Text = $Text
        $button.Size = New-Object Drawing.Size($Width, 32)
        $button.Margin = New-Object Windows.Forms.Padding(3, 3, 3, 3)
        return $button
    }

    function New-TextBox([string]$Text) {
        $box = New-Object Windows.Forms.TextBox
        $box.Text = $Text
        $box.Dock = 'Fill'
        $box.Margin = New-Object Windows.Forms.Padding(3, 7, 6, 0)
        return $box
    }

    function New-ActivityBox {
        $box = New-Object Windows.Forms.TextBox
        $box.Dock = 'Fill'
        $box.Multiline = $true
        $box.ReadOnly = $true
        $box.WordWrap = $false
        $box.ScrollBars = 'Both'
        $box.BackColor = [Drawing.Color]::White
        $box.Margin = New-Object Windows.Forms.Padding(0)
        return $box
    }

    function New-ProgressBar {
        $bar = New-Object Windows.Forms.ProgressBar
        $bar.Dock = 'Fill'
        $bar.Margin = New-Object Windows.Forms.Padding(3, 14, 8, 14)
        return $bar
    }

    function Set-PrimaryButton($Button) {
        $Button.Dock = 'Fill'
        $Button.BackColor = [Drawing.Color]::FromArgb(33, 102, 181)
        $Button.ForeColor = [Drawing.Color]::White
        $Button.UseVisualStyleBackColor = $false
        $Button.FlatStyle = 'Flat'
        $Button.FlatAppearance.BorderSize = 0
    }

    function New-TabLayout($Page, [float]$HeaderHeight, [float]$SettingsHeight) {
        $layout = New-Table 1 4
        $layout.Padding = New-Object Windows.Forms.Padding(14, 10, 14, 10)
        Add-Column $layout 'Percent' 100
        Add-Row $layout 'Absolute' $HeaderHeight
        Add-Row $layout 'Absolute' $SettingsHeight
        Add-Row $layout 'Percent' 100
        Add-Row $layout 'Absolute' 46
        $Page.Controls.Add($layout)
        return $layout
    }

    function New-TabSplit($Layout, [int]$Width) {
        $split = New-Object Windows.Forms.SplitContainer
        $split.Dock = 'Fill'
        $split.Size = New-Object Drawing.Size(940, 420)
        $split.Panel1MinSize = 245
        $split.Panel2MinSize = 280
        $split.SplitterDistance = $Width
        $split.SplitterWidth = 10
        $Layout.Controls.Add($split, 0, 2)
        return $split
    }

    function Add-ActivityPane($Panel, $Ui, [string]$Title) {
        $layout = New-Table 1 2
        Add-Column $layout 'Percent' 100
        Add-Row $layout 'Absolute' 32
        Add-Row $layout 'Percent' 100
        $Ui.LogTitle = New-Label $Title
        $Ui.Activity = New-ActivityBox
        $Ui.RawLines = New-Object 'System.Collections.Generic.List[string]'
        $layout.Controls.Add($Ui.LogTitle, 0, 0)
        $layout.Controls.Add($Ui.Activity, 0, 1)
        $Panel.Controls.Add($layout)
    }

    function New-ImportPane($Page) {
        $ui = @{ StatusText = 'Ready'; ConnectionText = 'Connect and unlock your iPhone.' }
        $layout = New-TabLayout $Page 32 46
        $ui.Connection = New-Label $ui.ConnectionText
        $layout.Controls.Add($ui.Connection, 0, 0)

        $settings = New-Table 5 1
        Add-Column $settings 'Absolute' 90
        Add-Column $settings 'Percent' 100
        Add-Column $settings 'Absolute' 95
        Add-Column $settings 'Absolute' 112
        Add-Column $settings 'Absolute' 66
        Add-Row $settings 'Percent' 100
        $ui.DestinationLabel = New-Label 'Save to'
        $ui.Destination = New-TextBox $config.DcimDirectory
        $ui.Browse = New-Button 'Browse...' 84
        $ui.BatchLabel = New-Label 'Batch size'
        $ui.BatchSize = New-Object Windows.Forms.NumericUpDown
        $ui.BatchSize.Minimum = 1
        $ui.BatchSize.Maximum = 100
        $ui.BatchSize.Value = $config.BatchSize
        $ui.BatchSize.Dock = 'Fill'
        $ui.BatchSize.Margin = New-Object Windows.Forms.Padding(3, 7, 0, 0)
        $settings.Controls.Add($ui.DestinationLabel, 0, 0)
        $settings.Controls.Add($ui.Destination, 1, 0)
        $settings.Controls.Add($ui.Browse, 2, 0)
        $settings.Controls.Add($ui.BatchLabel, 3, 0)
        $settings.Controls.Add($ui.BatchSize, 4, 0)
        $layout.Controls.Add($settings, 0, 1)

        $split = New-TabSplit $layout 335
        $left = New-Table 1 4
        Add-Column $left 'Percent' 100
        Add-Row $left 'Absolute' 32
        Add-Row $left 'Absolute' 38
        Add-Row $left 'Percent' 100
        Add-Row $left 'Absolute' 30
        $ui.FoldersTitle = New-Label 'DCIM folders'
        $left.Controls.Add($ui.FoldersTitle, 0, 0)
        $actions = New-Object Windows.Forms.FlowLayoutPanel
        $actions.Dock = 'Fill'
        $actions.WrapContents = $false
        $actions.Margin = New-Object Windows.Forms.Padding(0)
        $ui.SelectAll = New-Button 'Select all' 91
        $ui.Clear = New-Button 'Clear' 75
        $ui.Refresh = New-Button 'Refresh' 88
        $actions.Controls.AddRange(@($ui.SelectAll, $ui.Clear, $ui.Refresh))
        $left.Controls.Add($actions, 0, 1)
        $ui.Folders = New-Object Windows.Forms.CheckedListBox
        $ui.Folders.Dock = 'Fill'
        $ui.Folders.CheckOnClick = $true
        $ui.Folders.IntegralHeight = $false
        $ui.Folders.Margin = New-Object Windows.Forms.Padding(0)
        $left.Controls.Add($ui.Folders, 0, 2)
        $ui.Selection = New-Label '0 of 0 folders selected'
        $left.Controls.Add($ui.Selection, 0, 3)
        $split.Panel1.Controls.Add($left)
        Add-ActivityPane $split.Panel2 $ui 'Import activity'

        $footer = New-Table 4 1
        Add-Column $footer 'Percent' 100
        Add-Column $footer 'Absolute' 100
        Add-Column $footer 'Absolute' 160
        Add-Column $footer 'Absolute' 130
        $ui.Status = New-Label 'Ready'
        $ui.Status.AutoEllipsis = $true
        $ui.Progress = New-ProgressBar
        $ui.Stop = New-Button 'Stop after batch'
        $ui.Stop.Dock = 'Fill'
        $ui.Start = New-Button 'Start import'
        Set-PrimaryButton $ui.Start
        $footer.Controls.Add($ui.Status, 0, 0)
        $footer.Controls.Add($ui.Progress, 1, 0)
        $footer.Controls.Add($ui.Stop, 2, 0)
        $footer.Controls.Add($ui.Start, 3, 0)
        $layout.Controls.Add($footer, 0, 3)
        return $ui
    }

    function New-BackupPane($Page) {
        $ui = @{ StatusText = 'Ready'; PlanText = 'No comparison plan loaded.'; Plan = $null }
        $layout = New-TabLayout $Page 32 115
        $ui.PlanStatus = New-Label $ui.PlanText
        $layout.Controls.Add($ui.PlanStatus, 0, 0)

        $settings = New-Table 3 3
        Add-Column $settings 'Absolute' 145
        Add-Column $settings 'Percent' 100
        Add-Column $settings 'Absolute' 95
        for ($i = 0; $i -lt 3; $i++) { Add-Row $settings 'Percent' 33.33 }
        $ui.SourceLabel = New-Label 'Local photos'
        $ui.NasLabel = New-Label 'NAS share'
        $ui.PlanLabel = New-Label 'Comparison plan'
        $ui.Source = New-TextBox $config.DcimDirectory
        $ui.Nas = New-TextBox $config.NasShare
        $ui.PlanPath = New-TextBox $config.PlanPath
        $ui.SourceBrowse = New-Button 'Browse...'
        $ui.PlanBrowse = New-Button 'Browse...'
        $ui.SourceBrowse.Dock = 'Fill'
        $ui.PlanBrowse.Dock = 'Fill'
        $settings.Controls.Add($ui.SourceLabel, 0, 0)
        $settings.Controls.Add($ui.Source, 1, 0)
        $settings.Controls.Add($ui.SourceBrowse, 2, 0)
        $settings.Controls.Add($ui.NasLabel, 0, 1)
        $settings.Controls.Add($ui.Nas, 1, 1)
        $settings.Controls.Add($ui.PlanLabel, 0, 2)
        $settings.Controls.Add($ui.PlanPath, 1, 2)
        $settings.Controls.Add($ui.PlanBrowse, 2, 2)
        $layout.Controls.Add($settings, 0, 1)

        $split = New-TabSplit $layout 290
        $left = New-Table 1 2
        Add-Column $left 'Percent' 100
        Add-Row $left 'Absolute' 32
        Add-Row $left 'Percent' 100
        $ui.YearsTitle = New-Label 'Files by year'
        $ui.Years = New-Object Windows.Forms.ListView
        $ui.Years.Dock = 'Fill'
        $ui.Years.View = 'Details'
        $ui.Years.FullRowSelect = $true
        $ui.Years.GridLines = $true
        [void]$ui.Years.Columns.Add('Year', 75)
        [void]$ui.Years.Columns.Add('Files', 70)
        [void]$ui.Years.Columns.Add('Size (GiB)', 100)
        $left.Controls.Add($ui.YearsTitle, 0, 0)
        $left.Controls.Add($ui.Years, 0, 1)
        $split.Panel1.Controls.Add($left)
        Add-ActivityPane $split.Panel2 $ui 'Backup activity'

        $footer = New-Table 5 1
        Add-Column $footer 'Percent' 100
        Add-Column $footer 'Absolute' 90
        Add-Column $footer 'Absolute' 138
        Add-Column $footer 'Absolute' 125
        Add-Column $footer 'Absolute' 157
        $ui.Status = New-Label 'Ready'
        $ui.Status.AutoEllipsis = $true
        $ui.Progress = New-ProgressBar
        $ui.Stop = New-Button 'Stop after file'
        $ui.Compare = New-Button 'Compare NAS'
        $ui.Copy = New-Button 'Copy unique files'
        $ui.Stop.Dock = 'Fill'
        $ui.Compare.Dock = 'Fill'
        Set-PrimaryButton $ui.Copy
        $footer.Controls.Add($ui.Status, 0, 0)
        $footer.Controls.Add($ui.Progress, 1, 0)
        $footer.Controls.Add($ui.Stop, 2, 0)
        $footer.Controls.Add($ui.Compare, 3, 0)
        $footer.Controls.Add($ui.Copy, 4, 0)
        $layout.Controls.Add($footer, 0, 3)
        return $ui
    }

    $form = New-Object Windows.Forms.Form
    $form.Text = 'iOS Photo Sync'
    $form.StartPosition = 'CenterScreen'
    $form.ClientSize = New-Object Drawing.Size(1020, 700)
    $form.MinimumSize = New-Object Drawing.Size(840, 580)
    $form.Font = New-Object Drawing.Font($config.EnglishFont, 10)
    $form.BackColor = [Drawing.Color]::FromArgb(244, 247, 250)
    $form.AutoScaleMode = 'Dpi'

    $menu = New-Object Windows.Forms.MenuStrip
    $languageMenu = New-Object Windows.Forms.ToolStripMenuItem('Language / 语言')
    $englishItem = New-Object Windows.Forms.ToolStripMenuItem('English')
    $chineseItem = New-Object Windows.Forms.ToolStripMenuItem('简体中文')
    [void]$languageMenu.DropDownItems.Add($englishItem)
    [void]$languageMenu.DropDownItems.Add($chineseItem)
    [void]$menu.Items.Add($languageMenu)
    $form.MainMenuStrip = $menu
    $form.Controls.Add($menu)

    $tabs = New-Object Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $importPage = New-Object Windows.Forms.TabPage('iPhone Import')
    $backupPage = New-Object Windows.Forms.TabPage('NAS Backup')
    foreach ($page in @($importPage, $backupPage)) { $page.BackColor = $form.BackColor }
    [void]$tabs.TabPages.Add($importPage)
    [void]$tabs.TabPages.Add($backupPage)
    $form.Controls.Add($tabs)
    $tabs.BringToFront()
    $import = New-ImportPane $importPage
    $backup = New-BackupPane $backupPage
    $tabs.SelectedIndex = if ($InitialTab -eq 'backup') { 1 } else { 0 }

    $timer = New-Object Windows.Forms.Timer
    $timer.Interval = 250

    function Set-Status($Ui, [string]$Text) {
        $Ui.StatusText = $Text
        $Ui.Status.Text = T $Text
    }

    function Set-Connection([string]$Text) {
        $import.ConnectionText = $Text
        $import.Connection.Text = T $Text
    }

    function Set-PlanStatus([string]$Text) {
        $backup.PlanText = $Text
        $backup.PlanStatus.Text = T $Text
    }

    function Add-Activity($Ui, [string]$Text) {
        $Ui.RawLines.Add($Text)
        $Ui.Activity.AppendText((T $Text) + [Environment]::NewLine)
        $Ui.Activity.SelectionStart = $Ui.Activity.TextLength
        $Ui.Activity.ScrollToCaret()
    }

    function Get-ActivePane {
        if ($state.Mode -eq 'import') { return $import }
        return $backup
    }

    function Update-Controls([int]$SelectionCount = -1) {
        if ($SelectionCount -lt 0) { $SelectionCount = $import.Folders.CheckedItems.Count }
        $import.Selection.Text = T "$SelectionCount of $($import.Folders.Items.Count) folders selected"
        $running = $null -ne $state.Worker
        foreach ($control in @($import.Destination, $import.Browse, $import.BatchSize, $import.Folders, $import.SelectAll, $import.Clear, $import.Refresh,
                $backup.Source, $backup.Nas, $backup.PlanPath, $backup.SourceBrowse, $backup.PlanBrowse, $backup.Compare)) {
            $control.Enabled = -not $running
        }
        $import.Start.Enabled = -not $running -and $SelectionCount -gt 0
        $backup.Copy.Enabled = -not $running -and $null -ne $backup.Plan -and $backup.Plan.New -gt 0
        $import.Stop.Enabled = $running -and $state.Mode -eq 'import' -and -not $state.StopRequested
        $backup.Stop.Enabled = $running -and $state.Mode -ne 'import' -and -not $state.StopRequested
    }

    function Set-Language([string]$Language) {
        $state.Language = $Language
        $englishItem.Checked = $Language -eq 'en'
        $chineseItem.Checked = $Language -eq 'zh-CN'
        $form.Text = T 'iOS Photo Sync'
        $languageMenu.Text = T 'Language / 语言'
        $importPage.Text = T 'iPhone Import'
        $backupPage.Text = T 'NAS Backup'
        $fontFamily = if ($Language -eq 'zh-CN') { $config.ChineseFont } else { $config.EnglishFont }
        $headingFamily = if ($Language -eq 'zh-CN') { $config.ChineseFont } else { $config.EnglishHeadingFont }
        $logFamily = if ($Language -eq 'zh-CN') { $config.ChineseFont } else { $config.EnglishLogFont }
        $form.Font = New-Object Drawing.Font($fontFamily, 10)
        $menu.Font = $form.Font
        $headingFont = New-Object Drawing.Font($headingFamily, 13, [Drawing.FontStyle]::Bold)
        $import.FoldersTitle.Font = $headingFont
        $backup.YearsTitle.Font = $headingFont
        $import.LogTitle.Font = $headingFont
        $backup.LogTitle.Font = $headingFont
        $import.Activity.Font = New-Object Drawing.Font($logFamily, 10)
        $backup.Activity.Font = $import.Activity.Font

        $import.DestinationLabel.Text = T 'Save to'
        $import.Browse.Text = T 'Browse...'
        $import.BatchLabel.Text = T 'Batch size'
        $import.FoldersTitle.Text = T 'DCIM folders'
        $import.SelectAll.Text = T 'Select all'
        $import.Clear.Text = T 'Clear'
        $import.Refresh.Text = T 'Refresh'
        $import.LogTitle.Text = T 'Import activity'
        $import.Stop.Text = T 'Stop after batch'
        $import.Start.Text = T 'Start import'
        $backup.SourceLabel.Text = T 'Local photos'
        $backup.NasLabel.Text = T 'NAS share'
        $backup.PlanLabel.Text = T 'Comparison plan'
        $backup.SourceBrowse.Text = T 'Browse...'
        $backup.PlanBrowse.Text = T 'Browse...'
        $backup.YearsTitle.Text = T 'Files by year'
        $backup.Years.Columns[0].Text = T 'Year'
        $backup.Years.Columns[1].Text = T 'Files'
        $backup.Years.Columns[2].Text = T 'Size (GiB)'
        $backup.LogTitle.Text = T 'Backup activity'
        $backup.Stop.Text = T 'Stop after file'
        $backup.Compare.Text = T 'Compare NAS'
        $backup.Copy.Text = T 'Copy unique files'

        Set-Connection $import.ConnectionText
        Set-PlanStatus $backup.PlanText
        foreach ($ui in @($import, $backup)) {
            Set-Status $ui $ui.StatusText
            $ui.Activity.Clear()
            foreach ($line in $ui.RawLines) { $ui.Activity.AppendText((T $line) + [Environment]::NewLine) }
            $ui.Activity.SelectionStart = $ui.Activity.TextLength
            $ui.Activity.ScrollToCaret()
        }
        Update-Controls
    }

    function Refresh-Folders {
        if ($null -ne $state.Worker) { return }
        $previous = @($import.Folders.CheckedItems | ForEach-Object { [string]$_ })
        $selectAll = $import.Folders.Items.Count -eq 0 -or $previous.Count -eq $import.Folders.Items.Count
        Set-Connection 'Reading DCIM folders...'
        $form.Cursor = [Windows.Forms.Cursors]::WaitCursor
        try {
            $names = @(Invoke-IPhoneImport -ListFolders)
            $import.Folders.BeginUpdate()
            try {
                $import.Folders.Items.Clear()
                foreach ($name in $names) { [void]$import.Folders.Items.Add([string]$name, ($selectAll -or $name -in $previous)) }
            } finally {
                $import.Folders.EndUpdate()
            }
            Set-Connection "$($config.PhoneName) connected - $($names.Count) DCIM folders"
            Set-Status $import 'Ready to import'
        } catch {
            $import.Folders.Items.Clear()
            Set-Connection 'iPhone unavailable - unlock it and click Refresh.'
            Set-Status $import 'Could not read DCIM folders'
            Add-Activity $import $_.Exception.Message
        } finally {
            $form.Cursor = [Windows.Forms.Cursors]::Default
            Update-Controls
        }
    }

    function Refresh-Plan {
        $backup.Plan = $null
        $backup.Years.Items.Clear()
        if (-not [IO.File]::Exists($backup.PlanPath.Text)) {
            Set-PlanStatus 'No comparison plan loaded.'
            Update-Controls
            return
        }
        try {
            $loaded = ConvertFrom-Json ([IO.File]::ReadAllText($backup.PlanPath.Text))
            if ($loaded.Version -ne 1 -or $loaded.Source -ne $backup.Source.Text.TrimEnd('\') -or
                $loaded.Nas -ne $backup.Nas.Text.TrimEnd('\') -or @($loaded.Files).Count -ne $loaded.New) {
                Set-PlanStatus 'The plan does not match the current paths.'
                Update-Controls
                return
            }
            $backup.Plan = $loaded
            $groups = @($loaded.Files | Group-Object Year | Sort-Object Name)
            foreach ($group in $groups) {
                $row = New-Object Windows.Forms.ListViewItem([string]$group.Name)
                [void]$row.SubItems.Add([string]$group.Count)
                [void]$row.SubItems.Add(('{0:F2}' -f (($group.Group | Measure-Object Length -Sum).Sum / 1GB)))
                [void]$backup.Years.Items.Add($row)
            }
            Set-PlanStatus "Plan loaded: $($loaded.New) files, $([Math]::Round($loaded.Bytes / 1GB, 2)) GiB, $($groups.Count) years"
        } catch {
            Set-PlanStatus 'The plan does not match the current paths.'
            Add-Activity $backup $_.Exception.Message
        }
        Update-Controls
    }

    function Quote-PS([string]$Text) { return "'" + $Text.Replace("'", "''") + "'" }

    function Remove-WorkerFiles {
        foreach ($path in @($state.SelectionFile, $state.StopFile)) {
            if ($path -and [IO.File]::Exists($path)) { [IO.File]::Delete($path) }
        }
        $state.SelectionFile = $null
        $state.StopFile = $null
    }

    function Start-Operation([string]$Mode) {
        if ($null -ne $state.Worker) { return }
        $state.Mode = $Mode
        $state.StopRequested = $false
        $state.ImportStopped = $false
        $ui = Get-ActivePane
        try {
            $id = [guid]::NewGuid().ToString('N')
            $state.StopFile = Join-Path ([IO.Path]::GetTempPath()) "iosphotosync-stop-$id.txt"
            if ($Mode -eq 'import') {
                $names = @($import.Folders.CheckedItems | ForEach-Object { [string]$_ })
                if ($names.Count -eq 0) { return }
                $destinationText = $import.Destination.Text.Trim()
                if (-not $destinationText -or -not [IO.Path]::IsPathRooted($destinationText)) { throw 'Enter an absolute destination path.' }
                $destination = [IO.Path]::GetFullPath($destinationText)
                $state.SelectionFile = Join-Path ([IO.Path]::GetTempPath()) "iosphotosync-selection-$id.txt"
                [IO.File]::WriteAllLines($state.SelectionFile, [string[]]$names, [Text.UTF8Encoding]::new($false))
                $arguments = "--folder-file $(Quote-PS $state.SelectionFile)"
                $commandName = 'import'
                $testLog = ''
                if ($ValidateOnly) {
                    $commandName = 'list-folders'
                    $testLog = "`n        Write-Host 'GUI progress log test'`n        Write-Warning 'GUI warning log test'"
                } else {
                    $arguments += " --destination $(Quote-PS $destination) --batch-size $([int]$import.BatchSize.Value) --log-progress --stop-file $(Quote-PS $state.StopFile)"
                }
                $invoke = "& $(Quote-PS $script:EntryScript) $commandName $arguments$testLog"
                Add-Activity $import "Starting import of $($names.Count) selected folders to $destination"
                Set-Status $import 'Import running...'
            } else {
                if (-not $backup.Source.Text.Trim() -or -not $backup.Nas.Text.Trim() -or -not $backup.PlanPath.Text.Trim()) { throw 'Enter source, NAS and plan paths.' }
                $source = [IO.Path]::GetFullPath($backup.Source.Text.Trim())
                $nas = $backup.Nas.Text.Trim()
                $plan = [IO.Path]::GetFullPath($backup.PlanPath.Text.Trim())
                if ($Mode -eq 'backup' -and $null -eq $backup.Plan) { throw 'Run a comparison or load a matching plan first.' }
                $arguments = "--source $(Quote-PS $source) --nas $(Quote-PS $nas) --stop-file $(Quote-PS $state.StopFile)"
                if ($Mode -eq 'compare') { $arguments += " --report-path $(Quote-PS $plan)" } else { $arguments += " --preview-report $(Quote-PS $plan)" }
                $invoke = "& $(Quote-PS $script:EntryScript) $Mode $arguments"
                if ($ValidateOnly) { $invoke = "& $(Quote-PS $script:EntryScript) backup --help`n        Write-Host 'GUI backup worker test'" }
                if ($Mode -eq 'compare') { Set-Status $backup 'Comparing NAS files...' } else { Set-Status $backup 'Copying unique files...' }
            }

            $command = @"
`$ErrorActionPreference = 'Stop'
`$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false)
try {
    & { $invoke } 3>&1 6>&1 | ForEach-Object {
        if (`$_ -is [System.Management.Automation.WarningRecord]) {
            [Console]::WriteLine('WARNING: ' + `$_.Message)
        } else {
            [Console]::WriteLine([string]`$_)
        }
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
            $state.Worker = New-Object Diagnostics.Process
            $state.Worker.StartInfo = $info
            [void]$state.Worker.Start()
            $state.OutputTask = $state.Worker.StandardOutput.ReadLineAsync()
            $state.ErrorTask = $state.Worker.StandardError.ReadLineAsync()
            $ui.Progress.Style = 'Marquee'
            $ui.Progress.MarqueeAnimationSpeed = 30
            Update-Controls
            $timer.Start()
        } catch {
            if ($null -ne $state.Worker) { $state.Worker.Dispose(); $state.Worker = $null }
            Remove-WorkerFiles
            Set-Status $ui 'Could not start operation'
            Add-Activity $ui $_.Exception.Message
            Update-Controls
        }
    }

    function Receive-Lines($Reader, [string]$TaskKey, [string]$Prefix) {
        $ui = Get-ActivePane
        for ($i = 0; $i -lt 100 -and $null -ne $state[$TaskKey] -and $state[$TaskKey].IsCompleted; $i++) {
            try {
                $line = $state[$TaskKey].GetAwaiter().GetResult()
                if ($null -eq $line) { $state[$TaskKey] = $null; break }
                Add-Activity $ui ($Prefix + $line)
                if ($line -like 'Import stopped after*') { $state.ImportStopped = $true }
                if (-not $state.StopRequested -and ($line -like 'Batch */*' -or $line -like '*Transfer progress:*' -or $line -like 'Progress:*' -or $line -like 'NAS scan:*')) {
                    Set-Status $ui ($line.Trim())
                }
                $state[$TaskKey] = $Reader.ReadLineAsync()
            } catch {
                Add-Activity $ui ('Could not read process output: ' + $_.Exception.Message)
                $state[$TaskKey] = $null
            }
        }
    }

    function Request-Stop {
        if ($null -eq $state.Worker -or $state.StopRequested) { return }
        $ui = Get-ActivePane
        try {
            [IO.File]::WriteAllText($state.StopFile, 'stop')
            $state.StopRequested = $true
            if ($state.Mode -eq 'import') {
                Set-Status $ui 'Stopping after the current batch...'
                Add-Activity $ui 'Stop requested. The current batch will finish first.'
            } else {
                Set-Status $ui 'Stopping at the next file boundary...'
                Add-Activity $ui 'Stop requested.'
            }
            Update-Controls
        } catch {
            Add-Activity $ui ('Could not request stop: ' + $_.Exception.Message)
        }
    }

    $timer = New-Object Windows.Forms.Timer
    $timer.Interval = 250
    $timer.Add_Tick({
        if ($null -eq $state.Worker) { return }
        Receive-Lines $state.Worker.StandardOutput 'OutputTask' ''
        Receive-Lines $state.Worker.StandardError 'ErrorTask' 'ERROR: '
        if ($state.Worker.HasExited -and $null -eq $state.OutputTask -and $null -eq $state.ErrorTask) {
            $timer.Stop()
            $ui = Get-ActivePane
            $exitCode = $state.Worker.ExitCode
            $state.Worker.Dispose()
            $state.Worker = $null
            Remove-WorkerFiles
            $ui.Progress.Style = 'Blocks'
            $ui.Progress.Value = 0
            if ($state.Mode -eq 'compare') { Refresh-Plan }
            if ($exitCode -eq 2) {
                Set-Status $ui 'Stopped. Completed copies are verified.'
            } elseif ($exitCode -ne 0) {
                Set-Status $ui "Operation failed (exit code $exitCode)."
            } elseif ($state.Mode -eq 'import' -and $state.ImportStopped) {
                Set-Status $ui 'Import stopped. Completed batches are saved.'
            } elseif ($state.Mode -eq 'import') {
                Set-Status $ui 'Import complete'
                $ui.Progress.Value = 100
            } elseif ($state.Mode -eq 'compare') {
                Set-Status $ui 'Comparison complete'
                $ui.Progress.Value = 100
            } else {
                Set-Status $ui 'Backup complete'
                $ui.Progress.Value = 100
            }
            Add-Activity $ui $ui.StatusText
            Update-Controls
            if ($state.CloseWhenDone) { $form.Close() }
        }
    })

    $import.Folders.Add_ItemCheck({
        param($sender, $event)
        $count = $import.Folders.CheckedItems.Count
        if ($event.CurrentValue -ne $event.NewValue) {
            if ($event.NewValue -eq [Windows.Forms.CheckState]::Checked) { $count++ } else { $count-- }
        }
        Update-Controls $count
    })
    $import.SelectAll.Add_Click({
        for ($i = 0; $i -lt $import.Folders.Items.Count; $i++) { $import.Folders.SetItemChecked($i, $true) }
        Update-Controls
    })
    $import.Clear.Add_Click({
        for ($i = 0; $i -lt $import.Folders.Items.Count; $i++) { $import.Folders.SetItemChecked($i, $false) }
        Update-Controls
    })
    $import.Refresh.Add_Click({ Refresh-Folders })
    $import.Start.Add_Click({ Start-Operation 'import' })
    $import.Stop.Add_Click({ Request-Stop })
    $import.Browse.Add_Click({
        $dialog = New-Object Windows.Forms.FolderBrowserDialog
        $dialog.Description = T 'Choose the local DCIM import folder'
        if ([IO.Directory]::Exists($import.Destination.Text)) { $dialog.SelectedPath = $import.Destination.Text }
        if ($dialog.ShowDialog($form) -eq [Windows.Forms.DialogResult]::OK) { $import.Destination.Text = $dialog.SelectedPath }
        $dialog.Dispose()
    })
    $backup.SourceBrowse.Add_Click({
        $dialog = New-Object Windows.Forms.FolderBrowserDialog
        $dialog.Description = T 'Choose the local DCIM source folder'
        if ([IO.Directory]::Exists($backup.Source.Text)) { $dialog.SelectedPath = $backup.Source.Text }
        if ($dialog.ShowDialog($form) -eq [Windows.Forms.DialogResult]::OK) { $backup.Source.Text = $dialog.SelectedPath; Refresh-Plan }
        $dialog.Dispose()
    })
    $backup.PlanBrowse.Add_Click({
        $dialog = New-Object Windows.Forms.OpenFileDialog
        $dialog.Filter = 'Comparison plan (*.json)|*.json'
        $planDirectory = Split-Path -Parent $config.PlanPath
        if ([IO.Directory]::Exists($planDirectory)) { $dialog.InitialDirectory = $planDirectory }
        if ($dialog.ShowDialog($form) -eq [Windows.Forms.DialogResult]::OK) { $backup.PlanPath.Text = $dialog.FileName; Refresh-Plan }
        $dialog.Dispose()
    })
    foreach ($box in @($backup.Source, $backup.Nas, $backup.PlanPath)) {
        $box.Add_TextChanged({
            $backup.Plan = $null
            $backup.Years.Items.Clear()
            Set-PlanStatus 'Paths changed. Compare again or load a matching plan.'
            Update-Controls
        })
        $box.Add_Leave({ if ($null -eq $state.Worker) { Refresh-Plan } })
    }
    $backup.Compare.Add_Click({ Start-Operation 'compare' })
    $backup.Copy.Add_Click({ Start-Operation 'backup' })
    $backup.Stop.Add_Click({ Request-Stop })
    $englishItem.Add_Click({ Set-Language 'en' })
    $chineseItem.Add_Click({ Set-Language 'zh-CN' })
    $form.Add_FormClosing({
        param($sender, $event)
        if ($null -ne $state.Worker) {
            $event.Cancel = $true
            $choice = [Windows.Forms.MessageBox]::Show($form, (T 'Stop at the next safe boundary and close when finished?'), (T 'Operation running'), 'YesNo', 'Question')
            if ($choice -eq [Windows.Forms.DialogResult]::Yes) { $state.CloseWhenDone = $true; Request-Stop }
        }
    })

    Set-Language $config.Language
    Refresh-Plan
    if ($ValidateOnly) {
        Set-Language 'en'
        Refresh-Folders
        $form.PerformLayout()
        $expectedTab = if ($InitialTab -eq 'backup') { 1 } else { 0 }
        if ($tabs.TabPages.Count -ne 2 -or $tabs.Top -lt $menu.Bottom -or $tabs.SelectedIndex -ne $expectedTab) { throw 'Merged tab layout validation failed.' }
        Write-Output "Merged GUI initialized: two tabs, $($import.Folders.Items.Count) DCIM folders, $($backup.Years.Items.Count) backup years."
        if ($import.Folders.Items.Count -gt 1) {
            for ($i = 0; $i -lt $import.Folders.Items.Count; $i++) { $import.Folders.SetItemChecked($i, $false) }
            $import.Folders.SetItemChecked(0, $true)
            $import.Folders.SetItemChecked($import.Folders.Items.Count - 1, $true)
            $selected = @($import.Folders.CheckedItems | ForEach-Object { [string]$_ })
            Start-Operation 'import'
            if ($backup.Compare.Enabled) { throw 'Concurrent operation protection failed.' }
            $deadline = [DateTime]::UtcNow.AddSeconds(30)
            while ($null -ne $state.Worker -and [DateTime]::UtcNow -lt $deadline) {
                [Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 100
            }
            if ($null -ne $state.Worker -or $import.Status.Text -ne 'Import complete') { throw "Import worker validation failed: $($import.Activity.Text)" }
            foreach ($name in $selected) { if ($name -notin $import.Activity.Lines) { throw 'Folder selection validation failed.' } }
            if ('GUI progress log test' -notin $import.Activity.Lines -or 'WARNING: GUI warning log test' -notin $import.Activity.Lines) { throw 'Import log validation failed.' }
        }
        if ([string]::IsNullOrWhiteSpace($backup.Nas.Text)) { $backup.Nas.Text = '\\TEST-NAS\photo' }
        $tabs.SelectedIndex = 1
        Start-Operation 'compare'
        if ($import.Start.Enabled) { throw 'Concurrent operation protection failed.' }
        $deadline = [DateTime]::UtcNow.AddSeconds(30)
        while ($null -ne $state.Worker -and [DateTime]::UtcNow -lt $deadline) {
            [Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 100
        }
        if ($null -ne $state.Worker -or $backup.Status.Text -ne 'Comparison complete' -or 'GUI backup worker test' -notin $backup.Activity.Lines) {
            throw "Backup worker validation failed: $($backup.Activity.Text)"
        }
        Set-Language 'zh-CN'
        if ($importPage.Text -ne 'iPhone 导入' -or $backupPage.Text -ne 'NAS 备份' -or $import.Start.Text -ne '开始导入' -or $backup.Copy.Text -ne '复制不重复文件' -or -not $chineseItem.Checked) {
            throw 'Chinese language validation failed.'
        }
        Set-Language 'en'
        if ($importPage.Text -ne 'iPhone Import' -or $backupPage.Text -ne 'NAS Backup' -or -not $englishItem.Checked) { throw 'English language validation failed.' }
        Write-Output 'Merged GUI tabs, read-only workers, language switching, and operation isolation passed.'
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
        (New-CliOption @('--result-path') ResultPath String 'Save the text result report to a custom path.' PATH),
        (New-CliOption @('--stop-file') StopFile String 'Stop at a safe file boundary when this file appears.' PATH)
    )
    $guiOptions = @((New-CliOption @('--validate-only') ValidateOnly Flag 'Initialize the GUI and run read-only validation.' -Hidden))
    return [ordered]@{
        'import' = @{ Summary = 'Import selected iPhone DCIM folders over USB.'; Options = $importOptions }
        'list-folders' = @{ Summary = 'List DCIM folders on the connected iPhone.'; Options = $folderOptions }
        'compare' = @{ Summary = 'Compare local media against the NAS without copying.'; Options = $nasOptions + @(
            (New-CliOption @('--report-path', '--report', '-r') ReportPath String 'Save a reusable JSON comparison plan (default: configured output path).' PATH)
        ) }
        'backup' = @{ Summary = 'Copy unique media into NAS capture-year directories.'; Options = $nasOptions }
        'gui' = @{ Summary = 'Open the combined iPhone import and NAS backup GUI.'; Options = $guiOptions + @((New-CliOption @('--tab') InitialTab String 'Open the import or backup tab.' TAB)) }
        'import-gui' = @{ Summary = 'Open the combined GUI on the import tab.'; Options = $guiOptions; Hidden = $true }
        'backup-gui' = @{ Summary = 'Open the combined GUI on the backup tab.'; Options = $guiOptions; Hidden = $true }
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
        if ($Commands[$name].Hidden) { continue }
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
        'gui' { Show-PhotoSyncGui @options }
        'import-gui' { Show-PhotoSyncGui @options -InitialTab 'import' }
        'backup-gui' { Show-PhotoSyncGui @options -InitialTab 'backup' }
    }
}

Invoke-Cli -Arguments ([string[]]$cliArguments)
