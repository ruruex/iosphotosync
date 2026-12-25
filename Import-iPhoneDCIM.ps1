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
$config = & (Join-Path $PSScriptRoot 'Get-MigrationConfig.ps1')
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
