# iOSPhotoSync — Detailed instructions

[Overview](README.md) | English | [简体中文](INSTRUCTIONS-CN.md)

iOSPhotoSync is a simple, single-purpose Windows tool that imports iPhone photos and videos over USB, compares their file content with an existing NAS file share (SMB/CIFS), and copies only missing files into capture-year folders.

It runs using a single PowerShell script with a tabbed GUI and command-line subcommands, with no compilation required.

## Prerequisites

- Windows PowerShell 5.1 and .NET Framework (included in Windows).
- Connect the iPhone using a USB cable, unlock it and trust the computer when prompted.
- On the iPhone, select **Settings > Photos > Transfer to Mac or PC > Keep Originals**.
- Ensure the original photos and videos are available on the phone and the computer has sufficient free space.
- For the NAS backup, Windows must have read and write access to your configured SMB/CIFS file share.

## Configuration

All command-line scripts and GUIs read the shared settings in `vars/MigrationConfig.json`. The `Get-MigrationConfig` function in `iosphotosync.ps1` merges the optional local overrides, validates the settings, and resolves relative paths from the project directory.

Copy `vars/MigrationConfig.example.json` to `vars/MigrationConfig.local.json` and set your own NAS share. The local JSON file is excluded from Git and holds machine-specific settings.

```powershell
Copy-Item .\vars\MigrationConfig.example.json .\vars\MigrationConfig.local.json
```

Edit the local JSON file with your values, for example:

```json
{
  "NasShare": "\\\\YOUR-NAS\\photo",
  "DcimDirectory": "DCIM",
  "BatchSize": 6,
  "Language": "en"
}
```

For an existing installation, move the earlier root-level local JSON into `vars/`. Relative media and plan paths still resolve from the project directory. Only include the values you want to override. See `vars/MigrationConfig.json` for all supported settings, including the phone device name, storage and DCIM folder names, stall timeout, output report paths, plan path and interface fonts. Command-line arguments override their corresponding configuration defaults. Use Windows authentication for the NAS and keep passwords out of the project files.

## Command-line interface

Double-click `iosphotosync.bat` to open the combined GUI. The same launcher accepts argparse-style command-line subcommands. Open PowerShell in the project directory and run:

```powershell
.\iosphotosync.bat --help
```

| Command | Operation |
| --- | --- |
| `import` | Import DCIM folders over USB |
| `list-folders` | List DCIM folders on the connected iPhone |
| `compare` | Read-only NAS duplicate comparison |
| `backup` | Copy unique files to NAS year directories |
| `gui` | Open the combined iPhone Import and NAS Backup window |

Use `gui --tab backup` to open directly on the NAS Backup tab. Add `--help` or `-h` after a command to see its options. Options accept `--name value` or `--name=value`. A folder selection can use repeated `--folder` options.

## 1. Import from the iPhone

Open `iosphotosync.bat` and select the **iPhone Import** tab. Use the **Language** menu to switch between English and Simplified Chinese. The interface and common activity messages update immediately.

![iPhone Import tab with example DCIM folders](docs/screenshots/import-en.png)

*Screenshots show example data.*

1. Click **Refresh** if the DCIM folders have not appeared.
2. Select all folders or clear the selection and check individual folders.
3. Choose the destination folder. The default is the project's `DCIM` directory.
4. Leave the batch size at six folders, or reduce it if USB transfers fail.
5. Click **Start import** and monitor **Import activity**. Use **Stop after batch** to stop at a completed batch boundary.

The importer accesses the iPhone using the Windows Shell interface under `This PC\Apple iPhone\Internal Storage\DCIM`. It preserves the DCIM folder structure locally, verifies transferred file sizes and waits for files to close before saving them to the destination. If the Shell cannot copy multiple folders together, it transfers them individually within the batch.

### Command-line alternative

Open PowerShell in the project directory and run:

```powershell
.\iosphotosync.bat import --batch-size 6
```

Use `list-folders` to find the available folder names. To import specific folders from an existing PowerShell session, specify each name with `--folder`.

```powershell
.\iosphotosync.bat import --folder '100APPLE' --folder '101APPLE'
```

### Resuming a previous import

The GUI and command-line importer use the same transfer logic. When restarted, the importer checks each selected folder against the local destination by relative filename and file size.

- A fully imported folder is skipped.
- A partially imported folder is copied into a temporary staging directory, then verified files are saved to `DCIM`. Existing files of the expected size are retained.
- If an existing file has a different size, the importer preserves it in an `iPhone-Import-Conflicts-*` directory before saving the phone copy.

A stalled transfer stops after five minutes without progress by default. Any incomplete staging directory is kept outside `DCIM`. Reconnect and unlock the phone, then restart the import, reducing the batch size if necessary. Finish or stop any earlier import before starting another.

## 2. Compare and back up unique files to a NAS share by year

Open `\\YOUR-NAS\photo` in Windows Explorer first and authenticate if needed.

### NAS backup GUI

Open `iosphotosync.bat` and select the **NAS Backup** tab. Choose the local DCIM source, the NAS share, and the comparison plan path. The shared **Language** menu switches both tabs between English and Simplified Chinese. The window runs one import, comparison or backup at a time to keep the local files consistent.

![NAS Backup tab with example comparison results by year](docs/screenshots/backup-en.png)

1. Click **Compare NAS** to scan the NAS and identify files with new SHA-256 content. This writes a reusable JSON comparison plan. The panel on the left summarizes the unique files and their sizes by year.
2. Review the plan and click **Copy unique files** to upload those files to the corresponding year directories. Missing year directories are created automatically.
3. View the transfer results in **Backup activity**. Use **Stop after file** to stop at a safe file boundary and start the copy again later.

The default source is the project's `DCIM` directory, the NAS share comes from your local configuration, and the default comparison plan is `output/NAS-Compare-Plan.json`.

### Command-line alternative

Generate a read-only comparison plan from the project directory. By default the plan and text result are saved in `output/`:

```powershell
.\iosphotosync.bat compare `
    --report-path .\output\NAS-Compare-Plan.json
```

After reviewing the plan, upload its unique files without repeating the entire NAS scan:

```powershell
.\iosphotosync.bat backup `
    --plan .\output\NAS-Compare-Plan.json
```

Use a fresh comparison if files have been added to or changed on the NAS or in the local source since the saved plan was generated. Source file hashes in the JSON plan are checked before copying. An earlier text preview such as `output/NAS-Compare-Preview.txt` can also be converted to a JSON year-based plan, using `--preview-report` together with `--report-path` in preview mode.

To compare and copy in one step or use a different source directory, run:

```powershell
.\iosphotosync.bat backup `
    --source 'D:\Photo-Staging\DCIM' `
    --nas '\\YOUR-NAS\photo'
```

### Output files

- `output/NAS-Compare-Plan.json` contains the reusable comparison plan.
- `output/NAS-Compare-Preview.txt` records the latest successful comparison result.
- `output/NAS-Backup-Result.txt` records the latest successful backup result.

Use `--report-path` to choose a different comparison plan or `--result-path` to choose a different text result file. Their defaults are defined in `vars/MigrationConfig.json`. An interrupted operation retains its partial log and preserves the previous completed report.

### Comparison and capture dates

The backup script scans the NAS recursively, compares file sizes first, and calculates SHA-256 hashes for potential duplicates. Exact content matches are skipped irrespective of their names or folders. Each copied file is verified by hash. Existing files are protected from overwrites, and a numeric filename suffix is added when a different file has the same name.

Files are copied directly into their capture-year directories. A photo taken in 2016 goes to `\\YOUR-NAS\photo\2016`, for example. The destination year comes from the embedded photo capture date or original QuickTime creation-date metadata when available. Live Photo videos and Apple `.AAE` edit sidecars can use the related photo's date. When an original date cannot be read, the dated DCIM folder provides the year. For files outside dated DCIM folders, the video encoded date or file modification date is used as a fallback.

Hash matching detects byte-identical files. Photos or videos converted to a different format, resized or edited will have a different hash. The USB import's filename and size checks support resuming transfers, while the NAS backup uses content hashes for deduplication.

## Troubleshooting

- **The requested value cannot be determined.** keep the iPhone unlocked, confirm **Keep Originals**, reconnect USB and try a smaller batch size.
- **DCIM folders unavailable:** unlock the iPhone, confirm trust, and click **Refresh** in the GUI.
- **Original files unavailable:** if iCloud Photos uses optimized device storage, download the originals before attempting the USB import.
- **NAS access fails:** confirm Windows Explorer can open the network share and that the account has the required permissions.

## Project files

| File | Purpose |
| --- | --- |
| `iosphotosync.ps1` | Unified CLI, configuration, USB import, NAS backup and tabbed GUI |
| `iosphotosync.bat` | Open the combined GUI or forward command-line subcommands |
| `vars/MigrationConfig.json` | Shared portable configuration defaults |
| `vars/MigrationConfig.example.json` | Example local settings without personal information |
| `DCIM/.gitkeep` | Empty destination folder placeholder for Git |
| `output/.gitkeep` | Placeholder for generated NAS comparison and backup results |

Machine-specific local settings, imported media, temporary transfer directories, preserved conflict files, and generated NAS comparison plans and reports are excluded from Git. Keep custom media and report paths outside the repository or add them to `.gitignore`. Only the placeholder files `DCIM/.gitkeep` and `output/.gitkeep` are tracked inside their respective directories.
