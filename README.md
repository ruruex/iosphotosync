# iOSPhotoSync

English | [简体中文](README-CN.md) | [Detailed instructions](INSTRUCTIONS.md)

A simple, single-purpose Windows tool for importing iPhone photos and videos over USB, comparing them with an existing SMB/CIFS NAS file share, and backing up only the files that are missing.

- Import all photos and videos or select specific folders.
- Skip duplicates by comparing file content with SHA-256, even when filenames differ.
- Organize new files on the NAS by their capture year and verify each copied file.
- Resume interrupted transfers and use the app in English or Simplified Chinese.

## Getting started

1. [Download the project ZIP](https://github.com/ruruex/iosphotosync/releases/latest/download/iosphotosync.zip) and extract it to a folder with enough space for your photos and videos.
2. Double-click `iosphotosync.bat` to open the app. It uses Windows PowerShell 5.1 and .NET Framework, which are included in Windows. No compilation is required.
3. Connect your iPhone by USB, unlock it and trust the computer. On the iPhone, choose **Settings > Photos > Transfer to Mac or PC > Keep Originals**.

## 1. Import your iPhone photos and videos

In the **iPhone Import** tab, select all folders or the folders you want, choose a local destination and click **Start import**.

![iPhone Import tab in English](docs/screenshots/import-en.png)

## 2. Compare and back up to your NAS

Open your NAS share (for example, `\\YOUR-NAS\photo`) in Windows File Explorer and sign in if prompted. In the **NAS Backup** tab, enter the share path and click **Compare NAS**. Review the results, then click **Copy unique files** to back up the missing photos and videos into their year folders.

![NAS Backup tab in English](docs/screenshots/backup-en.png)

*Screenshots use example data.*

## Learn more

See the [detailed instructions](INSTRUCTIONS.md) for configuration, command-line usage, resuming transfers, comparison plans and troubleshooting.
