# iOSPhotoSync

[English](README.md) | 简体中文 | [详细使用说明](INSTRUCTIONS-CN.md)

一个面向 Windows 的简单、单一用途工具。通过 USB 将 iPhone 照片和视频导入电脑，与 NAS 的 SMB/CIFS 文件共享中的已有文件进行比对，并只备份尚不存在的文件。

- 支持导入所有照片和视频，也可以选择指定文件夹。
- 使用 SHA-256 内容哈希识别重复文件，即使文件名不同也能检测。
- 将 NAS 上的新文件按拍摄年份分类，并验证每个复制的文件。
- 支持断点续传及简体中文、英文界面切换。

## 快速开始

1. [下载项目 ZIP 压缩包](https://github.com/ruruex/iosphotosync/releases/latest/download/iosphotosync.zip)，解压到有足够照片和视频存储空间的文件夹。
2. 双击 `iosphotosync.bat` 启动应用。它使用 Windows 自带的 PowerShell 5.1 和 .NET Framework，无需编译。
3. 使用 USB 数据线连接 iPhone，解锁并信任此电脑。在 iPhone 上选择 **设置 > 照片 > 传输到 Mac 或 PC > 保留原片**。

## 1. 导入 iPhone 照片和视频

在 **iPhone 导入** 标签页中，选择所有文件夹或需要导入的文件夹，选择本地保存位置，然后点击 **开始导入**。

![简体中文 iPhone 导入标签页](docs/screenshots/import-zh-CN.png)

## 2. 比对并备份到 NAS

首先在 Windows 文件资源管理器中打开 NAS 共享路径（例如 `\\YOUR-NAS\photo`），如有提示，请登录。在 **NAS 备份** 标签页中输入共享路径，点击 **比对 NAS**。查看比对结果，然后点击 **复制不重复文件**，将 NAS 中尚不存在的照片和视频按年份分类备份。

![简体中文 NAS 备份标签页](docs/screenshots/backup-zh-CN.png)

*截图使用示例数据。*

## 了解更多

请参阅 [详细使用说明](INSTRUCTIONS-CN.md)，了解配置、命令行用法、断点续传、比对计划及常见问题。
