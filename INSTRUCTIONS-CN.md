# iOSPhotoSync — 详细使用说明

[返回首页](README-CN.md) | [English](INSTRUCTIONS.md) | 简体中文

iOSPhotoSync 是一个面向 Windows 的简单、单一用途工具，通过 USB 将 iPhone 照片和视频导入电脑，按文件内容与 NAS 的 SMB/CIFS 文件共享进行比对，并将尚不存在的文件按拍摄年份备份到 NAS。

项目通过单个 PowerShell 脚本提供双标签图形界面和命令行子命令，无需编译。

## 使用前准备

- Windows PowerShell 5.1 和 .NET Framework（Windows 系统自带）。
- 使用 USB 数据线连接 iPhone，解锁手机，并在出现提示时选择信任此电脑。
- 在 iPhone 上打开 **设置 > 照片 > 传输到 Mac 或 PC > 保留原片**（Keep Originals）。
- 确保照片和视频的原始文件已保存在手机中，并且电脑有足够的可用存储空间。
- 备份到 NAS 时，Windows 必须拥有已配置的 SMB/CIFS 文件共享的读写权限。

## 配置

所有命令行脚本和图形界面均读取 `vars/MigrationConfig.json` 中的共享设置。`iosphotosync.ps1` 中的 `Get-MigrationConfig` 函数负责加载本地覆盖设置、验证配置，并将相对路径解析为项目目录下的完整路径。

将 `vars/MigrationConfig.example.json` 复制为 `vars/MigrationConfig.local.json`，并填写自己的 NAS 共享路径。此本地 JSON 文件已被 Git 忽略，用于保存当前电脑和 NAS 的专属配置。

```powershell
Copy-Item .\vars\MigrationConfig.example.json .\vars\MigrationConfig.local.json
```

编辑本地 JSON 文件，例如：

```json
{
  "NasShare": "\\\\YOUR-NAS\\photo",
  "DcimDirectory": "DCIM",
  "BatchSize": 6,
  "Language": "en"
}
```

如果之前已在项目根目录创建本地 JSON，请将其移动到 `vars/` 目录。照片目录和比对计划的相对路径仍以项目目录为基准。仅需填写希望覆盖的设置。`vars/MigrationConfig.json` 中列出了所有支持的配置项，包括手机设备名称、内部存储和 DCIM 文件夹名称、传输超时时间、比对计划和结果报告路径以及界面字体。命令行参数可以覆盖对应的默认配置。请通过 Windows 进行 NAS 登录认证，不要在项目文件中保存密码。

## 命令行界面

双击 `iosphotosync.bat` 打开统一的图形界面。该启动文件也支持类似 argparse 的命令行子命令。在项目目录中打开 PowerShell 并执行以下命令。

```powershell
.\iosphotosync.bat --help
```

| 子命令 | 用途 |
| --- | --- |
| `import` | 通过 USB 导入 DCIM 文件夹 |
| `list-folders` | 列出已连接 iPhone 的 DCIM 文件夹 |
| `compare` | 只读比对 NAS 重复文件 |
| `backup` | 将不重复文件复制到 NAS 年份目录 |
| `gui` | 打开包含 iPhone 导入和 NAS 备份标签页的窗口 |

使用 `gui --tab backup` 可以直接打开 NAS 备份标签页。在子命令后添加 `--help` 或 `-h` 可以查看支持的参数。参数支持 `--名称 值` 或 `--名称=值` 格式，可以重复使用 `--folder` 参数来选择多个文件夹。

## 1. 从 iPhone 导入照片和视频

双击 `iosphotosync.bat`，选择 **iPhone 导入** 标签页。通过 **语言 / Language** 菜单选择简体中文或 English，界面和常用导入日志会立即切换语言。

![iPhone 导入标签页及示例 DCIM 文件夹](docs/screenshots/import-zh-CN.png)

*截图使用示例数据。*

1. 如果未显示 DCIM 文件夹，点击 **刷新**。
2. 点击 **全选** 导入所有文件夹，或点击 **取消全选** 后勾选需要导入的文件夹。
3. 选择保存位置，默认路径为项目目录下的 `DCIM` 文件夹。
4. 默认每批导入六个文件夹。如果 USB 传输失败，可以减少每批文件夹数。
5. 点击 **开始导入**，在 **导入日志** 中查看进度。需要暂停时，点击 **本批完成后停止**，等待当前批次完成后停止导入。

导入工具通过 Windows Shell 接口访问 `此电脑\Apple iPhone\Internal Storage\DCIM`。工具会保留 DCIM 的文件夹结构，验证传输后的文件大小，并在确认文件已关闭后保存到目标位置。如果 Windows Shell 无法一次复制多个文件夹，工具会在当前批次内逐个复制。

### 使用命令行导入

在项目目录中打开 PowerShell 并执行以下命令。

```powershell
.\iosphotosync.bat import --batch-size 6
```

可以通过 `list-folders` 查看可用的文件夹名称。若需要从已有的 PowerShell 会话中导入指定文件夹，请通过 `--folder` 分别指定文件夹名称。

```powershell
.\iosphotosync.bat import --folder '100APPLE' --folder '101APPLE'
```

### 继续之前的导入

图形界面和命令行工具使用相同的传输逻辑。重新启动导入时，工具会按相对文件名和文件大小检查选定文件夹中的文件是否已保存在本地。

- 已完整导入的文件夹会自动跳过。
- 尚未完整导入的文件夹会先复制到临时目录，验证成功后再保存到 `DCIM`。本地已存在且大小符合预期的文件会被保留。
- 如果本地已有同名但大小不同的文件，工具会先将该文件保存到 `iPhone-Import-Conflicts-*` 目录，再保存从 iPhone 复制的文件。

默认情况下，如果连续五分钟没有传输进度，工具会停止导入。未完成的临时传输目录会保留在 `DCIM` 外部。重新连接并解锁 iPhone 后，可以重新启动导入，必要时减少每批文件夹数。请在开始新的导入任务前完成或停止之前的任务。

## 2. 比对并按拍摄年份备份到 NAS 文件共享

首先在 Windows 文件资源管理器中打开 `\\YOUR-NAS\photo`，如有需要，请输入 NAS 登录凭据。

### NAS 备份图形界面

双击 `iosphotosync.bat` 并选择 **NAS 备份** 标签页，选择本地 DCIM 源目录、NAS 共享路径和比对计划路径。通过共享的 **语言 / Language** 菜单可以同时切换两个标签页的语言。每次执行一个导入、比对或备份任务，以避免在比对期间更改本地文件。

![NAS 备份标签页及按年份统计的示例比对结果](docs/screenshots/backup-zh-CN.png)

1. 点击 **比对 NAS**，扫描 NAS 并通过 SHA-256 内容哈希识别不重复的文件。比对完成后会生成可重复使用的 JSON 比对计划，左侧面板会按年份统计不重复文件的数量和大小。
2. 查看比对计划，点击 **复制不重复文件**，将文件上传到对应的年份目录。如果年份目录不存在，工具会自动创建。
3. 在 **备份日志** 中查看进度。需要停止时点击 **当前文件后停止**，之后可以重新启动复制任务。

默认源目录为项目目录下的 `DCIM` 文件夹，NAS 共享路径从本地配置文件读取，默认比对计划为 `output/NAS-Compare-Plan.json`。

### 使用命令行备份

在项目目录中生成只读比对计划。默认将比对计划和文本结果保存到 `output/` 目录。

```powershell
.\iosphotosync.bat compare `
    --report-path .\output\NAS-Compare-Plan.json
```

确认比对计划后，使用以下命令直接备份不重复的文件，无需重新扫描整个 NAS。

```powershell
.\iosphotosync.bat backup `
    --plan .\output\NAS-Compare-Plan.json
```

如果在生成计划后，本地源目录或 NAS 中的文件发生了变化，请重新进行比对。复制前会检查 JSON 计划中的源文件哈希值。之前生成的文本预览文件（如 `output/NAS-Compare-Preview.txt`）也可以在预览模式下通过同时指定 `--preview-report` 和 `--report-path` 转换为按年份分类的 JSON 计划。

也可以在一个步骤内完成比对和复制，或者指定不同的本地源目录。

```powershell
.\iosphotosync.bat backup `
    --source 'D:\Photo-Staging\DCIM' `
    --nas '\\YOUR-NAS\photo'
```

### 输出文件

- `output/NAS-Compare-Plan.json` 保存可重复使用的比对计划。
- `output/NAS-Compare-Preview.txt` 保存最近一次成功完成的比对结果。
- `output/NAS-Backup-Result.txt` 保存最近一次成功完成的备份结果。

可以通过 `--report-path` 指定其他比对计划路径，或通过 `--result-path` 指定其他文本结果文件。默认路径在 `vars/MigrationConfig.json` 中配置。操作中断时会保留未完成的日志，同时保留上一次成功生成的结果报告。

### 文件去重与拍摄日期

备份脚本会递归扫描 NAS，先比较文件大小，再计算可能重复文件的 SHA-256 哈希值。即使文件名称或所在文件夹不同，只要内容完全相同，就会跳过该文件。复制到 NAS 的每个文件均通过哈希值验证。如果目标目录存在同名但内容不同的文件，工具会为新文件添加数字后缀来避免覆盖。

文件会直接保存到拍摄年份对应的目录。例如，2016 年拍摄的照片将保存到 `\\YOUR-NAS\photo\2016`。工具优先读取照片的拍摄日期或 QuickTime 视频的原始创建日期元数据。实况照片的视频和 Apple `.AAE` 编辑记录文件可以跟随关联照片的日期。如果无法读取原始日期，则使用 DCIM 文件夹所包含的年份。对于不在带日期的 DCIM 文件夹中的文件，则使用视频编码日期或文件修改日期作为后备依据。

哈希匹配用于检测字节内容完全相同的文件。照片或视频经过格式转换、调整大小或编辑后，哈希值会发生变化。USB 导入通过文件名和大小检查来支持断点续传，NAS 备份通过内容哈希实现去重。

## 常见问题

- **无法确定请求的值（The requested value cannot be determined）。** 保持 iPhone 解锁，确认已选择 **保留原片**，重新连接 USB，并尝试减少每批文件夹数。
- **无法读取 DCIM 文件夹。** 解锁 iPhone，确认已信任电脑，然后在图形界面中点击 **刷新**。
- **无法访问原始文件。** 如果 iCloud 照片启用了优化 iPhone 储存空间功能，请在 USB 导入前下载原始照片和视频。
- **无法访问 NAS。** 确认 Windows 文件资源管理器能够打开网络共享，并检查登录账号是否具有所需的读写权限。

## 项目文件

| 文件 | 用途 |
| --- | --- |
| `iosphotosync.ps1` | 统一的命令行、配置、USB 导入、NAS 备份和双标签图形界面 |
| `iosphotosync.bat` | 打开统一的图形界面或转发命令行子命令 |
| `vars/MigrationConfig.json` | 共享的可移植默认配置 |
| `vars/MigrationConfig.example.json` | 不含个人信息的本地配置示例 |
| `DCIM/.gitkeep` | 在 Git 中保留空的目标文件夹 |
| `output/.gitkeep` | NAS 比对及备份结果目录占位文件 |

Git 会忽略本地专属配置、已导入的照片和视频、临时传输目录、保留冲突文件的目录以及生成的 NAS 比对计划和报告。自定义照片目录及报告路径应存放在项目目录之外，或加入 `.gitignore`。`DCIM` 和 `output` 目录中仅跟踪 `.gitkeep` 占位文件。
