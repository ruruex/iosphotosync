param([switch]$ValidateOnly)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$importScript = Join-Path $PSScriptRoot 'Import-iPhoneDCIM.ps1'
if (-not [IO.File]::Exists($importScript)) { throw "Missing import script: $importScript" }
$config = & (Join-Path $PSScriptRoot 'Get-MigrationConfig.ps1')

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
        $names = @(& $importScript -ListFolders)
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
        $listOnly = if ($ValidateOnly) { '-ListFolders' } else { '' }
        $testLog = if ($ValidateOnly) {
            "Write-Host 'GUI progress log test'`n        Write-Warning 'GUI warning log test'"
        } else { '' }
        $command = @"
`$ErrorActionPreference = 'Stop'
`$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false)
try {
    & {
        & $(ConvertTo-Literal $importScript) -Destination $(ConvertTo-Literal $destination) -BatchSize $([int]$batchBox.Value) -FolderNames ([IO.File]::ReadAllLines($(ConvertTo-Literal $script:selectionFile))) -LogProgress -StopFile $(ConvertTo-Literal $script:stopFile) $listOnly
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
