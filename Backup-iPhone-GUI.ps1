param([switch]$ValidateOnly)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
$backupScript = Join-Path $PSScriptRoot 'Backup-iPhone.ps1'
if (-not [IO.File]::Exists($backupScript)) { throw "Missing backup script: $backupScript" }
$config = & (Join-Path $PSScriptRoot 'Get-MigrationConfig.ps1')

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
    'Preview only. Use -Copy to back up the unique files.' = '预览完成，可以复制不重复文件。'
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
        $arguments="-Source $(Quote-PS $source) -Nas $(Quote-PS $nas) -StopFile $(Quote-PS $script:stopFile)"
        if($Mode -eq 'compare'){$arguments+=" -ReportPath $(Quote-PS $planPath)"}else{$arguments+=" -PreviewReport $(Quote-PS $planPath) -Copy"}
        $invoke="& $(Quote-PS $backupScript) $arguments"
        if($ValidateOnly){$invoke="Write-Host 'GUI backup worker test'"}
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
