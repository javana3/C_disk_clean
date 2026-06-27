using System.Collections.Concurrent;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;
using Microsoft.Diagnostics.Tracing.Parsers;
using Microsoft.Diagnostics.Tracing.Session;

Console.OutputEncoding = Encoding.UTF8;

if (!OperatingSystem.IsWindows())
{
    Console.Error.WriteLine("这个工具只能在 Windows 上运行，因为它依赖 Windows ETW 内核文件 IO 事件。");
    return 2;
}

MonitorOptions options;
try
{
    options = MonitorOptions.Parse(args);
}
catch (Exception ex)
{
    Console.Error.WriteLine(ex.Message);
    MonitorOptions.PrintHelp();
    return 2;
}

if (options.ShowHelp)
{
    MonitorOptions.PrintHelp();
    return 0;
}

if (options.SelfTest)
{
    SelfTest.Run(options);
    return 0;
}

if (!IsAdministrator())
{
    const string message = "需要用管理员权限运行。ETW 内核 FileIO 事件没有管理员权限会启动失败。";
    if (options.ConsoleMode)
    {
        Console.Error.WriteLine(message);
        Console.Error.WriteLine(@"建议运行：powershell -ExecutionPolicy Bypass -File ""D:\Downloads\C盘monitor\Start-CDriveMonitor.ps1""");
    }
    else
    {
        MessageBox.Show(message, "C 盘写入监控", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    return 5;
}

Directory.CreateDirectory(options.ReportDirectory);

if (options.ConsoleMode)
{
    return RunConsole(options);
}

Application.EnableVisualStyles();
Application.SetCompatibleTextRenderingDefault(false);
Application.Run(new DashboardForm(options));
return 0;

static int RunConsole(MonitorOptions options)
{
    using var reportLog = ReportLog.Open(options);
    var classifier = new CDriveWriteClassifier(options);

    using var monitor = new EtwMonitor(
        options,
        classifier,
        reportLog,
        snapshot => ConsoleRenderer.PrintLiveSummary(options, snapshot),
        result => ConsoleRenderer.PrintExitResult(options, result));

    Console.WriteLine("C 盘写入监控已启动。按 Ctrl+C 停止。");
    Console.WriteLine($"监控盘符：{options.DriveRoot}");
    Console.WriteLine($"实时榜刷新：{options.ReportIntervalSeconds} 秒；进程退出后等待：{options.SettleSeconds} 秒再判定临时/永久。");
    Console.WriteLine($"报告目录：{options.ReportDirectory}");
    Console.WriteLine($"退出判定 CSV：{reportLog.ExitPath}");
    Console.WriteLine(options.WriteLiveCsv ? $"实时榜 CSV：{reportLog.LivePath}" : "实时榜 CSV：已关闭");
    Console.WriteLine();

    var stop = new ManualResetEventSlim(false);
    Console.CancelKeyPress += (_, eventArgs) =>
    {
        eventArgs.Cancel = true;
        Console.WriteLine("正在停止 ETW 会话...");
        monitor.Stop();
        stop.Set();
    };

    monitor.Start();
    stop.Wait();
    Console.WriteLine("已停止。");
    return 0;
}

static bool IsAdministrator()
{
    using var identity = WindowsIdentity.GetCurrent();
    var principal = new WindowsPrincipal(identity);
    return principal.IsInRole(WindowsBuiltInRole.Administrator);
}

sealed class DashboardForm : Form
{
    private readonly MonitorOptions _options;
    private readonly ReportLog _reportLog;
    private readonly CDriveWriteClassifier _classifier;
    private readonly EtwMonitor _monitor;
    private readonly System.Windows.Forms.Timer _driveTimer = new();
    private readonly Label _statusLabel = new();
    private readonly Label _freeLabel = new();
    private readonly Label _writeSpeedLabel = new();
    private readonly Label _persistentLabel = new();
    private readonly Label _temporaryLabel = new();
    private readonly ProgressBar _driveBar = new();
    private readonly DataGridView _processGrid = new();
    private readonly DataGridView _fileGrid = new();
    private readonly DataGridView _exitGrid = new();
    private readonly DataGridView _persistentProcessGrid = new();
    private readonly DataGridView _persistentFileGrid = new();
    private readonly CheckBox _showRunningCandidates = new();
    private readonly TextBox _logBox = new();
    private readonly NotifyIcon _trayIcon = new();
    private readonly AppSettings _settings = AppSettings.Load();
    private IReadOnlyList<LiveProcessSnapshot> _latestProcesses = [];
    private readonly Dictionary<int, PersistentProcessSummary> _persistentByPid = new();
    private readonly Dictionary<int, PersistentProcessSummary> _livePersistentByPid = new();
    private long _lastRecentBytes;
    private long _persistentTotal;
    private long _temporaryTotal;
    private bool _started;
    private bool _forceExit;

    public DashboardForm(MonitorOptions options)
    {
        _options = options;
        _reportLog = ReportLog.Open(options);
        _classifier = new CDriveWriteClassifier(options);
        _monitor = new EtwMonitor(
            options,
            _classifier,
            _reportLog,
            OnLiveSnapshot,
            OnExitResult);

        Text = "C 盘写入监控面板";
        MinimumSize = new Size(1100, 720);
        Size = new Size(1280, 820);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei UI", 9F);
        BackColor = Color.FromArgb(238, 242, 245);

        BuildUi();
        BuildTrayIcon();

        _driveTimer.Interval = 1000;
        _driveTimer.Tick += (_, _) => UpdateDriveStats();
        Shown += async (_, _) => await StartMonitorAsync();
        FormClosing += OnFormClosing;
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(14),
            BackColor = BackColor
        };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 84));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 86));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 58));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 42));
        Controls.Add(root);

        root.Controls.Add(BuildHeader(), 0, 0);
        root.Controls.Add(BuildStats(), 0, 1);
        root.Controls.Add(BuildProcessGrid(), 0, 2);
        root.Controls.Add(BuildBottomTabs(), 0, 3);
    }

    private Control BuildHeader()
    {
        var panel = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(22, 35, 46), Padding = new Padding(18, 12, 18, 12) };
        var title = new Label
        {
            Text = "C 盘写入监控",
            AutoSize = true,
            Font = new Font(Font.FontFamily, 20F, FontStyle.Bold),
            ForeColor = Color.White,
            Location = new Point(18, 12)
        };
        var subtitle = new Label
        {
            Text = "实时识别哪个进程正在写 C 盘，并在进程退出后判断临时借用或永久留存",
            AutoSize = true,
            ForeColor = Color.FromArgb(190, 202, 211),
            Location = new Point(22, 52)
        };

        _statusLabel.Text = "准备启动";
        _statusLabel.AutoSize = false;
        _statusLabel.TextAlign = ContentAlignment.MiddleRight;
        _statusLabel.ForeColor = Color.FromArgb(106, 225, 174);
        _statusLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        _statusLabel.Location = new Point(panel.Width - 540, 16);
        _statusLabel.Size = new Size(510, 24);

        var openReports = new Button
        {
            Text = "打开报告目录",
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            Size = new Size(120, 30),
            Location = new Point(panel.Width - 138, 46),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(34, 54, 68),
            ForeColor = Color.White
        };
        openReports.FlatAppearance.BorderColor = Color.FromArgb(75, 98, 114);
        openReports.Click += (_, _) => Process.Start(new ProcessStartInfo
        {
            FileName = _options.ReportDirectory,
            UseShellExecute = true
        });

        panel.Resize += (_, _) =>
        {
            _statusLabel.Location = new Point(panel.Width - 540, 16);
            openReports.Location = new Point(panel.Width - 138, 46);
        };

        panel.Controls.Add(title);
        panel.Controls.Add(subtitle);
        panel.Controls.Add(_statusLabel);
        panel.Controls.Add(openReports);
        return panel;
    }

    private void BuildTrayIcon()
    {
        var menu = new ContextMenuStrip();
        menu.Items.Add("显示面板", null, (_, _) => RestoreFromTray());
        menu.Items.Add("打开报告目录", null, (_, _) => Process.Start(new ProcessStartInfo
        {
            FileName = _options.ReportDirectory,
            UseShellExecute = true
        }));
        menu.Items.Add("退出监控", null, (_, _) =>
        {
            _forceExit = true;
            Close();
        });

        _trayIcon.Text = "C 盘写入监控";
        _trayIcon.Icon = SystemIcons.Shield;
        _trayIcon.ContextMenuStrip = menu;
        _trayIcon.DoubleClick += (_, _) => RestoreFromTray();
    }

    private void RestoreFromTray()
    {
        Show();
        WindowState = FormWindowState.Normal;
        Activate();
        _trayIcon.Visible = false;
    }

    private Control BuildStats()
    {
        var table = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 1,
            BackColor = BackColor,
            Padding = new Padding(0, 10, 0, 10)
        };
        for (var i = 0; i < 4; i++)
        {
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
        }

        table.Controls.Add(CreateMetricPanel("C 盘剩余", _freeLabel, Color.FromArgb(37, 99, 235), _driveBar), 0, 0);
        table.Controls.Add(CreateMetricPanel("最近写入速度", _writeSpeedLabel, Color.FromArgb(14, 165, 233)), 1, 0);
        table.Controls.Add(CreateMetricPanel("永久留存累计", _persistentLabel, Color.FromArgb(217, 119, 6)), 2, 0);
        table.Controls.Add(CreateMetricPanel("临时借用累计", _temporaryLabel, Color.FromArgb(22, 163, 74)), 3, 0);
        return table;
    }

    private static Panel CreateMetricPanel(string title, Label valueLabel, Color accent, ProgressBar? progressBar = null)
    {
        var panel = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Margin = new Padding(0, 0, 10, 0), Padding = new Padding(16, 10, 16, 10) };
        var accentBar = new Panel { BackColor = accent, Dock = DockStyle.Left, Width = 4 };
        var caption = new Label
        {
            Text = title,
            Dock = DockStyle.Top,
            Height = 22,
            ForeColor = Color.FromArgb(91, 103, 112)
        };
        valueLabel.Text = "-";
        valueLabel.Dock = DockStyle.Top;
        valueLabel.Height = 30;
        valueLabel.Font = new Font(valueLabel.Font.FontFamily, 14F, FontStyle.Bold);
        valueLabel.ForeColor = Color.FromArgb(27, 35, 43);

        panel.Controls.Add(valueLabel);
        panel.Controls.Add(caption);
        panel.Controls.Add(accentBar);
        if (progressBar is not null)
        {
            progressBar.Dock = DockStyle.Bottom;
            progressBar.Height = 12;
            panel.Controls.Add(progressBar);
        }

        return panel;
    }

    private Control BuildProcessGrid()
    {
        var panel = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(14) };
        var title = new Label
        {
            Text = "实时进程写入榜",
            Dock = DockStyle.Top,
            Height = 34,
            Font = new Font(Font.FontFamily, 12F, FontStyle.Bold),
            ForeColor = Color.FromArgb(27, 35, 43)
        };
        ConfigureGrid(_processGrid);
        _processGrid.Dock = DockStyle.Fill;
        _processGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _processGrid.Columns.Add("Process", "进程");
        _processGrid.Columns.Add("Pid", "PID");
        _processGrid.Columns.Add("Recent", "本轮写入");
        _processGrid.Columns.Add("Total", "累计写入");
        _processGrid.Columns.Add("Files", "文件数");
        _processGrid.Columns.Add("TopFile", "最活跃路径");
        _processGrid.Columns["Process"]!.Width = 190;
        _processGrid.Columns["Pid"]!.Width = 80;
        _processGrid.Columns["Recent"]!.Width = 110;
        _processGrid.Columns["Total"]!.Width = 110;
        _processGrid.Columns["Files"]!.Width = 80;
        _processGrid.Columns["TopFile"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _processGrid.SelectionChanged += (_, _) => UpdateSelectedProcessFiles();

        panel.Controls.Add(_processGrid);
        panel.Controls.Add(title);
        return panel;
    }

    private Control BuildBottomTabs()
    {
        var tabs = new TabControl { Dock = DockStyle.Fill };

        var filesPage = new TabPage("选中进程路径");
        ConfigureGrid(_fileGrid);
        _fileGrid.Columns.Add("Bytes", "写入量");
        _fileGrid.Columns.Add("Path", "路径");
        _fileGrid.Columns["Bytes"]!.Width = 120;
        _fileGrid.Columns["Path"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        filesPage.Controls.Add(_fileGrid);

        var exitPage = new TabPage("退出判定");
        ConfigureGrid(_exitGrid);
        _exitGrid.Columns.Add("Time", "时间");
        _exitGrid.Columns.Add("Process", "进程");
        _exitGrid.Columns.Add("Pid", "PID");
        _exitGrid.Columns.Add("Written", "监测写入");
        _exitGrid.Columns.Add("Temporary", "临时借用");
        _exitGrid.Columns.Add("Persistent", "永久留存");
        _exitGrid.Columns.Add("Top", "留存路径");
        _exitGrid.Columns["Time"]!.Width = 145;
        _exitGrid.Columns["Process"]!.Width = 160;
        _exitGrid.Columns["Pid"]!.Width = 80;
        _exitGrid.Columns["Written"]!.Width = 110;
        _exitGrid.Columns["Temporary"]!.Width = 110;
        _exitGrid.Columns["Persistent"]!.Width = 110;
        _exitGrid.Columns["Top"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        exitPage.Controls.Add(_exitGrid);

        var persistentPage = new TabPage("永久留存");
        persistentPage.Controls.Add(BuildPersistentView());

        var logPage = new TabPage("运行日志");
        _logBox.Dock = DockStyle.Fill;
        _logBox.Multiline = true;
        _logBox.ReadOnly = true;
        _logBox.ScrollBars = ScrollBars.Vertical;
        _logBox.BackColor = Color.FromArgb(22, 35, 46);
        _logBox.ForeColor = Color.FromArgb(211, 222, 231);
        _logBox.Font = new Font("Consolas", 9F);
        _logBox.BorderStyle = BorderStyle.None;
        logPage.Controls.Add(_logBox);

        tabs.TabPages.Add(filesPage);
        tabs.TabPages.Add(persistentPage);
        tabs.TabPages.Add(exitPage);
        tabs.TabPages.Add(logPage);
        return tabs;
    }

    private Control BuildPersistentView()
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Color.White
        };
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var toolbar = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(248, 250, 252), Padding = new Padding(10, 7, 10, 6) };
        var title = new Label
        {
            Text = "留存判定",
            AutoSize = true,
            Font = new Font(Font.FontFamily, 10F, FontStyle.Bold),
            ForeColor = Color.FromArgb(27, 35, 43),
            Location = new Point(10, 11)
        };
        var hint = new Label
        {
            Text = "运行中只标待确认；进程退出并等待后才判定为已确认永久或已释放。",
            AutoSize = true,
            ForeColor = Color.FromArgb(91, 103, 112),
            Location = new Point(92, 12)
        };

        _showRunningCandidates.Text = "显示待确认";
        _showRunningCandidates.Checked = true;
        _showRunningCandidates.AutoSize = true;
        _showRunningCandidates.Location = new Point(620, 10);
        _showRunningCandidates.CheckedChanged += (_, _) => RefreshPersistentProcessGrid();

        toolbar.Controls.Add(title);
        toolbar.Controls.Add(hint);
        toolbar.Controls.Add(_showRunningCandidates);

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Vertical,
            SplitterDistance = 760,
            SplitterWidth = 6
        };

        ConfigureGrid(_persistentProcessGrid);
        _persistentProcessGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _persistentProcessGrid.Columns.Add("Process", "进程");
        _persistentProcessGrid.Columns.Add("Pid", "PID");
        _persistentProcessGrid.Columns.Add("Status", "状态");
        _persistentProcessGrid.Columns.Add("Persistent", "当前/确认占用");
        _persistentProcessGrid.Columns.Add("Written", "监测写入");
        _persistentProcessGrid.Columns.Add("Files", "文件数");
        _persistentProcessGrid.Columns.Add("LastSeen", "最近发现");
        _persistentProcessGrid.Columns.Add("TopPath", "最大路径");
        _persistentProcessGrid.Columns["Process"]!.Width = 180;
        _persistentProcessGrid.Columns["Pid"]!.Width = 80;
        _persistentProcessGrid.Columns["Status"]!.Width = 90;
        _persistentProcessGrid.Columns["Persistent"]!.Width = 120;
        _persistentProcessGrid.Columns["Written"]!.Width = 120;
        _persistentProcessGrid.Columns["Files"]!.Width = 95;
        _persistentProcessGrid.Columns["LastSeen"]!.Width = 110;
        _persistentProcessGrid.Columns["TopPath"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _persistentProcessGrid.SelectionChanged += (_, _) => UpdatePersistentFileGrid();

        ConfigureGrid(_persistentFileGrid);
        _persistentFileGrid.Columns.Add("FirstSeen", "首次发现");
        _persistentFileGrid.Columns.Add("LastSeen", "最近写入");
        _persistentFileGrid.Columns.Add("Size", "留存大小");
        _persistentFileGrid.Columns.Add("Written", "监测写入");
        _persistentFileGrid.Columns.Add("Path", "路径");
        _persistentFileGrid.Columns.Add("Source", "可能来源");
        _persistentFileGrid.Columns["FirstSeen"]!.Width = 115;
        _persistentFileGrid.Columns["LastSeen"]!.Width = 115;
        _persistentFileGrid.Columns["Size"]!.Width = 120;
        _persistentFileGrid.Columns["Written"]!.Width = 120;
        _persistentFileGrid.Columns["Path"]!.Width = 430;
        _persistentFileGrid.Columns["Source"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

        split.Panel1.Padding = new Padding(0, 0, 6, 0);
        split.Panel2.Padding = new Padding(6, 0, 0, 0);
        split.Resize += (_, _) =>
        {
            if (split.Width > 900)
            {
                split.SplitterDistance = Math.Clamp((int)(split.Width * 0.58), 520, split.Width - 360);
            }
        };
        split.Panel1.Controls.Add(_persistentProcessGrid);
        split.Panel2.Controls.Add(_persistentFileGrid);
        panel.Controls.Add(toolbar, 0, 0);
        panel.Controls.Add(split, 0, 1);
        return panel;
    }

    private static void ConfigureGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToResizeRows = false;
        grid.ReadOnly = true;
        grid.RowHeadersVisible = false;
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.None;
        grid.GridColor = Color.FromArgb(229, 235, 240);
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
        grid.RowTemplate.Height = 30;
        grid.ColumnHeadersHeight = 34;
        grid.EnableHeadersVisualStyles = false;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 47, 60);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
        grid.DefaultCellStyle.BackColor = Color.White;
        grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(204, 226, 219);
        grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(27, 35, 43);
        grid.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
    }

    private async Task StartMonitorAsync()
    {
        if (_started)
        {
            return;
        }

        _started = true;
        try
        {
            _statusLabel.Text = "正在启动监控";
            AppendLog("正在启动 ETW 监控...");
            UpdateDriveStats();

            await Task.Run(() => _monitor.Start());

            _driveTimer.Start();
            _statusLabel.Text = "正在监控";
            AppendLog("监控已启动。");
            AppendLog("退出判定 CSV：" + _reportLog.ExitPath);
            AppendLog(_options.WriteLiveCsv ? "实时榜 CSV：" + _reportLog.LivePath : "实时榜 CSV：已关闭，避免后台长期占用空间。");
            UpdateDriveStats();
        }
        catch (Exception ex)
        {
            _statusLabel.Text = "启动失败";
            AppendLog("启动失败：" + ex.Message);
            MessageBox.Show(ex.ToString(), "启动失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void StopMonitor()
    {
        _driveTimer.Stop();
        _monitor.Dispose();
        _reportLog.Dispose();
        _trayIcon.Visible = false;
        _trayIcon.Dispose();
    }

    private void OnFormClosing(object? sender, FormClosingEventArgs eventArgs)
    {
        if (eventArgs.CloseReason != CloseReason.UserClosing)
        {
            StopMonitor();
            return;
        }

        if (_forceExit)
        {
            StopMonitor();
            return;
        }

        var behavior = _settings.CloseBehavior;
        if (behavior == CloseBehavior.Ask)
        {
            using var dialog = new CloseChoiceDialog();
            var result = dialog.ShowDialog(this);
            if (result == DialogResult.Cancel)
            {
                eventArgs.Cancel = true;
                return;
            }

            behavior = dialog.SelectedBehavior;
            if (dialog.RememberChoice)
            {
                _settings.CloseBehavior = behavior;
                _settings.Save();
            }
        }

        if (behavior == CloseBehavior.MinimizeToTray)
        {
            eventArgs.Cancel = true;
            Hide();
            _trayIcon.Visible = true;
            _trayIcon.ShowBalloonTip(2500, "C 盘写入监控", "已最小化到托盘，正在继续监控。", ToolTipIcon.Info);
            return;
        }

        StopMonitor();
    }

    private void OnLiveSnapshot(IReadOnlyList<LiveProcessSnapshot> snapshot)
    {
        if (IsDisposed)
        {
            return;
        }

        BeginInvoke(() =>
        {
            _latestProcesses = snapshot;
            _lastRecentBytes = snapshot.Sum(item => item.RecentBytes);
            UpdateProcessGrid(snapshot);
            UpdateSelectedProcessFiles();
            UpdateLivePersistentCandidates(_classifier.GetLivePersistentCandidates());
            UpdateDriveStats();
        });
    }

    private void OnExitResult(ExitedProcessResult result)
    {
        if (IsDisposed)
        {
            return;
        }

        BeginInvoke(() =>
        {
            _livePersistentByPid.Remove(result.Pid);
            _persistentTotal += result.PersistentBytesOnDisk;
            _temporaryTotal += result.TemporaryBytesByWrites;
            _persistentLabel.Text = FormatBytes(_persistentTotal);
            _temporaryLabel.Text = FormatBytes(_temporaryTotal);

            _exitGrid.Rows.Insert(0,
                DateTime.Now.ToString("HH:mm:ss"),
                result.DisplayName,
                result.Pid,
                FormatBytes(result.TotalBytesWritten),
                FormatBytes(result.TemporaryBytesByWrites),
                FormatBytes(result.PersistentBytesOnDisk),
                result.TopPersistentFiles.FirstOrDefault()?.Path ?? "");

            if (result.PersistentBytesOnDisk > 0)
            {
                AddPersistentResult(result);
            }
            else
            {
                RefreshPersistentProcessGrid();
            }

            AppendLog($"退出判定：{result.DisplayName} PID {result.Pid}，永久留存 {FormatBytes(result.PersistentBytesOnDisk)}，临时借用 {FormatBytes(result.TemporaryBytesByWrites)}。");
        });
    }

    private void AddPersistentResult(ExitedProcessResult result)
    {
        if (!_persistentByPid.TryGetValue(result.Pid, out var summary))
        {
            summary = new PersistentProcessSummary(result.Pid, result.DisplayName);
            _persistentByPid[result.Pid] = summary;
        }

        summary.ProcessName = result.DisplayName;
        summary.TotalPersistentBytes += result.PersistentBytesOnDisk;
        summary.TotalObservedWriteBytes += result.TotalBytesWritten;
        summary.LastSeen = DateTime.Now;

        foreach (var file in result.TopPersistentFiles)
        {
            summary.Files.Add(file);
        }

        RefreshPersistentProcessGrid(result.Pid);
    }

    private void UpdateLivePersistentCandidates(IReadOnlyList<PersistentProcessSummary> candidates)
    {
        _livePersistentByPid.Clear();
        foreach (var candidate in candidates)
        {
            _livePersistentByPid[candidate.Pid] = candidate;
        }

        RefreshPersistentProcessGrid();
    }

    private void RefreshPersistentProcessGrid(int? preferredPid = null)
    {
        var selectedPid = preferredPid?.ToString()
            ?? (_persistentProcessGrid.SelectedRows.Count > 0
                ? _persistentProcessGrid.SelectedRows[0].Cells["Pid"].Value?.ToString()
                : null);
        var firstDisplayedRow = GetFirstDisplayedRow(_persistentProcessGrid);

        _persistentProcessGrid.SuspendLayout();
        _persistentProcessGrid.Rows.Clear();
        var selectedRowIndex = -1;
        foreach (var summary in GetMergedPersistentSummaries()
            .Where(ShouldShowPersistentSummary)
            .OrderByDescending(item => item.SourceLabel == "已确认永久")
            .ThenByDescending(item => item.TotalPersistentBytes))
        {
            var topFile = summary.Files.OrderByDescending(file => file.SizeOnDisk).FirstOrDefault();
            var row = _persistentProcessGrid.Rows.Add(
                summary.ProcessName,
                summary.Pid,
                summary.SourceLabel,
                FormatBytes(summary.TotalPersistentBytes),
                FormatBytes(summary.TotalObservedWriteBytes),
                summary.Files.Count,
                summary.LastSeen.ToString("HH:mm:ss"),
                topFile?.Path ?? "");
            _persistentProcessGrid.Rows[row].Tag = summary.Pid;
            _persistentProcessGrid.Rows[row].DefaultCellStyle.BackColor =
                summary.SourceLabel == "已确认永久"
                    ? Color.FromArgb(226, 244, 234)
                    : Color.FromArgb(255, 249, 231);

            if (summary.Pid.ToString() == selectedPid)
            {
                selectedRowIndex = row;
            }
        }

        if (selectedRowIndex >= 0)
        {
            _persistentProcessGrid.ClearSelection();
            _persistentProcessGrid.Rows[selectedRowIndex].Selected = true;
        }

        RestoreFirstDisplayedRow(_persistentProcessGrid, firstDisplayedRow);
        _persistentProcessGrid.ResumeLayout();

        UpdatePersistentFileGrid();
    }

    private IEnumerable<PersistentProcessSummary> GetMergedPersistentSummaries()
    {
        var pids = _persistentByPid.Keys.Concat(_livePersistentByPid.Keys).Distinct().ToList();
        foreach (var pid in pids)
        {
            _persistentByPid.TryGetValue(pid, out var confirmed);
            _livePersistentByPid.TryGetValue(pid, out var live);

            if (confirmed is not null)
            {
                var merged = confirmed.Clone();
                if (live is not null)
                {
                    merged.TotalPersistentBytes = Math.Max(merged.TotalPersistentBytes, live.TotalPersistentBytes);
                    merged.TotalObservedWriteBytes = Math.Max(merged.TotalObservedWriteBytes, live.TotalObservedWriteBytes);
                    merged.LastSeen = confirmed.LastSeen > live.LastSeen ? confirmed.LastSeen : live.LastSeen;
                    merged.Files.AddRange(live.Files.Where(liveFile =>
                        confirmed.Files.All(confirmedFile => !string.Equals(confirmedFile.Path, liveFile.Path, StringComparison.OrdinalIgnoreCase))));
                }

                merged.SourceLabel = "已确认永久";
                yield return merged;
            }
            else if (live is not null)
            {
                var copy = live.Clone();
                copy.SourceLabel = "待确认";
                yield return copy;
            }
        }
    }

    private bool ShouldShowPersistentSummary(PersistentProcessSummary summary)
    {
        if (summary.SourceLabel == "已确认永久")
        {
            return true;
        }

        return _showRunningCandidates.Checked;
    }

    private void UpdatePersistentFileGrid()
    {
        var firstDisplayedRow = GetFirstDisplayedRow(_persistentFileGrid);
        _persistentFileGrid.SuspendLayout();
        _persistentFileGrid.Rows.Clear();
        if (_persistentProcessGrid.SelectedRows.Count == 0 ||
            _persistentProcessGrid.SelectedRows[0].Tag is not int pid)
        {
            _persistentFileGrid.ResumeLayout();
            return;
        }

        var summary = GetMergedPersistentSummaries()
            .Where(ShouldShowPersistentSummary)
            .FirstOrDefault(item => item.Pid == pid);
        if (summary is null)
        {
            _persistentFileGrid.ResumeLayout();
            return;
        }

        foreach (var file in summary.Files.OrderByDescending(item => item.SizeOnDisk))
        {
            _persistentFileGrid.Rows.Add(
                FormatLocalTime(file.FirstSeenUtc),
                FormatLocalTime(file.LastSeenUtc),
                FormatBytes(file.SizeOnDisk),
                FormatBytes(file.BytesWritten),
                file.Path,
                file.SourceSummary);
        }

        RestoreFirstDisplayedRow(_persistentFileGrid, firstDisplayedRow);
        _persistentFileGrid.ResumeLayout();
    }

    private void UpdateProcessGrid(IReadOnlyList<LiveProcessSnapshot> snapshot)
    {
        var selectedPid = _processGrid.SelectedRows.Count > 0 ? _processGrid.SelectedRows[0].Cells["Pid"].Value?.ToString() : null;
        var hadSelection = _processGrid.SelectedRows.Count > 0;
        var firstDisplayedRow = GetFirstDisplayedRow(_processGrid);

        _processGrid.SuspendLayout();
        _processGrid.Rows.Clear();
        var selectedRowIndex = -1;

        foreach (var item in snapshot)
        {
            var topFile = item.TopFiles.FirstOrDefault()?.Path ?? "";
            var row = _processGrid.Rows.Add(
                item.DisplayName,
                item.Pid,
                FormatBytes(item.RecentBytes),
                FormatBytes(item.TotalBytesWritten),
                item.FileCount,
                topFile);
            _processGrid.Rows[row].Tag = item.Pid;

            if (selectedPid is not null && item.Pid.ToString() == selectedPid)
            {
                selectedRowIndex = row;
            }
        }

        if (selectedRowIndex >= 0)
        {
            _processGrid.ClearSelection();
            _processGrid.Rows[selectedRowIndex].Selected = true;
        }
        else if (!hadSelection)
        {
            _processGrid.ClearSelection();
        }

        RestoreFirstDisplayedRow(_processGrid, firstDisplayedRow);
        _processGrid.ResumeLayout();
    }

    private void UpdateSelectedProcessFiles()
    {
        var firstDisplayedRow = GetFirstDisplayedRow(_fileGrid);
        _fileGrid.SuspendLayout();
        if (_processGrid.SelectedRows.Count == 0)
        {
            _fileGrid.Rows.Clear();
            _fileGrid.ResumeLayout();
            return;
        }

        if (_processGrid.SelectedRows[0].Tag is not int pid)
        {
            _fileGrid.Rows.Clear();
            _fileGrid.ResumeLayout();
            return;
        }

        var item = _latestProcesses.FirstOrDefault(process => process.Pid == pid);
        _fileGrid.Rows.Clear();
        if (item is null)
        {
            _fileGrid.ResumeLayout();
            return;
        }

        foreach (var file in item.TopFiles)
        {
            _fileGrid.Rows.Add(FormatBytes(file.BytesWritten), file.Path);
        }

        RestoreFirstDisplayedRow(_fileGrid, firstDisplayedRow);
        _fileGrid.ResumeLayout();
    }

    private static int GetFirstDisplayedRow(DataGridView grid)
    {
        try
        {
            return grid.Rows.Count > 0 ? grid.FirstDisplayedScrollingRowIndex : -1;
        }
        catch
        {
            return -1;
        }
    }

    private static void RestoreFirstDisplayedRow(DataGridView grid, int rowIndex)
    {
        try
        {
            if (rowIndex >= 0 && grid.Rows.Count > 0)
            {
                grid.FirstDisplayedScrollingRowIndex = Math.Min(rowIndex, grid.Rows.Count - 1);
            }
        }
        catch
        {
            // Grid may be hidden or not ready during a refresh tick.
        }
    }

    private static string FormatLocalTime(DateTime utc)
    {
        return utc.ToLocalTime().ToString("MM-dd HH:mm:ss");
    }

    private void UpdateDriveStats()
    {
        try
        {
            var drive = new DriveInfo(_options.DriveRoot);
            var used = drive.TotalSize - drive.AvailableFreeSpace;
            var percent = drive.TotalSize == 0 ? 0 : (int)Math.Round(used * 100.0 / drive.TotalSize);
            _driveBar.Value = Math.Clamp(percent, 0, 100);
            _freeLabel.Text = $"{FormatBytes(drive.AvailableFreeSpace)} 可用";
            _writeSpeedLabel.Text = $"{FormatBytes(_lastRecentBytes)} / {_options.ReportIntervalSeconds}s";
        }
        catch
        {
            _freeLabel.Text = "未知";
        }
    }

    private void AppendLog(string text)
    {
        _logBox.AppendText($"[{DateTime.Now:HH:mm:ss}] {text}{Environment.NewLine}");
    }

    private static string FormatBytes(long bytes) => CDriveWriteClassifier.FormatBytes(bytes);
}

enum CloseBehavior
{
    Ask,
    Exit,
    MinimizeToTray
}

sealed class CloseChoiceDialog : Form
{
    private readonly CheckBox _remember = new() { Text = "以后一直使用该选择", AutoSize = true, Location = new Point(22, 88) };

    public CloseChoiceDialog()
    {
        Text = "关闭监控";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = false;
        MaximizeBox = false;
        ClientSize = new Size(420, 150);
        Font = new Font("Microsoft YaHei UI", 9F);
        BackColor = Color.White;

        var label = new Label
        {
            Text = "关闭窗口时，你想怎么处理监控？",
            AutoSize = true,
            Location = new Point(22, 22),
            Font = new Font(Font.FontFamily, 10F, FontStyle.Bold)
        };
        var hint = new Label
        {
            Text = "最小化到托盘会继续检测 C 盘写入；直接退出会停止 ETW 监控。",
            AutoSize = true,
            ForeColor = Color.FromArgb(91, 103, 112),
            Location = new Point(22, 52)
        };
        var trayButton = new Button
        {
            Text = "最小化到托盘",
            DialogResult = DialogResult.OK,
            Location = new Point(170, 112),
            Size = new Size(112, 28)
        };
        trayButton.Click += (_, _) => SelectedBehavior = CloseBehavior.MinimizeToTray;

        var exitButton = new Button
        {
            Text = "直接退出",
            DialogResult = DialogResult.OK,
            Location = new Point(292, 112),
            Size = new Size(90, 28)
        };
        exitButton.Click += (_, _) => SelectedBehavior = CloseBehavior.Exit;

        var cancelButton = new Button
        {
            Text = "取消",
            DialogResult = DialogResult.Cancel,
            Location = new Point(70, 112),
            Size = new Size(90, 28)
        };

        Controls.Add(label);
        Controls.Add(hint);
        Controls.Add(_remember);
        Controls.Add(cancelButton);
        Controls.Add(trayButton);
        Controls.Add(exitButton);
        AcceptButton = trayButton;
        CancelButton = cancelButton;
    }

    public CloseBehavior SelectedBehavior { get; private set; } = CloseBehavior.MinimizeToTray;
    public bool RememberChoice => _remember.Checked;
}

sealed class AppSettings
{
    private static readonly string SettingsPath = Path.Combine(Environment.CurrentDirectory, "settings.txt");

    public CloseBehavior CloseBehavior { get; set; } = CloseBehavior.Ask;

    public static AppSettings Load()
    {
        try
        {
            if (!File.Exists(SettingsPath))
            {
                return new AppSettings();
            }

            var text = File.ReadAllText(SettingsPath, Encoding.UTF8).Trim();
            return Enum.TryParse<CloseBehavior>(text, ignoreCase: true, out var behavior)
                ? new AppSettings { CloseBehavior = behavior }
                : new AppSettings();
        }
        catch
        {
            return new AppSettings();
        }
    }

    public void Save()
    {
        Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
        File.WriteAllText(SettingsPath, CloseBehavior.ToString(), Encoding.UTF8);
    }
}

sealed class EtwMonitor : IDisposable
{
    private readonly MonitorOptions _options;
    private readonly CDriveWriteClassifier _classifier;
    private readonly ReportLog _reportLog;
    private readonly Action<IReadOnlyList<LiveProcessSnapshot>> _onLiveSnapshot;
    private readonly Action<ExitedProcessResult> _onExitResult;
    private readonly TraceEventSession _session;
    private readonly CancellationTokenSource _stop = new();
    private readonly System.Threading.Timer _timer;
    private Task? _processingTask;
    private bool _handlersRegistered;

    public EtwMonitor(
        MonitorOptions options,
        CDriveWriteClassifier classifier,
        ReportLog reportLog,
        Action<IReadOnlyList<LiveProcessSnapshot>> onLiveSnapshot,
        Action<ExitedProcessResult> onExitResult)
    {
        _options = options;
        _classifier = classifier;
        _reportLog = reportLog;
        _onLiveSnapshot = onLiveSnapshot;
        _onExitResult = onExitResult;

        var sessionName = "CDriveWriteMonitor-" + Environment.ProcessId;
        _session = new TraceEventSession(sessionName)
        {
            StopOnDispose = true
        };

        _timer = new System.Threading.Timer(
            _ => EmitLiveSnapshot(),
            null,
            Timeout.InfiniteTimeSpan,
            Timeout.InfiniteTimeSpan);
    }

    public void Start()
    {
        var keywords =
            KernelTraceEventParser.Keywords.FileIO |
            KernelTraceEventParser.Keywords.FileIOInit |
            KernelTraceEventParser.Keywords.Process;

        _session.EnableKernelProvider(keywords);
        RegisterEventHandlers();
        _classifier.SeedRunningProcesses();
        _timer.Change(
            TimeSpan.FromSeconds(_options.ReportIntervalSeconds),
            TimeSpan.FromSeconds(_options.ReportIntervalSeconds));

        _processingTask = Task.Run(() =>
        {
            try
            {
                _session.Source.Process();
            }
            catch when (_stop.IsCancellationRequested)
            {
                // Normal shutdown.
            }
        });
    }

    public void Stop()
    {
        if (_stop.IsCancellationRequested)
        {
            return;
        }

        _stop.Cancel();
        _timer.Change(Timeout.InfiniteTimeSpan, Timeout.InfiniteTimeSpan);
        _session.Stop();
    }

    private void EmitLiveSnapshot()
    {
        var snapshot = _classifier.GetLiveSummary();
        _reportLog.WriteLiveSnapshot(snapshot);
        _onLiveSnapshot(snapshot);
    }

    private void RegisterEventHandlers()
    {
        if (_handlersRegistered)
        {
            return;
        }

        _handlersRegistered = true;

        _session.Source.Kernel.ProcessStartGroup += data =>
            _classifier.NoteProcessStart(data.ProcessID, data.ImageFileName, data.CommandLine, data.TimeStamp);

        _session.Source.Kernel.ProcessEndGroup += data =>
            _ = _classifier.NoteProcessExitAsync(data.ProcessID, data.TimeStamp, _reportLog, _onExitResult, _stop.Token);

        _session.Source.Kernel.FileIORead += data =>
            _classifier.NoteRead(data.ProcessID, data.ProcessName, data.FileName, data.IoSize, data.TimeStamp);

        _session.Source.Kernel.FileIOWrite += data =>
            _classifier.NoteWrite(data.ProcessID, data.ProcessName, data.FileName, data.IoSize, data.TimeStamp);

        _session.Source.Kernel.FileIOFileCreate += data =>
            _classifier.NotePathTouch(data.ProcessID, data.ProcessName, data.FileName, data.TimeStamp, "create");

        _session.Source.Kernel.FileIOFileDelete += data =>
            _classifier.NotePathRemoved(data.ProcessID, data.ProcessName, data.FileName, data.TimeStamp, "delete");

        _session.Source.Kernel.FileIODelete += data =>
            _classifier.NotePathRemoved(data.ProcessID, data.ProcessName, data.FileName, data.TimeStamp, "delete-info");

        _session.Source.Kernel.FileIORename += data =>
            _classifier.NotePathRemoved(data.ProcessID, data.ProcessName, data.FileName, data.TimeStamp, "rename");
    }

    public void Dispose()
    {
        Stop();
        _processingTask?.Wait(TimeSpan.FromSeconds(5));
        _timer.Dispose();
        _stop.Dispose();
        _session.Dispose();
    }
}

sealed class CDriveWriteClassifier
{
    private readonly MonitorOptions _options;
    private readonly DrivePathMapper _pathMapper;
    private readonly ConcurrentDictionary<int, ProcessActivity> _activities = new();
    private readonly ConcurrentDictionary<int, long> _lastReportedBytes = new();
    private readonly ConcurrentDictionary<string, PathOwner> _pathOwners = new(StringComparer.OrdinalIgnoreCase);

    public CDriveWriteClassifier(MonitorOptions options)
    {
        _options = options;
        _pathMapper = new DrivePathMapper();
    }

    public void SeedRunningProcesses()
    {
        foreach (var process in Process.GetProcesses())
        {
            try
            {
                var activity = _activities.GetOrAdd(process.Id, pid => new ProcessActivity(pid));
                lock (activity.Gate)
                {
                    activity.Name = process.ProcessName;
                    activity.FirstSeenUtc = DateTime.UtcNow;
                }
            }
            catch
            {
                // Some protected/system processes cannot be queried. ETW events will still carry a process name later.
            }
            finally
            {
                process.Dispose();
            }
        }
    }

    public void NoteProcessStart(int pid, string? imageFileName, string? commandLine, DateTime timestamp)
    {
        var activity = _activities.AddOrUpdate(pid, _ => new ProcessActivity(pid), (_, current) =>
        {
            lock (current.Gate)
            {
                return current.HasExited ? new ProcessActivity(pid) : current;
            }
        });

        lock (activity.Gate)
        {
            activity.Name = FriendlyName(pid, imageFileName, activity.Name);
            activity.CommandLine = string.IsNullOrWhiteSpace(commandLine) ? activity.CommandLine : commandLine;
            activity.FirstSeenUtc = timestamp.ToUniversalTime();
            activity.LastSeenUtc = timestamp.ToUniversalTime();
            activity.HasExited = false;
        }
    }

    public void NoteRead(int pid, string? processName, string? rawPath, int ioSize, DateTime timestamp)
    {
        if (ioSize <= 0)
        {
            return;
        }

        var path = NormalizeAnyPath(rawPath);
        if (path is null)
        {
            return;
        }

        var activity = GetActivity(pid, processName, timestamp);
        lock (activity.Gate)
        {
            activity.LastSeenUtc = timestamp.ToUniversalTime();
            activity.RecentReads.Add(new SourceCandidate(path, ioSize, timestamp.ToUniversalTime()));
            PruneRecentReads(activity, timestamp.ToUniversalTime());
        }
    }

    public void NoteWrite(int pid, string? processName, string? rawPath, int ioSize, DateTime timestamp)
    {
        if (ioSize <= 0)
        {
            return;
        }

        var path = NormalizeCDrivePath(rawPath);
        if (path is null)
        {
            return;
        }

        var owner = ResolveWriteOwner(pid, processName, path, timestamp.ToUniversalTime());
        var activity = GetActivity(owner.Pid, owner.ProcessName, timestamp);
        lock (activity.Gate)
        {
            PruneRecentReads(activity, timestamp.ToUniversalTime());
            activity.BytesWritten += ioSize;
            activity.WriteEvents++;
            activity.LastSeenUtc = timestamp.ToUniversalTime();

            var file = activity.Files.GetValueOrDefault(path);
            if (file is null)
            {
                file = new FileActivity(path, timestamp.ToUniversalTime());
                activity.Files[path] = file;
            }

            file.BytesWritten += ioSize;
            file.WriteEvents++;
            file.LastSeenUtc = timestamp.ToUniversalTime();
            file.WasRemoved = false;
            AddSourceCandidates(file, activity, path);
            AddInferredSourceCandidates(file, path, timestamp.ToUniversalTime());
        }
    }

    public void NotePathTouch(int pid, string? processName, string? rawPath, DateTime timestamp, string reason)
    {
        var path = NormalizeCDrivePath(rawPath);
        if (path is null)
        {
            return;
        }

        var activity = GetActivity(pid, processName, timestamp);
        lock (activity.Gate)
        {
            activity.LastSeenUtc = timestamp.ToUniversalTime();
            activity.TouchedPaths++;
            var file = activity.Files.GetValueOrDefault(path);
            if (file is null)
            {
                file = new FileActivity(path, timestamp.ToUniversalTime()) { LastAction = reason };
                activity.Files[path] = file;
            }

            AddSourceCandidates(file, activity, path);
            AddInferredSourceCandidates(file, path, timestamp.ToUniversalTime());
            RememberPathOwner(path, pid, processName, timestamp.ToUniversalTime());
        }
    }

    public void NotePathRemoved(int pid, string? processName, string? rawPath, DateTime timestamp, string reason)
    {
        var path = NormalizeCDrivePath(rawPath);
        if (path is null)
        {
            return;
        }

        var activity = GetActivity(pid, processName, timestamp);
        lock (activity.Gate)
        {
            activity.LastSeenUtc = timestamp.ToUniversalTime();
            activity.RemovedPaths++;
            var file = activity.Files.GetValueOrDefault(path);
            if (file is null)
            {
                file = new FileActivity(path, timestamp.ToUniversalTime());
                activity.Files[path] = file;
            }

            file.LastSeenUtc = timestamp.ToUniversalTime();
            file.WasRemoved = true;
            file.LastAction = reason;
        }
    }

    public async Task NoteProcessExitAsync(
        int pid,
        DateTime timestamp,
        ReportLog reportLog,
        Action<ExitedProcessResult> onExitResult,
        CancellationToken token)
    {
        if (!_activities.TryGetValue(pid, out var activity))
        {
            return;
        }

        lock (activity.Gate)
        {
            activity.HasExited = true;
            activity.ExitUtc = timestamp.ToUniversalTime();
        }

        try
        {
            await Task.Delay(TimeSpan.FromSeconds(_options.SettleSeconds), token);
        }
        catch (OperationCanceledException)
        {
            return;
        }

        var result = ClassifyExitedProcess(activity);
        if (result is null || result.TotalBytesWritten == 0)
        {
            return;
        }

        reportLog.WriteExitResult(result);
        onExitResult(result);
    }

    public IReadOnlyList<LiveProcessSnapshot> GetLiveSummary()
    {
        var snapshot = _activities.Values
            .Select(CreateLiveSnapshot)
            .Where(item => item.TotalBytesWritten > 0)
            .Select(item =>
            {
                var previous = _lastReportedBytes.GetOrAdd(item.Pid, 0);
                item.RecentBytes = Math.Max(0, item.TotalBytesWritten - previous);
                return item;
            })
            .OrderByDescending(item => item.RecentBytes)
            .ThenByDescending(item => item.TotalBytesWritten)
            .Take(_options.TopProcesses)
            .ToList();

        foreach (var item in snapshot)
        {
            _lastReportedBytes[item.Pid] = item.TotalBytesWritten;
        }

        return snapshot;
    }

    public IReadOnlyList<PersistentProcessSummary> GetLivePersistentCandidates()
    {
        var results = new List<PersistentProcessSummary>();

        foreach (var activity in _activities.Values.Where(item => item.BytesWritten > 0))
        {
            ProcessSnapshot snapshot;
            lock (activity.Gate)
            {
                snapshot = activity.ToSnapshot();
            }

            var files = snapshot.Files
                .Where(file => file.BytesWritten > 0)
                .OrderByDescending(file => file.BytesWritten)
                .Take(200)
                .Select(file =>
                {
                    var size = SafeGetExistingFileSize(file.Path);
                    return size > 0
                        ? new FileExitResult(file.Path, file.BytesWritten, size, file.FirstSeenUtc, file.LastSeenUtc, file.Sources)
                        : null;
                })
                .Where(file => file is not null)
                .Cast<FileExitResult>()
                .OrderByDescending(file => file.SizeOnDisk)
                .ToList();

            if (files.Count == 0)
            {
                continue;
            }

            var summary = new PersistentProcessSummary(snapshot.Pid, snapshot.DisplayName)
            {
                SourceLabel = "待确认",
                TotalPersistentBytes = files.Sum(file => file.SizeOnDisk),
                TotalObservedWriteBytes = snapshot.TotalBytesWritten,
                LastSeen = DateTime.Now
            };
            summary.Files.AddRange(files);
            results.Add(summary);
        }

        return results
            .OrderByDescending(item => item.TotalPersistentBytes)
            .Take(_options.TopProcesses)
            .ToList();
    }

    private string? NormalizeCDrivePath(string? rawPath)
    {
        var normalized = NormalizeAnyPath(rawPath);
        if (string.IsNullOrWhiteSpace(normalized))
        {
            return null;
        }

        return normalized.StartsWith(_options.DriveRoot, StringComparison.OrdinalIgnoreCase) ? normalized : null;
    }

    private string? NormalizeAnyPath(string? rawPath)
    {
        var normalized = _pathMapper.ToDosPath(rawPath);
        if (string.IsNullOrWhiteSpace(normalized))
        {
            return null;
        }

        normalized = normalized.Trim();
        if (normalized.StartsWith(@"\\?\", StringComparison.Ordinal))
        {
            normalized = normalized[4..];
        }

        if (normalized.StartsWith(@"\??\", StringComparison.Ordinal))
        {
            normalized = normalized[4..];
        }

        if (normalized.StartsWith(@"\Device\", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        return normalized.Contains('\\') ? normalized : null;
    }

    private void RememberPathOwner(string path, int pid, string? processName, DateTime timestampUtc)
    {
        if (pid == 4 || string.Equals(processName, "System", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        _pathOwners[path] = new PathOwner(pid, FriendlyName(pid, processName, null), timestampUtc);
    }

    private PathOwner ResolveWriteOwner(int pid, string? processName, string path, DateTime timestampUtc)
    {
        if (pid == 4 || string.Equals(processName, "System", StringComparison.OrdinalIgnoreCase))
        {
            if (_pathOwners.TryGetValue(path, out var owner) &&
                timestampUtc - owner.LastSeenUtc <= TimeSpan.FromMinutes(2))
            {
                return owner;
            }

            var inferred = TryInferOwnerFromRecentReads(path, timestampUtc);
            if (inferred is not null)
            {
                _pathOwners[path] = inferred;
                return inferred;
            }
        }

        return new PathOwner(pid, FriendlyName(pid, processName, null), timestampUtc);
    }

    private PathOwner? TryInferOwnerFromRecentReads(string targetPath, DateTime timestampUtc)
    {
        var targetName = Path.GetFileName(targetPath);
        if (string.IsNullOrWhiteSpace(targetName))
        {
            return null;
        }

        PathOwner? bestOwner = null;
        long bestBytes = 0;
        DateTime bestSeen = DateTime.MinValue;

        foreach (var activity in _activities.Values)
        {
            if (activity.Pid == 4)
            {
                continue;
            }

            List<SourceCandidate> reads;
            string processName;
            lock (activity.Gate)
            {
                processName = activity.DisplayName;
                reads = activity.RecentReads
                    .Where(read =>
                        timestampUtc - read.LastSeenUtc <= TimeSpan.FromMinutes(2) &&
                        !read.Path.StartsWith(_options.DriveRoot, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(Path.GetFileName(read.Path), targetName, StringComparison.OrdinalIgnoreCase))
                    .ToList();
            }

            if (reads.Count == 0)
            {
                continue;
            }

            var bytes = reads.Sum(read => read.BytesRead);
            var lastSeen = reads.Max(read => read.LastSeenUtc);
            if (bytes > bestBytes || (bytes == bestBytes && lastSeen > bestSeen))
            {
                bestBytes = bytes;
                bestSeen = lastSeen;
                bestOwner = new PathOwner(activity.Pid, processName, lastSeen);
            }
        }

        return bestOwner;
    }

    private static void PruneRecentReads(ProcessActivity activity, DateTime nowUtc)
    {
        activity.RecentReads.RemoveAll(read => nowUtc - read.LastSeenUtc > TimeSpan.FromMinutes(2));
        if (activity.RecentReads.Count > 500)
        {
            activity.RecentReads.RemoveRange(0, activity.RecentReads.Count - 500);
        }
    }

    private static void AddSourceCandidates(FileActivity file, ProcessActivity activity, string targetPath)
    {
        foreach (var source in activity.RecentReads
            .Where(read => !string.Equals(read.Path, targetPath, StringComparison.OrdinalIgnoreCase))
            .GroupBy(read => read.Path, StringComparer.OrdinalIgnoreCase)
            .Select(group => new SourceCandidate(
                group.Key,
                group.Sum(item => item.BytesRead),
                group.Max(item => item.LastSeenUtc)))
            .OrderByDescending(item => item.LastSeenUtc)
            .ThenByDescending(item => item.BytesRead)
            .Take(5))
        {
            var existing = file.PossibleSources.FirstOrDefault(item =>
                string.Equals(item.Path, source.Path, StringComparison.OrdinalIgnoreCase));
            if (existing is null)
            {
                file.PossibleSources.Add(source);
            }
            else
            {
                file.PossibleSources.Remove(existing);
                file.PossibleSources.Add(new SourceCandidate(
                    existing.Path,
                    existing.BytesRead + source.BytesRead,
                    existing.LastSeenUtc > source.LastSeenUtc ? existing.LastSeenUtc : source.LastSeenUtc));
            }
        }

        file.PossibleSources.Sort((left, right) => right.LastSeenUtc.CompareTo(left.LastSeenUtc));
        if (file.PossibleSources.Count > 5)
        {
            file.PossibleSources.RemoveRange(5, file.PossibleSources.Count - 5);
        }
    }

    private void AddInferredSourceCandidates(FileActivity file, string targetPath, DateTime timestampUtc)
    {
        if (file.PossibleSources.Count > 0)
        {
            return;
        }

        var targetName = Path.GetFileName(targetPath);
        if (string.IsNullOrWhiteSpace(targetName))
        {
            return;
        }

        var candidates = new List<SourceCandidate>();
        foreach (var activity in _activities.Values)
        {
            lock (activity.Gate)
            {
                candidates.AddRange(activity.RecentReads.Where(read =>
                    timestampUtc - read.LastSeenUtc <= TimeSpan.FromMinutes(2) &&
                    !string.Equals(read.Path, targetPath, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(Path.GetFileName(read.Path), targetName, StringComparison.OrdinalIgnoreCase)));
            }
        }

        foreach (var source in candidates
            .GroupBy(read => read.Path, StringComparer.OrdinalIgnoreCase)
            .Select(group => new SourceCandidate(
                group.Key,
                group.Sum(item => item.BytesRead),
                group.Max(item => item.LastSeenUtc)))
            .OrderByDescending(item => item.BytesRead)
            .ThenByDescending(item => item.LastSeenUtc)
            .Take(3))
        {
            file.PossibleSources.Add(source);
        }
    }

    private ProcessActivity GetActivity(int pid, string? processName, DateTime timestamp)
    {
        var activity = _activities.GetOrAdd(pid, id => new ProcessActivity(id));
        lock (activity.Gate)
        {
            activity.Name = FriendlyName(pid, processName, activity.Name);
            activity.FirstSeenUtc ??= timestamp.ToUniversalTime();
            activity.LastSeenUtc = timestamp.ToUniversalTime();
        }

        return activity;
    }

    private ExitedProcessResult? ClassifyExitedProcess(ProcessActivity activity)
    {
        ProcessSnapshot snapshot;
        lock (activity.Gate)
        {
            snapshot = activity.ToSnapshot();
        }

        if (snapshot.TotalBytesWritten == 0)
        {
            return null;
        }

        var persistent = new List<FileExitResult>();
        long temporaryByWrites = 0;

        foreach (var file in snapshot.Files)
        {
            var size = SafeGetExistingFileSize(file.Path);
            if (size > 0)
            {
                persistent.Add(new FileExitResult(file.Path, file.BytesWritten, size, file.FirstSeenUtc, file.LastSeenUtc, file.Sources));
            }
            else
            {
                temporaryByWrites += file.BytesWritten;
            }
        }

        return new ExitedProcessResult(
            snapshot.Pid,
            snapshot.DisplayName,
            snapshot.CommandLine,
            snapshot.TotalBytesWritten,
            snapshot.Files.Count,
            temporaryByWrites,
            persistent.Sum(item => item.SizeOnDisk),
            persistent.OrderByDescending(item => item.SizeOnDisk).ToList());
    }

    private LiveProcessSnapshot CreateLiveSnapshot(ProcessActivity activity)
    {
        lock (activity.Gate)
        {
            return new LiveProcessSnapshot(
                activity.Pid,
                activity.DisplayName,
                activity.BytesWritten,
                activity.Files.Count,
                activity.Files.Values
                    .OrderByDescending(file => file.BytesWritten)
                    .Take(_options.TopFilesLive)
                    .Select(file => new FileWriteSnapshot(file.Path, file.BytesWritten, file.FirstSeenUtc, file.LastSeenUtc, file.Sources))
                    .ToList());
        }
    }

    private static long SafeGetExistingFileSize(string path)
    {
        foreach (var candidate in EnumeratePathCandidates(path))
        {
            try
            {
                var info = new FileInfo(candidate);
                if (info.Exists)
                {
                    return info.Length;
                }
            }
            catch
            {
                // Ignore inaccessible paths and keep trying simpler candidates.
            }
        }

        return 0;
    }

    private static IEnumerable<string> EnumeratePathCandidates(string path)
    {
        yield return path;

        var rootLength = Path.GetPathRoot(path)?.Length ?? 0;
        var streamSeparator = path.IndexOf(':', rootLength);
        if (streamSeparator > 0)
        {
            yield return path[..streamSeparator];
        }
    }

    private static string FriendlyName(int pid, string? proposed, string? fallback)
    {
        if (!string.IsNullOrWhiteSpace(proposed))
        {
            return proposed;
        }

        if (!string.IsNullOrWhiteSpace(fallback))
        {
            return fallback;
        }

        try
        {
            using var process = Process.GetProcessById(pid);
            return process.ProcessName;
        }
        catch
        {
            return "unknown";
        }
    }

    private static string? TryGetCommandLine(int pid)
    {
        try
        {
            using var searcher = new System.Management.ManagementObjectSearcher(
                "SELECT CommandLine FROM Win32_Process WHERE ProcessId = " + pid);
            foreach (var obj in searcher.Get())
            {
                return obj["CommandLine"]?.ToString();
            }
        }
        catch
        {
            return null;
        }

        return null;
    }

    public static string FormatBytes(long bytes)
    {
        string[] units = ["B", "KB", "MB", "GB", "TB"];
        var value = (double)Math.Max(0, bytes);
        var unit = 0;
        while (value >= 1024 && unit < units.Length - 1)
        {
            value /= 1024;
            unit++;
        }

        return unit == 0 ? $"{value:0} {units[unit]}" : $"{value:0.0} {units[unit]}";
    }
}

sealed class DrivePathMapper
{
    private readonly Dictionary<string, string> _deviceToDrive = new(StringComparer.OrdinalIgnoreCase);

    public DrivePathMapper()
    {
        foreach (var drive in DriveInfo.GetDrives())
        {
            var driveName = drive.Name.TrimEnd('\\');
            var target = QueryDosDeviceTarget(driveName);
            if (!string.IsNullOrWhiteSpace(target))
            {
                _deviceToDrive[target] = driveName;
            }
        }
    }

    public string? ToDosPath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return null;
        }

        foreach (var mapping in _deviceToDrive.OrderByDescending(item => item.Key.Length))
        {
            if (path.StartsWith(mapping.Key, StringComparison.OrdinalIgnoreCase))
            {
                return mapping.Value + path[mapping.Key.Length..];
            }
        }

        return path;
    }

    private static string? QueryDosDeviceTarget(string driveName)
    {
        var buffer = new StringBuilder(512);
        var result = QueryDosDevice(driveName, buffer, buffer.Capacity);
        return result == 0 ? null : buffer.ToString();
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint QueryDosDevice(string lpDeviceName, StringBuilder lpTargetPath, int ucchMax);
}

sealed class ReportLog : IDisposable
{
    private readonly StreamWriter _exitWriter;
    private readonly StreamWriter? _liveWriter;
    private readonly object _gate = new();

    private ReportLog(StreamWriter exitWriter, StreamWriter? liveWriter, string exitPath, string? livePath)
    {
        _exitWriter = exitWriter;
        _liveWriter = liveWriter;
        ExitPath = exitPath;
        LivePath = livePath ?? "";
    }

    public string ExitPath { get; }
    public string LivePath { get; }

    public static ReportLog Open(MonitorOptions options)
    {
        var reportDirectory = options.ReportDirectory;
        Directory.CreateDirectory(reportDirectory);
        CleanupOldReports(reportDirectory, options.ReportRetentionDays, options.ReportMaxMB);

        var stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss");
        var exitPath = Path.Combine(reportDirectory, $"process-exit-{stamp}.csv");
        var livePath = options.WriteLiveCsv ? Path.Combine(reportDirectory, $"live-top-{stamp}.csv") : "";

        var utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);
        var exitWriter = new StreamWriter(exitPath, append: false, utf8) { AutoFlush = true };
        StreamWriter? liveWriter = options.WriteLiveCsv ? new StreamWriter(livePath, append: false, utf8) { AutoFlush = true } : null;

        exitWriter.WriteLine("time,pid,process,total_written,temporary_write_bytes,persistent_bytes_on_disk,file_count,command_line,top_persistent_files");
        liveWriter?.WriteLine("time,pid,process,recent_written,total_written,top_files");

        return new ReportLog(exitWriter, liveWriter, exitPath, livePath);
    }

    public void WriteExitResult(ExitedProcessResult result)
    {
        lock (_gate)
        {
            _exitWriter.WriteLine(string.Join(",",
                Csv(DateTime.Now.ToString("s")),
                result.Pid,
                Csv(result.DisplayName),
                result.TotalBytesWritten,
                result.TemporaryBytesByWrites,
                result.PersistentBytesOnDisk,
                result.FileCount,
                Csv(result.CommandLine ?? ""),
                Csv(string.Join(" | ", result.TopPersistentFiles.Take(10).Select(file =>
                    $"{file.SizeOnDisk}:{file.LastSeenUtc.ToLocalTime():yyyy-MM-dd HH:mm:ss}:{file.Path}")))));
        }
    }

    public void WriteLiveSnapshot(IReadOnlyList<LiveProcessSnapshot> items)
    {
        if (_liveWriter is null)
        {
            return;
        }

        lock (_gate)
        {
            foreach (var item in items.Where(item => item.RecentBytes > 0))
            {
                _liveWriter.WriteLine(string.Join(",",
                    Csv(DateTime.Now.ToString("s")),
                    item.Pid,
                    Csv(item.DisplayName),
                    item.RecentBytes,
                    item.TotalBytesWritten,
                    Csv(string.Join(" | ", item.TopFiles.Select(file => $"{file.BytesWritten}:{file.Path}")))));
            }
        }
    }

    public void Dispose()
    {
        _exitWriter.Dispose();
        _liveWriter?.Dispose();
    }

    private static void CleanupOldReports(string reportDirectory, int retentionDays, int maxMB)
    {
        try
        {
            var now = DateTime.Now;
            var files = Directory.GetFiles(reportDirectory, "*.csv")
                .Select(path => new FileInfo(path))
                .Where(file => file.Exists)
                .OrderByDescending(file => file.LastWriteTime)
                .ToList();

            foreach (var file in files.Where(file => retentionDays > 0 && now - file.LastWriteTime > TimeSpan.FromDays(retentionDays)))
            {
                TryDelete(file);
            }

            files = Directory.GetFiles(reportDirectory, "*.csv")
                .Select(path => new FileInfo(path))
                .Where(file => file.Exists)
                .OrderByDescending(file => file.LastWriteTime)
                .ToList();

            var maxBytes = maxMB <= 0 ? 0 : maxMB * 1024L * 1024L;
            var total = files.Sum(file => file.Length);
            foreach (var file in files.OrderBy(file => file.LastWriteTime))
            {
                if (maxBytes == 0 || total <= maxBytes)
                {
                    break;
                }

                var length = file.Length;
                if (TryDelete(file))
                {
                    total -= length;
                }
            }
        }
        catch
        {
            // Cleanup is best-effort; monitoring should still start if report pruning fails.
        }
    }

    private static bool TryDelete(FileInfo file)
    {
        try
        {
            file.Delete();
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static string Csv(string value)
    {
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }
}

sealed record MonitorOptions
{
    public string DriveRoot { get; private init; } = @"C:\";
    public int ReportIntervalSeconds { get; private init; } = 1;
    public int SettleSeconds { get; private init; } = 10;
    public int TopProcesses { get; private init; } = 20;
    public int TopFilesLive { get; private init; } = 12;
    public string ReportDirectory { get; private init; } = Path.Combine(AppContext.BaseDirectory, "reports");
    public bool WriteLiveCsv { get; private init; }
    public int ReportRetentionDays { get; private init; } = 7;
    public int ReportMaxMB { get; private init; } = 50;
    public bool ConsoleMode { get; private init; }
    public bool SelfTest { get; private init; }
    public bool ShowHelp { get; private init; }

    public static MonitorOptions Parse(string[] args)
    {
        var options = new MonitorOptions();

        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            string NextValue()
            {
                if (i + 1 >= args.Length)
                {
                    throw new ArgumentException($"参数 {arg} 缺少值。");
                }

                return args[++i];
            }

            options = arg switch
            {
                "--help" or "-h" => options with { ShowHelp = true },
                "--self-test" => options with { SelfTest = true },
                "--console" => options with { ConsoleMode = true },
                "--drive" => options with { DriveRoot = NormalizeDriveRoot(NextValue()) },
                "--interval" => options with { ReportIntervalSeconds = Math.Max(1, int.Parse(NextValue())) },
                "--settle" => options with { SettleSeconds = Math.Max(1, int.Parse(NextValue())) },
                "--top" => options with { TopProcesses = Math.Max(1, int.Parse(NextValue())) },
                "--reports" => options with { ReportDirectory = Path.GetFullPath(NextValue()) },
                "--live-csv" => options with { WriteLiveCsv = true },
                "--report-days" => options with { ReportRetentionDays = Math.Max(0, int.Parse(NextValue())) },
                "--report-max-mb" => options with { ReportMaxMB = Math.Max(0, int.Parse(NextValue())) },
                _ => throw new ArgumentException("未知参数：" + arg)
            };
        }

        return options;
    }

    public static void PrintHelp()
    {
        Console.WriteLine("""
        C 盘写入监控

        用法：
          dotnet run -c Release -- [选项]

        默认启动可视化面板。常用选项：
          --console              使用命令行实时榜
          --drive C:              监控盘符，默认 C:
          --interval 1            实时榜刷新秒数，默认 1
          --settle 10             进程退出后等待多少秒再判断临时/永久，默认 10
          --top 20                实时榜显示多少个进程，默认 20
          --reports D:\path       CSV 报告目录，默认程序输出目录下 reports
          --live-csv              写入实时榜 CSV，默认关闭以避免长期占空间
          --report-days 7         报告保留天数，默认 7；0 表示不按天数清理
          --report-max-mb 50      报告目录 CSV 总大小上限，默认 50MB；0 表示不按大小清理
          --self-test             不启用 ETW，只跑内部格式/路径测试
        """);
    }

    private static string NormalizeDriveRoot(string value)
    {
        var drive = value.Trim().TrimEnd('\\');
        if (drive.Length == 1)
        {
            drive += ":";
        }

        if (!drive.EndsWith(':'))
        {
            throw new ArgumentException("盘符格式应类似 C: 或 C");
        }

        return drive + "\\";
    }
}

sealed class ProcessActivity(int pid)
{
    public object Gate { get; } = new();
    public int Pid { get; } = pid;
    public string Name { get; set; } = "unknown";
    public string? CommandLine { get; set; }
    public DateTime? FirstSeenUtc { get; set; }
    public DateTime? LastSeenUtc { get; set; }
    public DateTime? ExitUtc { get; set; }
    public bool HasExited { get; set; }
    public long BytesWritten { get; set; }
    public int WriteEvents { get; set; }
    public int TouchedPaths { get; set; }
    public int RemovedPaths { get; set; }
    public Dictionary<string, FileActivity> Files { get; } = new(StringComparer.OrdinalIgnoreCase);
    public List<SourceCandidate> RecentReads { get; } = [];
    public string DisplayName => Name;

    public ProcessSnapshot ToSnapshot()
    {
        return new ProcessSnapshot(
            Pid,
            DisplayName,
            CommandLine,
            BytesWritten,
            Files.Values
                .Select(file => new FileWriteSnapshot(file.Path, file.BytesWritten, file.FirstSeenUtc, file.LastSeenUtc, file.Sources))
                .ToList());
    }
}

sealed class FileActivity(string path, DateTime firstSeenUtc)
{
    public string Path { get; } = path;
    public DateTime FirstSeenUtc { get; } = firstSeenUtc;
    public DateTime LastSeenUtc { get; set; } = firstSeenUtc;
    public long BytesWritten { get; set; }
    public int WriteEvents { get; set; }
    public bool WasRemoved { get; set; }
    public string LastAction { get; set; } = "write";
    public List<SourceCandidate> PossibleSources { get; } = [];
    public IReadOnlyList<SourceCandidate> Sources => PossibleSources.ToList();
}

sealed record ProcessSnapshot(
    int Pid,
    string DisplayName,
    string? CommandLine,
    long TotalBytesWritten,
    IReadOnlyList<FileWriteSnapshot> Files);

sealed record LiveProcessSnapshot(
    int Pid,
    string DisplayName,
    long TotalBytesWritten,
    int FileCount,
    IReadOnlyList<FileWriteSnapshot> TopFiles)
{
    public long RecentBytes { get; set; }
}

sealed record FileWriteSnapshot(string Path, long BytesWritten, DateTime FirstSeenUtc, DateTime LastSeenUtc, IReadOnlyList<SourceCandidate> Sources)
{
    public string SourceSummary => SourceCandidate.FormatSources(Sources);
}

sealed record FileExitResult(string Path, long BytesWritten, long SizeOnDisk, DateTime FirstSeenUtc, DateTime LastSeenUtc, IReadOnlyList<SourceCandidate> Sources)
{
    public string SourceSummary => SourceCandidate.FormatSources(Sources);
}

sealed record SourceCandidate(string Path, long BytesRead, DateTime LastSeenUtc)
{
    public static string FormatSources(IReadOnlyList<SourceCandidate> sources)
    {
        if (sources.Count == 0)
        {
            return "";
        }

        return string.Join(" | ", sources
            .OrderByDescending(item => item.LastSeenUtc)
            .ThenByDescending(item => item.BytesRead)
            .Take(3)
            .Select(item => item.Path));
    }
}

sealed record PathOwner(int Pid, string ProcessName, DateTime LastSeenUtc);

sealed record ExitedProcessResult(
    int Pid,
    string DisplayName,
    string? CommandLine,
    long TotalBytesWritten,
    int FileCount,
    long TemporaryBytesByWrites,
    long PersistentBytesOnDisk,
    IReadOnlyList<FileExitResult> TopPersistentFiles);

sealed class PersistentProcessSummary(int pid, string processName)
{
    public int Pid { get; } = pid;
    public string ProcessName { get; set; } = processName;
    public string SourceLabel { get; set; } = "已确认永久";
    public long TotalPersistentBytes { get; set; }
    public long TotalObservedWriteBytes { get; set; }
    public DateTime LastSeen { get; set; }
    public List<FileExitResult> Files { get; } = [];

    public PersistentProcessSummary Clone()
    {
        var clone = new PersistentProcessSummary(Pid, ProcessName)
        {
            SourceLabel = SourceLabel,
            TotalPersistentBytes = TotalPersistentBytes,
            TotalObservedWriteBytes = TotalObservedWriteBytes,
            LastSeen = LastSeen
        };
        clone.Files.AddRange(Files);
        return clone;
    }
}

static class ConsoleRenderer
{
    private static readonly object ConsoleLock = new();

    public static void PrintLiveSummary(MonitorOptions options, IReadOnlyList<LiveProcessSnapshot> snapshot)
    {
        lock (ConsoleLock)
        {
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] C 盘实时写入榜 Top {options.TopProcesses}，剩余空间：{GetDriveFreeSpace(options.DriveRoot)}");
            if (snapshot.Count == 0 || snapshot.All(item => item.RecentBytes == 0))
            {
                Console.WriteLine("  这段时间没有捕获到 C 盘写入。");
                return;
            }

            foreach (var item in snapshot.Where(item => item.RecentBytes > 0))
            {
                Console.WriteLine($"  {FormatBytes(item.RecentBytes),10}/本轮  {FormatBytes(item.TotalBytesWritten),10}/累计  PID {item.Pid,-6} {item.DisplayName}");
                foreach (var file in item.TopFiles.Take(3))
                {
                    Console.WriteLine($"      {FormatBytes(file.BytesWritten),10} | {file.Path}");
                }
            }

            Console.WriteLine();
        }
    }

    public static void PrintExitResult(MonitorOptions options, ExitedProcessResult result)
    {
        lock (ConsoleLock)
        {
            Console.WriteLine();
            Console.WriteLine("进程退出判定：" + result.DisplayName);
            Console.WriteLine($"  PID: {result.Pid}");
            Console.WriteLine($"  监测到写入: {FormatBytes(result.TotalBytesWritten)}，涉及文件: {result.FileCount}");
            Console.WriteLine($"  临时借用: {FormatBytes(result.TemporaryBytesByWrites)} 写入量对应的路径已消失/被移走");
            Console.WriteLine($"  永久留存: {FormatBytes(result.PersistentBytesOnDisk)} 退出后仍在 C 盘");

            foreach (var file in result.TopPersistentFiles.Take(10))
            {
                Console.WriteLine($"    留存 {FormatBytes(file.SizeOnDisk),10} | 写入 {FormatBytes(file.BytesWritten),10} | 最近 {file.LastSeenUtc.ToLocalTime():MM-dd HH:mm:ss} | {file.Path}");
            }

            Console.WriteLine();
        }
    }

    private static string GetDriveFreeSpace(string driveRoot)
    {
        try
        {
            var drive = new DriveInfo(driveRoot);
            return $"{FormatBytes(drive.AvailableFreeSpace)} / {FormatBytes(drive.TotalSize)}";
        }
        catch
        {
            return "未知";
        }
    }

    private static string FormatBytes(long bytes) => CDriveWriteClassifier.FormatBytes(bytes);
}

static class SelfTest
{
    public static void Run(MonitorOptions options)
    {
        Console.WriteLine("self-test: 参数解析正常。");
        Console.WriteLine("self-test: 监控盘符 " + options.DriveRoot);
        Console.WriteLine("self-test: 报告目录 " + options.ReportDirectory);
        Console.WriteLine("self-test: 默认模式 " + (options.ConsoleMode ? "命令行" : "可视化面板"));
        Console.WriteLine("self-test: 字节格式 " + CDriveWriteClassifier.FormatBytes(123456789));
    }
}
