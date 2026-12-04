using Excel数值格式批处理器.Core;
using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using Wpf.Ui.Controls;
using Forms = System.Windows.Forms;

namespace Excel数值格式批处理器.App;

public partial class MainWindow : FluentWindow
{
    private static readonly ProcessingMode 固定处理模式 = ProcessingMode.NumberFormat | ProcessingMode.BorderUniform;
    private const BorderUniformMode 固定边框模式 = BorderUniformMode.ExistingBordersOnly;
    private const string 固定处理项说明 = "纯白底纯黑字、新罗马与宋体、已有边框、金额两位小数右对齐、隐藏零值、A4 自动方向与标准页边距、一页宽与跨页重复表头";
    private readonly FileBatchPlanner _planner = new();
    private readonly ExcelWorkbookFormatter _formatter = new();
    private readonly List<string> _selectedFiles = [];
    private readonly System.Windows.Media.FontFamily _微软雅黑 = new("Microsoft YaHei");
    private readonly SolidColorBrush _信息色 = new(System.Windows.Media.Color.FromRgb(204, 204, 204));
    private readonly SolidColorBrush _成功色 = new(System.Windows.Media.Color.FromRgb(87, 166, 74));
    private readonly SolidColorBrush _警告色 = new(System.Windows.Media.Color.FromRgb(218, 165, 32));
    private readonly SolidColorBrush _错误色 = new(System.Windows.Media.Color.FromRgb(231, 72, 86));
    private readonly SolidColorBrush _时间色 = new(System.Windows.Media.Color.FromRgb(128, 128, 128));

    private CancellationTokenSource? _cancellationTokenSource;
    private FlowDocument _logDocument = null!;
    private InputSelectionMode _inputSelectionMode;
    private bool _isRunning;
    private bool _isCancelling;
    private bool _closeWhenFinished;
    private string? _selectedFolder;

    public MainWindow()
    {
        LoadMainWindowContent();
        _logDocument = GetLogTextBox().Document;
        UpdateInputDisplay();
        SetIdleState();
        AppendLog("系统就绪，请先选择输入来源（输出目录可选，不选则默认输出到源文件同目录）。");
    }

    private void LoadMainWindowContent()
    {
        System.Windows.Application.LoadComponent(this, new Uri("/Excel数值格式批处理器.App;component/MainWindow.xaml", UriKind.Relative));
    }

    private T GetRequiredElement<T>(string name) where T : class
    {
        return FindName(name) as T
            ?? throw new InvalidOperationException($"界面控件未找到：{name}");
    }

    private T? GetOptionalElement<T>(string name) where T : class
    {
        return FindName(name) as T;
    }

    private System.Windows.Controls.TextBox GetInputPathTextBox() => GetRequiredElement<System.Windows.Controls.TextBox>("InputPathTextBox");

    private System.Windows.Controls.TextBox GetOutputPathTextBox() => GetRequiredElement<System.Windows.Controls.TextBox>("OutputPathTextBox");

    private System.Windows.Controls.CheckBox GetIncludeSubfoldersCheckBox() => GetRequiredElement<System.Windows.Controls.CheckBox>("IncludeSubfoldersCheckBox");

    private Wpf.Ui.Controls.Button GetBrowseFilesButton() => GetRequiredElement<Wpf.Ui.Controls.Button>("BrowseFilesButton");

    private Wpf.Ui.Controls.Button GetBrowseFolderButton() => GetRequiredElement<Wpf.Ui.Controls.Button>("BrowseFolderButton");

    private Wpf.Ui.Controls.Button GetSelectOutputButton() => GetRequiredElement<Wpf.Ui.Controls.Button>("SelectOutputButton");

    private Wpf.Ui.Controls.Button? GetClearOutputButton() => GetOptionalElement<Wpf.Ui.Controls.Button>("ClearOutputButton");

    private Wpf.Ui.Controls.Button GetStartButton() => GetRequiredElement<Wpf.Ui.Controls.Button>("StartButton");

    private Wpf.Ui.Controls.Button GetClearLogButton() => GetRequiredElement<Wpf.Ui.Controls.Button>("ClearLogButton");

    private System.Windows.Controls.TextBlock GetStatusTextBlock() => GetRequiredElement<System.Windows.Controls.TextBlock>("StatusTextBlock");

    private System.Windows.Controls.TextBlock GetProgressTextBlock() => GetRequiredElement<System.Windows.Controls.TextBlock>("ProgressTextBlock");

    private System.Windows.Controls.ProgressBar GetProgressBar() => GetRequiredElement<System.Windows.Controls.ProgressBar>("ProgressBar");

    private System.Windows.Controls.RichTextBox GetLogTextBox() => GetRequiredElement<System.Windows.Controls.RichTextBox>("LogTextBox");

    private void BrowseFilesButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Filter = "Excel 工作簿 (*.xlsx)|*.xlsx",
            Multiselect = true,
            Title = "请选择要批处理的 Excel 文件"
        };

        if (dialog.ShowDialog() != true)
        {
            return;
        }

        _inputSelectionMode = InputSelectionMode.Files;
        _selectedFolder = null;
        _selectedFiles.Clear();
        _selectedFiles.AddRange(dialog.FileNames);
        UpdateInputDisplay();
        AppendLog($"已选择文件数量：{_selectedFiles.Count}");
        GetStatusTextBlock().Text = $"已选择 {_selectedFiles.Count} 个文件";
    }

    private void BrowseFolderButton_Click(object sender, RoutedEventArgs e)
    {
        using var dialog = new Forms.FolderBrowserDialog
        {
            Description = "请选择要批处理的 Excel 文件夹",
            UseDescriptionForTitle = true
        };

        if (dialog.ShowDialog() != Forms.DialogResult.OK)
        {
            return;
        }

        _inputSelectionMode = InputSelectionMode.Folder;
        _selectedFolder = dialog.SelectedPath;
        _selectedFiles.Clear();
        UpdateInputDisplay();
        AppendLog($"已选择源目录：{_selectedFolder}");
        GetStatusTextBlock().Text = $"已选择目录：{Path.GetFileName(_selectedFolder)}";
    }

    private void SelectOutputButton_Click(object sender, RoutedEventArgs e)
    {
        using var dialog = new Forms.FolderBrowserDialog
        {
            Description = "请选择输出目录",
            UseDescriptionForTitle = true
        };

        if (dialog.ShowDialog() != Forms.DialogResult.OK)
        {
            return;
        }

        GetOutputPathTextBox().Text = dialog.SelectedPath;
        AppendLog($"已选择输出目录：{dialog.SelectedPath}");
    }

    private void ClearOutputButton_Click(object sender, RoutedEventArgs e)
    {
        GetOutputPathTextBox().Text = string.Empty;
        AppendLog("已清空输出目录，未选择时将默认输出到源文件同目录并加后缀。");
    }

    private async void StartButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isRunning)
        {
            RequestCancel();
            return;
        }

        try
        {
            var request = BuildRequest();
            var plan = _planner.Plan(request);
            ValidatePlan(plan);
            var skippedCount = _planner.FindSkippedLegacyFiles(request).Count;

            if (plan.Count > 0)
            {
                SetRunningState();
                ResetLog();
            }

            if (skippedCount > 0)
            {
                AppendLog($"已跳过 {skippedCount} 个旧版/宏表格文件。", LogType.Warning);
            }

            if (plan.Count == 0)
            {
                System.Windows.MessageBox.Show(this, "没有找到可处理的 .xlsx 文件。", "提示", System.Windows.MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            AppendLog($"本次计划排版 {plan.Count} 个文件。自动规则包括{固定处理项说明}。");

            _cancellationTokenSource = new CancellationTokenSource();
            var token = _cancellationTokenSource.Token;
            IProgress<BatchRunProgress> progress = new Progress<BatchRunProgress>(ReportProgress);
            var summary = await Task.Run(() => _formatter.RunBatch(
                plan, request.ProcessingModes, request.BorderUniformMode, progress, token), token);

            var summaryMessage = summary.CompletionMessage;
            var rulesMessage = $"自动规则包括{固定处理项说明}。";
            AppendLog($"排版结束。{summaryMessage} {rulesMessage}", summary.FailureCount == 0 ? LogType.Success : LogType.Warning);
            if (!_closeWhenFinished)
            {
                System.Windows.MessageBox.Show(
                    this,
                    $"{summaryMessage}\n\n{rulesMessage}",
                    "排版完成",
                    System.Windows.MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
        }
        catch (OperationCanceledException)
        {
            AppendLog("已取消排版。", LogType.Warning);
            if (!_closeWhenFinished)
            {
                System.Windows.MessageBox.Show(this, "排版已取消。", "提示", System.Windows.MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }
        catch (Exception ex)
        {
            AppendLog($"运行失败：{ex.Message}", LogType.Error);
            if (!_closeWhenFinished)
            {
                System.Windows.MessageBox.Show(this, ex.Message, "排版失败", System.Windows.MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        finally
        {
            _cancellationTokenSource?.Dispose();
            _cancellationTokenSource = null;
            SetIdleState();
            if (_closeWhenFinished)
            {
                _closeWhenFinished = false;
                Close();
            }
        }
    }

    private void ClearLogButton_Click(object sender, RoutedEventArgs e)
    {
        ResetLog();
        AppendLog("日志已清空。");
    }

    private BatchRequest BuildRequest()
    {
        var outputDirectory = GetOutputPathTextBox().Text.Trim();

        return _inputSelectionMode switch
        {
            InputSelectionMode.Folder => new BatchRequest(
                InputMode.Folder,
                Array.Empty<string>(),
                _selectedFolder,
                GetIncludeSubfoldersCheckBox().IsChecked == true,
                string.IsNullOrEmpty(outputDirectory) ? null : outputDirectory,
                固定处理模式,
                固定边框模式),
            InputSelectionMode.Files => new BatchRequest(
                InputMode.Files,
                _selectedFiles.ToArray(),
                null,
                false,
                string.IsNullOrEmpty(outputDirectory) ? null : outputDirectory,
                固定处理模式,
                固定边框模式),
            _ => throw new InvalidOperationException("请先通过 GUI 浏览选择文件或文件夹。")
        };
    }

    private void ValidatePlan(IReadOnlyList<PlannedFileOperation> plan)
    {
        foreach (var item in plan)
        {
            var sourcePath = Path.GetFullPath(item.SourcePath);
            var outputPath = Path.GetFullPath(item.OutputPath);
            if (string.Equals(sourcePath, outputPath, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("输出目录不能导致覆盖原文件，请重新选择输出目录。");
            }
        }
    }

    private void ReportProgress(BatchRunProgress progress)
    {
        GetProgressBar().Maximum = Math.Max(progress.TotalCount, 1);
        GetProgressBar().Value = progress.ProcessedCount;
        GetProgressTextBlock().Text = $"{progress.ProcessedCount}/{progress.TotalCount}";
        GetStatusTextBlock().Text = _isCancelling ? "正在取消" : "正在处理";

        if (!string.IsNullOrWhiteSpace(progress.Message))
        {
            AppendLog(progress.Message);
        }
    }

    private void UpdateInputDisplay()
    {
        GetIncludeSubfoldersCheckBox().IsEnabled = !_isRunning && _inputSelectionMode == InputSelectionMode.Folder;
        GetInputPathTextBox().Text = _inputSelectionMode switch
        {
            InputSelectionMode.Files when _selectedFiles.Count > 0 => $"已选择 {_selectedFiles.Count} 个文件",
            InputSelectionMode.Folder => _selectedFolder ?? string.Empty,
            _ => string.Empty
        };
    }

    private void SetRunningState()
    {
        _isRunning = true;
        _isCancelling = false;
        GetStartButton().Content = "取消处理";
        GetStartButton().Appearance = ControlAppearance.Danger;
        GetStartButton().IsEnabled = true;
        GetBrowseFilesButton().IsEnabled = false;
        GetBrowseFolderButton().IsEnabled = false;
        GetSelectOutputButton().IsEnabled = false;
        var clearOutputButton = GetClearOutputButton();
        if (clearOutputButton is not null)
        {
            clearOutputButton.IsEnabled = false;
        }
        GetIncludeSubfoldersCheckBox().IsEnabled = false;
        GetClearLogButton().IsEnabled = false;
        GetProgressBar().Value = 0;
        GetProgressTextBlock().Text = string.Empty;
        GetStatusTextBlock().Text = "正在处理";
    }

    private void SetIdleState()
    {
        _isRunning = false;
        _isCancelling = false;
        GetStartButton().Content = "开始处理";
        GetStartButton().Appearance = ControlAppearance.Primary;
        GetStartButton().IsEnabled = true;
        GetBrowseFilesButton().IsEnabled = true;
        GetBrowseFolderButton().IsEnabled = true;
        GetSelectOutputButton().IsEnabled = true;
        var clearOutputButton = GetClearOutputButton();
        if (clearOutputButton is not null)
        {
            clearOutputButton.IsEnabled = true;
        }
        GetIncludeSubfoldersCheckBox().IsEnabled = _inputSelectionMode == InputSelectionMode.Folder;
        GetClearLogButton().IsEnabled = true;
        GetProgressBar().Value = 0;
        GetProgressTextBlock().Text = string.Empty;
        var statusTextBlock = GetStatusTextBlock();
        if (string.IsNullOrWhiteSpace(statusTextBlock.Text) || statusTextBlock.Text == "正在处理" || statusTextBlock.Text == "正在取消")
        {
            statusTextBlock.Text = "就绪";
        }
    }

    private void RequestCancel()
    {
        if (_isCancelling)
        {
            return;
        }

        _isCancelling = true;
        GetStartButton().IsEnabled = false;
        GetStatusTextBlock().Text = "正在取消";
        AppendLog("已收到取消请求，正在等待当前步骤安全停止。", LogType.Warning);
        _cancellationTokenSource?.Cancel();
    }

    private void ResetLog()
    {
        _logDocument.Blocks.Clear();
    }

    private void AppendLog(string message, LogType logType = LogType.Info)
    {
        var paragraph = new Paragraph();
        paragraph.Inlines.Add(new Run($"> [{DateTime.Now:HH:mm:ss}] ")
        {
            Foreground = _时间色,
            FontFamily = _微软雅黑
        });
        paragraph.Inlines.Add(new Run(message)
        {
            Foreground = GetBrush(logType),
            FontFamily = _微软雅黑
        });

        _logDocument.Blocks.Add(paragraph);
        GetLogTextBox().ScrollToEnd();
    }

    private System.Windows.Media.Brush GetBrush(LogType logType)
    {
        return logType switch
        {
            LogType.Success => _成功色,
            LogType.Warning => _警告色,
            LogType.Error => _错误色,
            _ => _信息色
        };
    }

    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        base.OnClosing(e);
        if (_isRunning && !e.Cancel)
        {
            e.Cancel = true;
            _closeWhenFinished = true;
            RequestCancel();
        }
    }

    private enum InputSelectionMode
    {
        None,
        Files,
        Folder
    }

    private enum LogType
    {
        Info,
        Success,
        Warning,
        Error
    }
}
