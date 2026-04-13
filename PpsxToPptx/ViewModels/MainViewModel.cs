using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Input;
using PpsxToPptx.Domain;
using PpsxToPptx.Infrastructure;
using PpsxToPptx.Resources;
using PpsxToPptx.Services;

namespace PpsxToPptx.ViewModels;

public class MainViewModel : INotifyPropertyChanged
{
    private readonly ConversionService _service;
    private CancellationTokenSource? _cts;
    private string _currentLanguage = "English";

    public MainViewModel()
    {
        _service = new ConversionService(new PowerPointConverter());
        Results = new ObservableCollection<string>();
        StartCommand = new RelayCommand(Start, () => !IsRunning && ValidateInputs());
        BrowseSourceCommand = new RelayCommand(BrowseSource);
        BrowseOutputCommand = new RelayCommand(BrowseOutput);
        CancelCommand = new RelayCommand(() => _cts?.Cancel(), () => IsRunning);
        SwitchToEnglishCommand = new RelayCommand(() => SwitchLanguage("English"));
        SwitchToChineseCommand = new RelayCommand(() => SwitchLanguage("繁體中文"));
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    private InputKind _inputKind = InputKind.File;
    public InputKind InputKind
    {
        get => _inputKind;
        set { _inputKind = value; OnPropertyChanged(); OnPropertyChanged(nameof(IsDirectoryMode)); }
    }

    private OutputMode _outputMode = OutputMode.SameFolder;
    public OutputMode OutputMode
    {
        get => _outputMode;
        set { _outputMode = value; OnPropertyChanged(); OnPropertyChanged(nameof(IsCustomFolderMode)); }
    }

    public bool IsDirectoryMode => InputKind == InputKind.Directory;
    public bool IsCustomFolderMode => OutputMode == OutputMode.CustomFolder;

    private string _sourcePath = string.Empty;
    public string SourcePath
    {
        get => _sourcePath;
        set { _sourcePath = value; OnPropertyChanged(); }
    }

    private string _outputPath = string.Empty;
    public string OutputPath
    {
        get => _outputPath;
        set { _outputPath = value; OnPropertyChanged(); }
    }

    private bool _isRunning;
    public bool IsRunning
    {
        get => _isRunning;
        set { _isRunning = value; OnPropertyChanged(); CommandManager.InvalidateRequerySuggested(); }
    }

    private string _summaryText = string.Empty;
    public string SummaryText
    {
        get => _summaryText;
        set { _summaryText = value; OnPropertyChanged(); }
    }

    public ObservableCollection<string> Results { get; }

    public ICommand StartCommand { get; }
    public ICommand BrowseSourceCommand { get; }
    public ICommand BrowseOutputCommand { get; }
    public ICommand CancelCommand { get; }
    public ICommand SwitchToEnglishCommand { get; }
    public ICommand SwitchToChineseCommand { get; }

    public string CurrentLanguage
    {
        get => _currentLanguage;
        set { _currentLanguage = value; OnPropertyChanged(); OnPropertyChanged(nameof(IsEnglishChecked)); OnPropertyChanged(nameof(IsChineseChecked)); }
    }

    public bool IsEnglishChecked => CurrentLanguage == "English";
    public bool IsChineseChecked => CurrentLanguage == "繁體中文";

    public string LangEnglish => LocalizationManager.LangEnglish;
    public string LangChinese => LocalizationManager.LangChinese;
    public string MenuFile => LocalizationManager.MenuFile;
    public string MenuLanguage => LocalizationManager.MenuLanguage;
    public string MenuHelp => LocalizationManager.MenuHelp;
    public string AppTitle => LocalizationManager.AppTitle;
    public string InputLabel => LocalizationManager.InputLabel;
    public string FileModeLabel => LocalizationManager.FileMode;
    public string DirectoryModeLabel => LocalizationManager.DirectoryMode;
    public string BrowseButtonLabel => LocalizationManager.BrowseButton;
    public string DropHintLabel => LocalizationManager.DropHint;
    public string OutputLabel => LocalizationManager.OutputLabel;
    public string SameFolderModeLabel => LocalizationManager.SameFolderMode;
    public string CustomFolderModeLabel => LocalizationManager.CustomFolderMode;
    public string StartButtonLabel => LocalizationManager.StartButton;

    private bool ValidateInputs()
    {
        if (string.IsNullOrWhiteSpace(SourcePath)) return false;
        if (!File.Exists(SourcePath) && !Directory.Exists(SourcePath)) return false;
        if (IsCustomFolderMode && string.IsNullOrWhiteSpace(OutputPath)) return false;
        if (IsCustomFolderMode && !Directory.Exists(OutputPath)) return false;
        return true;
    }

    private void BrowseSource()
    {
        if (InputKind == InputKind.File)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog { Filter = "PowerPoint Show (*.ppsx)|*.ppsx" };
            if (dialog.ShowDialog() == true)
                SourcePath = dialog.FileName;
        }
        else
        {
            var dialog = new Microsoft.Win32.OpenFolderDialog();
            if (dialog.ShowDialog() == true)
                SourcePath = dialog.FolderName;
        }
    }

    private void BrowseOutput()
    {
        var dialog = new Microsoft.Win32.OpenFolderDialog();
        if (dialog.ShowDialog() == true)
            OutputPath = dialog.FolderName;
    }

    private async void Start()
    {
        IsRunning = true;
        Results.Clear();
        SummaryText = string.Empty;
        _cts = new CancellationTokenSource();

        var source = new FileInfo(SourcePath);
        DirectoryInfo? outputDir = IsCustomFolderMode ? new DirectoryInfo(OutputPath) : null;
        var request = new ConversionRequest(source, InputKind, OutputMode, outputDir);

        var progress = new Progress<string>(msg =>
        {
            Application.Current.Dispatcher.Invoke(() => Results.Add(msg));
        });

        try
        {
            var summary = await _service.RunAsync(request, progress, _cts.Token);
            SummaryText = $"{Strings.SuccessLabel}: {summary.Success}  {Strings.SkippedLabel}: {summary.Skipped}  {Strings.FailedLabel}: {summary.Failed}";

            if (summary.Failed > 0 && !Results.Any(message => message.StartsWith("[failed]", StringComparison.OrdinalIgnoreCase)))
            {
                Results.Add($"[failed] {Strings.ErrorConversionFailed}: no detailed error message was produced.");
            }
        }
        catch (OperationCanceledException)
        {
            Results.Add("[Cancelled]");
        }
        catch (Exception ex)
        {
            Results.Add($"{Strings.ErrorConversionFailed}: {ex.Message}");
        }
        finally
        {
            IsRunning = false;
            _cts?.Dispose();
        }
    }

    protected void OnPropertyChanged([CallerMemberName] string? name = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

    private void SwitchLanguage(string language)
    {
        CurrentLanguage = language;
        var cultureName = language == "English" ? "en-US" : "zh-Hant";
        LocalizationManager.SetCulture(cultureName);
        OnPropertyChanged(nameof(AppTitle));
        OnPropertyChanged(nameof(MenuFile));
        OnPropertyChanged(nameof(MenuLanguage));
        OnPropertyChanged(nameof(MenuHelp));
        OnPropertyChanged(nameof(LangEnglish));
        OnPropertyChanged(nameof(LangChinese));
        OnPropertyChanged(nameof(InputLabel));
        OnPropertyChanged(nameof(FileModeLabel));
        OnPropertyChanged(nameof(DirectoryModeLabel));
        OnPropertyChanged(nameof(BrowseButtonLabel));
        OnPropertyChanged(nameof(DropHintLabel));
        OnPropertyChanged(nameof(OutputLabel));
        OnPropertyChanged(nameof(SameFolderModeLabel));
        OnPropertyChanged(nameof(CustomFolderModeLabel));
        OnPropertyChanged(nameof(StartButtonLabel));
    }
}

public class RelayCommand : ICommand
{
    private readonly Action _execute;
    private readonly Func<bool>? _canExecute;

    public RelayCommand(Action execute, Func<bool>? canExecute = null)
    {
        _execute = execute;
        _canExecute = canExecute;
    }

    public event EventHandler? CanExecuteChanged
    {
        add => CommandManager.RequerySuggested += value;
        remove => CommandManager.RequerySuggested -= value;
    }

    public bool CanExecute(object? parameter) => _canExecute?.Invoke() ?? true;
    public void Execute(object? parameter) => _execute();
}
