using System.Globalization;
using System.ComponentModel;
using System.Windows;
using PpsxToPptx.Resources;

namespace PpsxToPptx;

public static class LocalizationManager
{
    public static event Action? CultureChanged;

    private static CultureInfo _currentCulture = CultureInfo.CurrentUICulture;
    public static CultureInfo CurrentCulture
    {
        get => _currentCulture;
        private set
        {
            _currentCulture = value;
            StaticPropertyChanged?.Invoke(null, new PropertyChangedEventArgs(nameof(CurrentCulture)));
        }
    }

    public static event PropertyChangedEventHandler? StaticPropertyChanged;

    public static void SetCulture(string cultureName)
    {
        CurrentCulture = new CultureInfo(cultureName);
        Thread.CurrentThread.CurrentUICulture = CurrentCulture;
        Thread.CurrentThread.CurrentCulture = CurrentCulture;
        Strings.Culture = CurrentCulture;
        CultureChanged?.Invoke();
    }

    public static string AppTitle => Strings.AppTitle;
    public static string InputLabel => Strings.InputLabel;
    public static string FileMode => Strings.FileMode;
    public static string DirectoryMode => Strings.DirectoryMode;
    public static string BrowseButton => Strings.BrowseButton;
    public static string DropHint => Strings.DropHint;
    public static string OutputLabel => Strings.OutputLabel;
    public static string SameFolderMode => Strings.SameFolderMode;
    public static string CustomFolderMode => Strings.CustomFolderMode;
    public static string StartButton => Strings.StartButton;
    public static string SuccessLabel => Strings.SuccessLabel;
    public static string SkippedLabel => Strings.SkippedLabel;
    public static string FailedLabel => Strings.FailedLabel;
    public static string ErrorInvalidDrop => Strings.ErrorInvalidDrop;
    public static string MenuFile => Strings.MenuFile;
    public static string MenuLanguage => Strings.MenuLanguage;
    public static string MenuHelp => Strings.MenuHelp;
    public static string LangEnglish => Strings.LangEnglish;
    public static string LangChinese => Strings.LangChinese;
}