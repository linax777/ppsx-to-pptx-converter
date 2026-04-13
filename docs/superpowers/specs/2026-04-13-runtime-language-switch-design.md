# Runtime Language Switch Design

Date: 2026-04-13
Project: `PpsxToPptx`
Feature: Runtime language switching via menu
Status: Approved, ready for implementation

## 1) Goal

Add a menu bar with Language submenu to switch between English and Traditional Chinese at runtime, without restarting the application.

## 2) UI Change

```
┌─────────────────────────────────────────────┐
│ File  Language  Help                         │
│       ├─ English                            │
│       └─ 繁體中文                            │
└─────────────────────────────────────────────┘
```

- Menu bar at top of MainWindow
- File menu (placeholder for future items)
- Language menu with two radio-style items
- Help menu (placeholder for future items)

## 3) Architecture

### LocalizationManager

A static class that manages the current culture and provides localized strings.

```csharp
public static class LocalizationManager
{
    public static event Action? CultureChanged;
    
    public static CultureInfo CurrentCulture { get; private set; }
    
    public static void SetCulture(string cultureName)
    {
        CurrentCulture = new CultureInfo(cultureName);
        Thread.CurrentThread.CurrentUICulture = CurrentCulture;
        Thread.CurrentThread.CurrentCulture = CurrentCulture;
        Strings.Culture = CurrentCulture;
        CultureChanged?.Invoke();
    }
    
    // Localized string properties
    public static string AppTitle => Strings.AppTitle;
    public static string InputLabel => Strings.InputLabel;
    // ... all other strings
}
```

### Key Behavior

- `CultureChanged` event fires when language changes
- All localized properties raise `PropertyChanged` when accessed after culture change
- UI bindings update automatically via INotifyPropertyChanged on LocalizationManager

## 4) Files to Modify

| File | Change |
|------|--------|
| `MainWindow.xaml` | Add MenuBar with Language menu |
| `MainWindow.xaml.cs` | Wire menu click handlers |
| `MainViewModel.cs` | Add SwitchLanguageCommand, CurrentLanguage property |
| `Resources/Strings.resx` | Add MenuFile, MenuLanguage, MenuHelp, LangEnglish, LangChinese |
| `Resources/Strings.zh-Hant.resx` | Add same keys with Chinese values |
| `App.xaml.cs` | Use LocalizationManager on startup |

## 5) Resource Strings to Add

| Key | English | 繁體中文 |
|-----|---------|---------|
| MenuFile | _File | _檔案 |
| MenuLanguage | _Language | _語言 |
| MenuHelp | _Help | _說明 |
| LangEnglish | English | 英文 |
| LangChinese | 繁體中文 | 繁體中文 |

## 6) Implementation Notes

- Menu uses `MenuItem.Header` with underscore for keyboard accelerator
- Language switching updates all UI strings via static bindings
- MainWindow Title bound to `LocalizationManager.AppTitle`
- Selected language should have a checkmark (✓) indicator

## 7) Acceptance Criteria

- [x] Menu bar appears at top of window
- [x] Language submenu shows English and 繁體中文 options
- [x] Clicking a language updates all UI strings immediately
- [x] Selected language has checkmark indicator
- [x] App title updates with language
- [x] Works without restarting the app