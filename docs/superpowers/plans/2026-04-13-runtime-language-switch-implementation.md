# Runtime Language Switch Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add runtime language switching via menu bar, allowing users to toggle between English and Traditional Chinese without restarting the app.

**Architecture:** Static `LocalizationManager` class manages culture and exposes localized strings as static properties. Menu bar with Language submenu calls `SetCulture()`. XAML bindings update automatically.

**Tech Stack:** .NET 8, WPF, Resource Manager (.resx)

---

## Planned File Changes

```
PpsxToPptx/
├── ViewModels/
│   └── MainViewModel.cs          # Add SwitchLanguageCommand, CurrentLanguage
├── MainWindow.xaml               # Add MenuBar with Language menu
├── MainWindow.xaml.cs            # Wire menu click handlers
├── Resources/
│   ├── Strings.resx              # Add menu string keys
│   └── Strings.zh-Hant.resx      # Add menu string keys (Chinese)
```

---

## Task 1: Add Menu String Resources

**Files:**
- Modify: `PpsxToPptx/Resources/Strings.resx`
- Modify: `PpsxToPptx/Resources/Strings.zh-Hant.resx`

- [ ] **Step 1: Add English menu strings to Strings.resx**

Add these `<data>` entries to `Strings.resx`:
```xml
<data name="MenuFile" xml:space="preserve"><value>_File</value></data>
<data name="MenuLanguage" xml:space="preserve"><value>_Language</value></data>
<data name="MenuHelp" xml:space="preserve"><value>_Help</value></data>
<data name="LangEnglish" xml:space="preserve"><value>English</value></data>
<data name="LangChinese" xml:space="preserve"><value>繁體中文</value></data>
```

- [ ] **Step 2: Add Chinese menu strings to Strings.zh-Hant.resx**

Add these `<data>` entries to `Strings.zh-Hant.resx`:
```xml
<data name="MenuFile" xml:space="preserve"><value>_檔案</value></data>
<data name="MenuLanguage" xml:space="preserve"><value>_語言</value></data>
<data name="MenuHelp" xml:space="preserve"><value>_說明</value></data>
<data name="LangEnglish" xml:space="preserve"><value>英文</value></data>
<data name="LangChinese" xml:space="preserve"><value>繁體中文</value></data>
```

- [ ] **Step 3: Build to verify resources**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 4: Commit**

```bash
git add PpsxToPptx/Resources/Strings.resx PpsxToPptx/Resources/Strings.zh-Hant.resx
git commit -m "feat: add menu string resources for language switch"
```

---

## Task 2: Add LocalizationManager

**Files:**
- Create: `PpsxToPptx/LocalizationManager.cs`

- [ ] **Step 1: Create LocalizationManager.cs**

```csharp
using System.Globalization;
using System.Windows;
using PpsxToPptx.Resources;

namespace PpsxToPptx;

public static class LocalizationManager
{
    public static event Action? CultureChanged;

    public static CultureInfo CurrentCulture { get; private set; } = CultureInfo.CurrentUICulture;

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
```

- [ ] **Step 2: Build to verify**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 3: Commit**

```bash
git add PpsxToPptx/LocalizationManager.cs
git commit -m "feat: add LocalizationManager for runtime culture switching"
```

---

## Task 3: Update MainViewModel with Language Switch

**Files:**
- Modify: `PpsxToPptx/ViewModels/MainViewModel.cs`

- [ ] **Step 1: Add language-related properties and command to MainViewModel**

Add these properties and command to the `MainViewModel` class:

```csharp
private string _currentLanguage = "English";
public string CurrentLanguage
{
    get => _currentLanguage;
    set { _currentLanguage = value; OnPropertyChanged(); OnPropertyChanged(nameof(IsEnglishChecked)); OnPropertyChanged(nameof(IsChineseChecked)); }
}

public bool IsEnglishChecked => CurrentLanguage == "English";
public bool IsChineseChecked => CurrentLanguage == "繁體中文";

public ICommand SwitchToEnglishCommand { get; }
public ICommand SwitchToChineseCommand { get; }
```

In the constructor, add:
```csharp
SwitchToEnglishCommand = new RelayCommand(() => SwitchLanguage("English"));
SwitchToChineseCommand = new RelayCommand(() => SwitchLanguage("繁體中文"));
```

Add the helper method:
```csharp
private void SwitchLanguage(string language)
{
    CurrentLanguage = language;
    var cultureName = language == "English" ? "en-US" : "zh-Hant";
    LocalizationManager.SetCulture(cultureName);
}
```

- [ ] **Step 2: Build to verify**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 3: Commit**

```bash
git add PpsxToPptx/ViewModels/MainViewModel.cs
git commit -m "feat: add language switching command to MainViewModel"
```

---

## Task 4: Add MenuBar to MainWindow

**Files:**
- Modify: `PpsxToPptx/MainWindow.xaml`

- [ ] **Step 1: Add MenuBar at top of Window**

Insert this XAML right after `<Window ...>` opening tag and before the `<Window.DataContext>` line:

```xml
    <MenuBar>
        <MenuItem Header="_File">
        </MenuItem>
        <MenuItem Header="_Language">
            <MenuItem Header="English"
                      IsCheckable="True"
                      IsChecked="{Binding IsEnglishChecked}"
                      Command="{Binding SwitchToEnglishCommand}"/>
            <MenuItem Header="繁體中文"
                      IsCheckable="True"
                      IsChecked="{Binding IsChineseChecked}"
                      Command="{Binding SwitchToChineseCommand}"/>
        </MenuItem>
        <MenuItem Header="_Help">
        </MenuItem>
    </MenuBar>
```

- [ ] **Step 2: Update Grid margin to account for MenuBar**

Change `<Grid Margin="12">` to `<Grid Margin="12,24,12,12">` to avoid overlap with menu bar.

- [ ] **Step 3: Build to verify**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 4: Commit**

```bash
git add PpsxToPptx/MainWindow.xaml
git commit -m "feat: add menu bar with language switch"
```

---

## Task 5: Final Verification

**Files:**
- None (verification only)

- [ ] **Step 1: Run build**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj -c Release`
Expected: Build succeeded

- [ ] **Step 2: Publish**

Run: `dotnet publish PpsxToPptx/PpsxToPptx.csproj -c Release -r win-x64 --self-contained -o ./dist`
Expected: Executable created in ./dist

- [ ] **Step 3: Manual verification checklist**

```
[ ] Menu bar appears at top
[ ] Language submenu shows English and 繁體中文
[ ] Clicking English shows checkmark, updates all UI text to English
[ ] Clicking 繁體中文 shows checkmark, updates all UI text to Chinese
[ ] Works without restarting
```

---

## Self-Review Checklist

### 1) Spec coverage
- [x] Menu bar with Language submenu: Task 4
- [x] Language items show checkmark when selected: Task 4 (IsChecked binding)
- [x] Switching updates UI immediately: Task 2, Task 3
- [x] Resource strings added: Task 1

### 2) Placeholder scan
- No TBD, TODO, or deferred placeholders
- All code blocks have actual implementation

### 3) Type consistency
- LocalizationManager uses CultureInfo correctly
- MainViewModel uses RelayCommand pattern consistent with existing code
- XAML bindings use correct path syntax

## Plan Complete

Saved to: `docs/superpowers/plans/2026-04-13-runtime-language-switch-implementation.md`

**Two execution options:**

**1. Subagent-Driven (recommended)** - I dispatch a fresh subagent per task, review between tasks, fast iteration

**2. Inline Execution** - Execute tasks in this session using executing-plans, batch execution with checkpoints

Which approach?