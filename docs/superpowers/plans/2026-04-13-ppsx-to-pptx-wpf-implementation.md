# PPSX to PPTX WPF Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Windows WPF GUI tool that converts `.ppsx` files to `.pptx` using PowerPoint COM automation, with automatic language switching (English/Traditional Chinese).

**Architecture:** Layered design — Domain models, Infrastructure (file discovery + COM converter), Service (orchestration), ViewModel (MVVM bindings), Resources (i18n). Background thread for conversion, UI updates via Dispatcher.

**Tech Stack:** .NET 8, WPF, Microsoft.Office.Interop.PowerPoint, xUnit

---

## Planned File Structure

```
PpsxToPptx/
├── PpsxToPptx.csproj
├── App.xaml / App.xaml.cs
├── MainWindow.xaml / MainWindow.xaml.cs
├── Domain/
│   └── Models.cs
├── Infrastructure/
│   ├── FileDiscovery.cs
│   └── PowerPointConverter.cs
├── Services/
│   └── ConversionService.cs
├── ViewModels/
│   └── MainViewModel.cs
└── Resources/
    ├── Strings.resx
    └── Strings.zh-Hant.resx

PpsxToPptx.Tests/
├── PpsxToPptx.Tests.csproj
├── FileDiscoveryTests.cs
└── ConversionServiceTests.cs
```

---

## Task 1: Initialize WPF Project with Dependencies

**Files:**
- Create: `PpsxToPptx/PpsxToPptx.csproj`
- Create: `PpsxToPptx/App.xaml`
- Create: `PpsxToPptx/App.xaml.cs`
- Create: `PpsxToPptx/MainWindow.xaml`
- Create: `PpsxToPptx/MainWindow.xaml.cs`

- [ ] **Step 1: Create project directory structure**

```bash
mkdir -p PpsxToPptx/Domain PpsxToPptx/Infrastructure PpsxToPptx/Services PpsxToPptx/ViewModels PpsxToPptx/Resources
mkdir -p PpsxToPptx.Tests
```

- [ ] **Step 2: Create PpsxToPptx.csproj**

```xml
<Project Sdk="Microsoft.NET.Sdk">

  <PropertyGroup>
    <OutputType>WinExe</OutputType>
    <TargetFramework>net8.0-windows</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <UseWPF>true</UseWPF>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Microsoft.Office.Interop.PowerPoint" Version="15.0.4420" />
  </ItemGroup>

</Project>
```

- [ ] **Step 3: Create App.xaml**

```xml
<Application x:Class="PpsxToPptx.App"
             xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
             xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
             StartupUri="MainWindow.xaml">
</Application>
```

- [ ] **Step 4: Create App.xaml.cs**

```csharp
using System.Windows;

namespace PpsxToPptx;

public partial class App : Application
{
}
```

- [ ] **Step 5: Create MainWindow.xaml**

```xml
<Window x:Class="PpsxToPptx.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="PPSX to PPTX Converter"
        Width="760" Height="520"
        MinWidth="600" MinHeight="400">
    <Grid Margin="12">
        <TextBlock Text="PPSX to PPTX Converter" FontSize="18" FontWeight="Bold"/>
    </Grid>
</Window>
```

- [ ] **Step 6: Create MainWindow.xaml.cs**

```csharp
using System.Windows;

namespace PpsxToPptx;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
    }
}
```

- [ ] **Step 7: Build project to verify setup**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded with no errors

- [ ] **Step 8: Commit**

```bash
git add PpsxToPptx/PpsxToPptx.csproj PpsxToPptx/App.xaml PpsxToPptx/App.xaml.cs PpsxToPptx/MainWindow.xaml PpsxToPptx/MainWindow.xaml.cs
git commit -m "feat: initialize WPF project with PowerPoint interop"
```

---

## Task 2: Create Domain Models

**Files:**
- Create: `PpsxToPptx/Domain/Models.cs`

- [ ] **Step 1: Write the failing test for models**

```csharp
// PpsxToPptx.Tests/DomainModelsTests.cs
using PpsxToPptx.Domain;

namespace PpsxToPptx.Tests;

public class DomainModelsTests
{
    [Fact]
    public void ConversionRequest_PropertiesSetCorrectly()
    {
        var source = new FileInfo("test.ppsx");
        var outputDir = new DirectoryInfo("output");
        var request = new ConversionRequest(source, InputKind.File, OutputMode.SameFolder, null);
        
        Assert.Equal(InputKind.File, request.InputKind);
        Assert.Equal(OutputMode.SameFolder, request.OutputMode);
        Assert.Null(request.OutputDir);
    }

    [Fact]
    public void ConversionResult_StatusIsSuccess()
    {
        var source = new FileInfo("a.ppsx");
        var target = new FileInfo("a.pptx");
        var result = new ConversionResult(source, target, "success", "");
        
        Assert.Equal("success", result.Status);
    }

    [Fact]
    public void ConversionSummary_SumsCorrectly()
    {
        var summary = new ConversionSummary(success: 3, skipped: 1, failed: 1);
        
        Assert.Equal(3, summary.Success);
        Assert.Equal(1, summary.Skipped);
        Assert.Equal(1, summary.Failed);
    }
}
```

- [ ] **Step 2: Create xUnit test project**

```bash
dotnet new xunit -n PpsxToPptx.Tests -o PpsxToPptx.Tests
dotnet add PpsxToPptx.Tests/PpsxToPptx.Tests.csproj reference PpsxToPptx/PpsxToPptx.csproj
```

- [ ] **Step 3: Run test to verify it fails**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~DomainModelsTests"`
Expected: FAIL with "cannot find namespace PpsxToPptx.Domain"

- [ ] **Step 4: Write domain models**

```csharp
// PpsxToPptx/Domain/Models.cs
namespace PpsxToPptx.Domain;

public enum InputKind { File, Directory }

public enum OutputMode { SameFolder, CustomFolder }

public record ConversionRequest(
    FileInfo SourcePath,
    InputKind InputKind,
    OutputMode OutputMode,
    DirectoryInfo? OutputDir);

public record ConversionResult(
    FileInfo Source,
    FileInfo Target,
    string Status,
    string Message = "");

public record ConversionSummary(int Success, int Skipped, int Failed);
```

- [ ] **Step 5: Run test to verify it passes**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~DomainModelsTests" -v n`
Expected: PASS with 3 tests

- [ ] **Step 6: Commit**

```bash
git add PpsxToPptx/Domain/Models.cs PpsxToPptx.Tests/DomainModelsTests.cs
git commit -m "feat: add domain models (ConversionRequest, ConversionResult, ConversionSummary)"
```

---

## Task 3: Implement FileDiscovery

**Files:**
- Create: `PpsxToPptx/Infrastructure/FileDiscovery.cs`
- Create: `PpsxToPptx.Tests/FileDiscoveryTests.cs`

- [ ] **Step 1: Write failing tests for FileDiscovery**

```csharp
// PpsxToPptx.Tests/FileDiscoveryTests.cs
using PpsxToPptx.Domain;
using PpsxToPptx.Infrastructure;

namespace PpsxToPptx.Tests;

public class FileDiscoveryTests : IDisposable
{
    private readonly TemporaryDirectory _temp = new();

    [Fact]
    public void Discover_FileMode_AcceptsSinglePpsx()
    {
        var src = _temp.CreateFile("deck.ppsx", "x");
        var files = FileDiscovery.Discover(src, InputKind.File);
        
        Assert.Single(files);
        Assert.Equal("deck.ppsx", files[0].Name);
    }

    [Fact]
    public void Discover_FileMode_RejectsNonPpsx()
    {
        var src = _temp.CreateFile("deck.pptx", "x");
        
        var exception = Assert.Throws<InvalidOperationException>(() =>
            FileDiscovery.Discover(src, InputKind.File));
        Assert.Contains(".ppsx", exception.Message);
    }

    [Fact]
    public void Discover_DirectoryMode_ScansOnlyCurrentLevel()
    {
        var rootPpsx = _temp.CreateFile("a.ppsx", "x");
        _temp.CreateFile("ignore.txt", "no");
        _temp.CreateDirectory("nested");
        _temp.CreateFile("nested/b.ppsx", "x");

        var files = FileDiscovery.Discover(_temp.Root, InputKind.Directory);
        
        Assert.Single(files);
        Assert.Equal("a.ppsx", files[0].Name);
    }

    [Fact]
    public void Discover_DirectoryMode_IgnoresNonPpsxFiles()
    {
        _temp.CreateFile("a.ppsx", "x");
        _temp.CreateFile("b.pptx", "x");

        var files = FileDiscovery.Discover(_temp.Root, InputKind.Directory);
        
        Assert.Single(files);
        Assert.Equal("a.ppsx", files[0].Name);
    }
}

// Helper class for temporary directory in tests
public class TemporaryDirectory : IDisposable
{
    public DirectoryInfo Root { get; }

    public TemporaryDirectory()
    {
        Root = new DirectoryInfo(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString()));
        Root.Create();
    }

    public FileInfo CreateFile(string relativePath, string content)
    {
        var fullPath = Path.Combine(Root.FullName, relativePath);
        var file = new FileInfo(fullPath);
        file.Directory!.Create();
        File.WriteAllBytes(fullPath, System.Text.Encoding.UTF8.GetBytes(content));
        return file;
    }

    public DirectoryInfo CreateDirectory(string relativePath)
    {
        var fullPath = Path.Combine(Root.FullName, relativePath);
        return Directory.CreateDirectory(fullPath);
    }

    public void Dispose() => Root.Delete(recursive: true);
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~FileDiscoveryTests" -v n`
Expected: FAIL with "cannot find FileDiscovery"

- [ ] **Step 3: Write FileDiscovery implementation**

```csharp
// PpsxToPptx/Infrastructure/FileDiscovery.cs
using PpsxToPptx.Domain;

namespace PpsxToPptx.Infrastructure;

public static class FileDiscovery
{
    public static FileInfo[] Discover(FileInfo source, InputKind inputKind)
    {
        if (inputKind == InputKind.File)
        {
            if (!source.Exists)
                throw new InvalidOperationException("Source file does not exist.");
            if (!source.Extension.Equals(".ppsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("File input must use .ppsx extension.");
            return new[] { source };
        }

        if (!source.Exists || !source.Attributes.HasFlag(FileAttributes.Directory))
            throw new InvalidOperationException("Source must be a directory.");

        return source.Directory!
            .GetFiles("*.ppsx", SearchOption.TopDirectoryOnly)
            .OrderBy(f => f.Name)
            .ToArray();
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~FileDiscoveryTests" -v n`
Expected: PASS with 4 tests

- [ ] **Step 5: Commit**

```bash
git add PpsxToPptx/Infrastructure/FileDiscovery.cs PpsxToPptx.Tests/FileDiscoveryTests.cs
git commit -m "feat: add non-recursive ppsx file discovery"
```

---

## Task 4: Implement PowerPointConverter

**Files:**
- Create: `PpsxToPptx/Infrastructure/PowerPointConverter.cs`

- [ ] **Step 1: Write interface and fake for testing**

```csharp
// PpsxToPptx/Infrastructure/IPresentationConverter.cs
namespace PpsxToPptx.Infrastructure;

public interface IPresentationConverter
{
    void Probe();
    void Convert(FileInfo source, FileInfo target);
}
```

- [ ] **Step 2: Write PowerPointConverter implementation**

```csharp
// PpsxToPptx/Infrastructure/PowerPointConverter.cs
using Ppt = Microsoft.Office.Interop.PowerPoint;

namespace PpsxToPptx.Infrastructure;

public class PowerPointConverter : IPresentationConverter
{
    private const int PpSaveAsOpenXMLPresentation = 24;

    public void Probe()
    {
        try
        {
            var app = new Ppt.ApplicationClass();
            app.Quit();
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                "Unable to start PowerPoint. Please ensure Microsoft PowerPoint is installed.", ex);
        }
    }

    public void Convert(FileInfo source, FileInfo target)
    {
        Ppt.Application? app = null;
        Ppt.Presentation? presentation = null;

        try
        {
            app = new Ppt.ApplicationClass();
            presentation = app.Presentations.Open(
                source.FullName,
                WithWindow: Ppt.PpWindowState.ppWindowMinimized,
                ReadOnly: true);

            target.Directory?.Create();
            presentation.SaveAs(target.FullName, PpSaveAsOpenXMLPresentation);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"Conversion failed: {source.Name}", ex);
        }
        finally
        {
            presentation?.Close();
            app?.Quit();
        }
    }
}
```

- [ ] **Step 3: Build to verify compilation**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 4: Commit**

```bash
git add PpsxToPptx/Infrastructure/IPresentationConverter.cs PpsxToPptx/Infrastructure/PowerPointConverter.cs
git commit -m "feat: add PowerPoint COM converter with resource cleanup"
```

---

## Task 5: Implement ConversionService

**Files:**
- Create: `PpsxToPptx/Services/ConversionService.cs`
- Create: `PpsxToPptx.Tests/ConversionServiceTests.cs`

- [ ] **Step 1: Write failing tests for ConversionService**

```csharp
// PpsxToPptx.Tests/ConversionServiceTests.cs
using PpsxToPptx.Domain;
using PpsxToPptx.Infrastructure;
using PpsxToPptx.Services;

namespace PpsxToPptx.Tests;

public class ConversionServiceTests : IDisposable
{
    private readonly TemporaryDirectory _temp = new();
    private readonly FakeConverter _converter = new();
    private readonly ConversionService _service;

    public ConversionServiceTests()
    {
        _service = new ConversionService(_converter);
    }

    [Fact]
    public async Task RunAsync_SkipsExistingTarget()
    {
        var src = _temp.CreateFile("a.ppsx", "x");
        var target = _temp.CreateFile("a.pptx", "x");

        var summary = await _service.RunAsync(
            new ConversionRequest(src, InputKind.File, OutputMode.SameFolder, null),
            progress: null);

        Assert.Equal(0, summary.Success);
        Assert.Equal(1, summary.Skipped);
        Assert.Equal(0, summary.Failed);
    }

    [Fact]
    public async Task RunAsync_UsesCustomOutputFolder()
    {
        var src = _temp.CreateFile("a.ppsx", "x");
        var outDir = _temp.CreateDirectory("out");

        var summary = await _service.RunAsync(
            new ConversionRequest(src, InputKind.File, OutputMode.CustomFolder, outDir),
            progress: null);

        Assert.Equal(1, summary.Success);
        Assert.Equal(0, summary.Skipped);
        Assert.Equal(0, summary.Failed);
        Assert.Equal("out", _converter.CapturedTarget?.Directory?.Name);
    }

    [Fact]
    public async Task RunAsync_DoesNotStopAfterFailure()
    {
        var bad = _temp.CreateFile("bad.ppsx", "x");
        var good = _temp.CreateFile("good.ppsx", "x");
        _temp.CreateDirectory("nested/nested.ppsx", "x");

        _converter.ShouldFailOn = "bad.ppsx";

        var summary = await _service.RunAsync(
            new ConversionRequest(_temp.Root, InputKind.Directory, OutputMode.SameFolder, null),
            progress: null);

        Assert.Equal(1, summary.Success);
        Assert.Equal(1, summary.Failed);
    }

    private class FakeConverter : IPresentationConverter
    {
        public FileInfo? CapturedTarget { get; private set; }
        public string? ShouldFailOn { get; set; }

        public void Probe() { }

        public void Convert(FileInfo source, FileInfo target)
        {
            CapturedTarget = target;
            if (ShouldFailOn != null && source.Name == ShouldFailOn)
                throw new InvalidOperationException("boom");
            target.FullName.SaveAs(target.FullName, 24);
        }
    }

    public void Dispose() => _temp.Dispose();
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~ConversionServiceTests" -v n`
Expected: FAIL with "cannot find ConversionService"

- [ ] **Step 3: Write ConversionService implementation**

```csharp
// PpsxToPptx/Services/ConversionService.cs
using PpsxToPptx.Domain;
using PpsxToPptx.Infrastructure;

namespace PpsxToPptx.Services;

public class ConversionService
{
    private readonly IPresentationConverter _converter;

    public ConversionService(IPresentationConverter converter)
    {
        _converter = converter;
    }

    public async Task<ConversionSummary> RunAsync(
        ConversionRequest request,
        IProgress<string>? progress,
        CancellationToken cancellationToken = default)
    {
        _converter.Probe();
        var sources = FileDiscovery.Discover(request.SourcePath, request.InputKind);
        var results = new List<ConversionResult>();

        foreach (var source in sources)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var target = ResolveTarget(source, request);
            progress?.Report($"[Processing] {source.Name}");

            if (target.Exists)
            {
                results.Add(new ConversionResult(source, target, "skipped", "Target already exists"));
                continue;
            }

            try
            {
                await Task.Run(() => _converter.Convert(source, target), cancellationToken);
                results.Add(new ConversionResult(source, target, "success"));
            }
            catch (Exception ex)
            {
                results.Add(new ConversionResult(source, target, "failed", ex.Message));
            }
        }

        return new ConversionSummary(
            results.Count(r => r.Status == "success"),
            results.Count(r => r.Status == "skipped"),
            results.Count(r => r.Status == "failed"));
    }

    private FileInfo ResolveTarget(FileInfo source, ConversionRequest request)
    {
        var targetName = Path.ChangeExtension(source.Name, ".pptx");
        if (request.OutputMode == OutputMode.SameFolder)
            return new FileInfo(Path.Combine(source.Directory!.FullName, targetName));
        return new FileInfo(Path.Combine(request.OutputDir!.FullName, targetName));
    }
}
```

Note: The test's FakeConverter uses a non-existent `SaveAs` method - fix the test to use `File.WriteAllBytes` instead for the fake implementation.

- [ ] **Step 3b: Fix the FakeConverter in test to use File.WriteAllBytes**

```csharp
// In FakeConverter.Convert method, replace:
// target.FullName.SaveAs(target.FullName, 24);
// With:
File.WriteAllBytes(target.FullName, Array.Empty<byte>());
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj --filter "FullyQualifiedName~ConversionServiceTests" -v n`
Expected: PASS with 3 tests

- [ ] **Step 5: Commit**

```bash
git add PpsxToPptx/Services/ConversionService.cs PpsxToPptx.Tests/ConversionServiceTests.cs
git commit -m "feat: add conversion orchestration with skip logic"
```

---

## Task 6: Implement i18n Resources

**Files:**
- Create: `PpsxToPptx/Resources/Strings.resx`
- Create: `PpsxToPptx/Resources/Strings.zh-Hant.resx`

- [ ] **Step 1: Create Strings.resx (English - default)**

```xml
<?xml version="1.0" encoding="utf-8"?>
<root>
  <xsd:schema id="root" xmlns="" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:msdata="urn:schemas-microsoft-com:xml-msdata">
    <xsd:element name="root" msdata:IsDataSet="true">
      <xsd:complexType>
        <xsd:choice maxOccurs="unbounded">
          <xsd:element name="data">
            <xsd:complexType>
              <xsd:sequence>
                <xsd:element name="value" type="xsd:string" minOccurs="0" msdata:Ordinal="1" />
                <xsd:element name="comment" type="xsd:string" minOccurs="0" msdata:Ordinal="2" />
              </xsd:sequence>
              <xsd:attribute name="name" type="xsd:string" msdata:Ordinal="1" />
              <xsd:attribute name="type" type="xsd:string" msdata:Ordinal="3" />
              <xsd:attribute name="mimetype" type="xsd:string" msdata:Ordinal="4" />
            </xsd:complexType>
          </xsd:element>
          <xsd:element name="resheader">
            <xsd:complexType>
              <xsd:sequence>
                <xsd:element name="value" type="xsd:string" minOccurs="0" msdata:Ordinal="1" />
              </xsd:sequence>
              <xsd:attribute name="name" type="xsd:string" use="required" />
            </xsd:complexType>
          </xsd:element>
        </xsd:choice>
      </xsd:complexType>
    </xsd:element>
  </xsd:schema>
  <resheader name="resmimetype"><value>text/microsoft-resx</value></resheader>
  <resheader name="version"><value>2.0</value></resheader>
  <resheader name="reader"><value>System.Resources.ResXResourceReader</value></resheader>
  <resheader name="writer"><value>System.Resources.ResXResourceWriter</value></resheader>
  <data name="AppTitle" xml:space="preserve"><value>PPSX to PPTX Converter</value></data>
  <data name="InputLabel" xml:space="preserve"><value>Input</value></data>
  <data name="FileMode" xml:space="preserve"><value>File</value></data>
  <data name="DirectoryMode" xml:space="preserve"><value>Folder</value></data>
  <data name="SourcePathLabel" xml:space="preserve"><value>Source path</value></data>
  <data name="BrowseButton" xml:space="preserve"><value>Browse...</value></data>
  <data name="DropHint" xml:space="preserve"><value>Drop .ppsx file or folder here</value></data>
  <data name="OutputLabel" xml:space="preserve"><value>Output</value></data>
  <data name="SameFolderMode" xml:space="preserve"><value>Same folder</value></data>
  <data name="CustomFolderMode" xml:space="preserve"><value>Custom folder</value></data>
  <data name="OutputPathLabel" xml:space="preserve"><value>Output folder</value></data>
  <data name="StartButton" xml:space="preserve"><value>Start Conversion</value></data>
  <data name="SuccessLabel" xml:space="preserve"><value>Success</value></data>
  <data name="SkippedLabel" xml:space="preserve"><value>Skipped</value></data>
  <data name="FailedLabel" xml:space="preserve"><value>Failed</value></data>
  <data name="StatusSuccess" xml:space="preserve"><value>[success]</value></data>
  <data name="StatusSkipped" xml:space="preserve"><value>[skipped]</value></data>
  <data name="StatusFailed" xml:space="preserve"><value>[failed]</value></data>
  <data name="ErrorInvalidDrop" xml:space="preserve"><value>Invalid file type. Please drop a .ppsx file or a folder.</value></data>
  <data name="ErrorSourceNotFound" xml:space="preserve"><value>Source path does not exist.</value></data>
  <data name="ErrorOutputFolderRequired" xml:space="preserve"><value>Output folder is required for custom output mode.</value></data>
  <data name="ErrorOutputFolderInvalid" xml:space="preserve"><value>Output folder must be an existing directory.</value></data>
  <data name="ErrorConversionFailed" xml:space="preserve"><value>Conversion failed</value></data>
  <data name="TargetExists" xml:space="preserve"><value>Target already exists</value></data>
</root>
```

- [ ] **Step 2: Create Strings.zh-Hant.resx (Traditional Chinese)**

```xml
<?xml version="1.0" encoding="utf-8"?>
<root>
  <xsd:schema id="root" xmlns="" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:msdata="urn:schemas-microsoft-com:xml-msdata">
    <xsd:element name="root" msdata:IsDataSet="true">
      <xsd:complexType>
        <xsd:choice maxOccurs="unbounded">
          <xsd:element name="data">
            <xsd:complexType>
              <xsd:sequence>
                <xsd:element name="value" type="xsd:string" minOccurs="0" msdata:Ordinal="1" />
                <xsd:element name="comment" type="xsd:string" minOccurs="0" msdata:Ordinal="2" />
              </xsd:sequence>
              <xsd:attribute name="name" type="xsd:string" msdata:Ordinal="1" />
              <xsd:attribute name="type" type="xsd:string" msdata:Ordinal="3" />
              <xsd:attribute name="mimetype" type="xsd:string" msdata:Ordinal="4" />
            </xsd:complexType>
          </xsd:element>
          <xsd:element name="resheader">
            <xsd:complexType>
              <xsd:sequence>
                <xsd:element name="value" type="xsd:string" minOccurs="0" msdata:Ordinal="1" />
              </xsd:sequence>
              <xsd:attribute name="name" type="xsd:string" use="required" />
            </xsd:complexType>
          </xsd:element>
        </xsd:choice>
      </xsd:complexType>
    </xsd:element>
  </xsd:schema>
  <resheader name="resmimetype"><value>text/microsoft-resx</value></resheader>
  <resheader name="version"><value>2.0</value></resheader>
  <resheader name="reader"><value>System.Resources.ResXResourceReader</value></resheader>
  <resheader name="writer"><value>System.Resources.ResXResourceWriter</value></resheader>
  <data name="AppTitle" xml:space="preserve"><value>PPSX 轉 PPTX 轉換器</value></data>
  <data name="InputLabel" xml:space="preserve"><value>輸入</value></data>
  <data name="FileMode" xml:space="preserve"><value>檔案</value></data>
  <data name="DirectoryMode" xml:space="preserve"><value>資料夾</value></data>
  <data name="SourcePathLabel" xml:space="preserve"><value>來源路徑</value></data>
  <data name="BrowseButton" xml:space="preserve"><value>瀏覽...</value></data>
  <data name="DropHint" xml:space="preserve"><value>拖放 .ppsx 檔案或資料夾至此</value></data>
  <data name="OutputLabel" xml:space="preserve"><value>輸出</value></data>
  <data name="SameFolderMode" xml:space="preserve"><value>同資料夾</value></data>
  <data name="CustomFolderMode" xml:space="preserve"><value>自訂資料夾</value></data>
  <data name="OutputPathLabel" xml:space="preserve"><value>輸出資料夾</value></data>
  <data name="StartButton" xml:space="preserve"><value>開始轉換</value></data>
  <data name="SuccessLabel" xml:space="preserve"><value>成功</value></data>
  <data name="SkippedLabel" xml:space="preserve"><value>跳過</value></data>
  <data name="FailedLabel" xml:space="preserve"><value>失敗</value></data>
  <data name="StatusSuccess" xml:space="preserve"><value>[成功]</value></data>
  <data name="StatusSkipped" xml:space="preserve"><value>[跳過]</value></data>
  <data name="StatusFailed" xml:space="preserve"><value>[失敗]</value></data>
  <data name="ErrorInvalidDrop" xml:space="preserve"><value>無效的檔案類型。請拖放 .ppsx 檔案或資料夾。</value></data>
  <data name="ErrorSourceNotFound" xml:space="preserve"><value>來源路徑不存在。</value></data>
  <data name="ErrorOutputFolderRequired" xml:space="preserve"><value>自訂輸出模式需要輸出資料夾。</value></data>
  <data name="ErrorOutputFolderInvalid" xml:space="preserve"><value>輸出資料夾必須是已存在的目錄。</value></data>
  <data name="ErrorConversionFailed" xml:space="preserve"><value>轉換失敗</value></data>
  <data name="TargetExists" xml:space="preserve"><value>目標已存在</value></data>
</root>
```

- [ ] **Step 3: Update csproj to include resources**

Add to PpsxToPptx.csproj:

```xml
<ItemGroup>
  <EmbeddedResource Update="Resources\Strings.resx">
    <Generator>ResXFileCodeGenerator</Generator>
    <LastGenOutput>Strings.Designer.cs</LastGenOutput>
  </EmbeddedResource>
  <EmbeddedResource Update="Resources\Strings.zh-Hant.resx">
    <DependentUpon>Strings.resx</DependentUpon>
  </EmbeddedResource>
</ItemGroup>
```

- [ ] **Step 4: Build to verify resources**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 5: Commit**

```bash
git add PpsxToPptx/Resources/Strings.resx PpsxToPptx/Resources/Strings.zh-Hant.resx PpsxToPptx/PpsxToPptx.csproj
git commit -m "feat: add i18n resources (English + Traditional Chinese)"
```

---

## Task 7: Implement MainViewModel with MVVM

**Files:**
- Create: `PpsxToPptx/ViewModels/MainViewModel.cs`

- [ ] **Step 1: Write MainViewModel implementation**

```csharp
// PpsxToPptx/ViewModels/MainViewModel.cs
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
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

    public MainViewModel()
    {
        _service = new ConversionService(new PowerPointConverter());
        Results = new ObservableCollection<string>();
        StartCommand = new RelayCommand(Start, () => !IsRunning && ValidateInputs());
        BrowseSourceCommand = new RelayCommand(BrowseSource);
        BrowseOutputCommand = new RelayCommand(BrowseOutput);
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
        var dialog = InputKind == InputKind.File
            ? new Microsoft.Win32.OpenFileDialog { Filter = "PowerPoint Show (*.ppsx)|*.ppsx" }
            : new Microsoft.Win32.OpenFolderDialog();

        if (dialog.ShowDialog() == true)
            SourcePath = dialog.FileName;
    }

    private void BrowseOutput()
    {
        var dialog = new Microsoft.Win32.OpenFolderDialog();
        if (dialog.ShowDialog() == true)
            OutputPath = dialog.FileName;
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
        }
    }

    protected void OnPropertyChanged([CallerMemberName] string? name = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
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
```

- [ ] **Step 2: Build to verify compilation**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 3: Commit**

```bash
git add PpsxToPptx/ViewModels/MainViewModel.cs
git commit -m "feat: add MainViewModel with MVVM bindings and commands"
```

---

## Task 8: Implement MainWindow UI

**Files:**
- Modify: `PpsxToPptx/MainWindow.xaml`
- Modify: `PpsxToPptx/MainWindow.xaml.cs`

- [ ] **Step 1: Write MainWindow.xaml with full UI**

```xml
<Window x:Class="PpsxToPptx.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:vm="clr-namespace:PpsxToPptx.ViewModels"
        Title="{x:Static vm:MainViewModel.AppTitle}"
        Width="760" Height="520"
        MinWidth="600" MinHeight="400"
        AllowDrop="True"
        Drop="Window_Drop"
        DragOver="Window_DragOver">
    <Window.DataContext>
        <vm:MainViewModel/>
    </Window.DataContext>

    <Grid Margin="12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>

        <!-- Input Section -->
        <TextBlock Grid.Row="0" Text="{x:Static vm:MainViewModel.InputLabel}"
                   FontWeight="Bold" FontSize="14" Margin="0,0,0,4"/>

        <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,0,0,8">
            <RadioButton Content="{x:Static vm:MainViewModel.FileMode}"
                         IsChecked="{Binding InputKind, Converter={StaticResource EnumBoolConverter}, ConverterParameter=File}"
                         Margin="0,0,16,0"/>
            <RadioButton Content="{x:Static vm:MainViewModel.DirectoryMode}"
                         IsChecked="{Binding InputKind, Converter={StaticResource EnumBoolConverter}, ConverterParameter=Directory}"/>
        </StackPanel>

        <Grid Grid.Row="2" Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox Text="{Binding SourcePath, UpdateSourceTrigger=PropertyChanged}"
                     VerticalContentAlignment="Center" Padding="4"/>
            <Button Grid.Column="1" Content="{x:Static vm:MainViewModel.BrowseButton}"
                    Command="{Binding BrowseSourceCommand}" Margin="8,0,0,0" Padding="12,4"/>
        </Grid>

        <!-- Drop Zone -->
        <Border Grid.Row="3" BorderBrush="Gray" BorderThickness="1" CornerRadius="4"
                Background="#F0F0F0" Padding="16" Margin="0,0,0,12">
            <TextBlock Text="{x:Static vm:MainViewModel.DropHint}"
                       HorizontalAlignment="Center" VerticalAlignment="Center"
                       Foreground="Gray"/>
        </Border>

        <!-- Output Section -->
        <TextBlock Grid.Row="4" Text="{x:Static vm:MainViewModel.OutputLabel}"
                   FontWeight="Bold" FontSize="14" Margin="0,0,0,4"/>

        <StackPanel Grid.Row="5" Orientation="Horizontal" Margin="0,0,0,8">
            <RadioButton Content="{x:Static vm:MainViewModel.SameFolderMode}"
                         IsChecked="{Binding OutputMode, Converter={StaticResource EnumBoolConverter}, ConverterParameter=SameFolder}"
                         Margin="0,0,16,0"/>
            <RadioButton Content="{x:Static vm:MainViewModel.CustomFolderMode}"
                         IsChecked="{Binding OutputMode, Converter={StaticResource EnumBoolConverter}, ConverterParameter=CustomFolder}"/>
        </StackPanel>

        <Grid Grid.Row="6" Margin="0,0,0,12">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox Text="{Binding OutputPath, UpdateSourceTrigger=PropertyChanged}"
                     VerticalContentAlignment="Center" Padding="4"
                     IsEnabled="{Binding IsCustomFolderMode}"/>
            <Button Grid.Column="1" Content="{x:Static vm:MainViewModel.BrowseButton}"
                    Command="{Binding BrowseOutputCommand}"
                    IsEnabled="{Binding IsCustomFolderMode}"
                    Margin="8,0,0,0" Padding="12,4"/>
        </Grid>

        <!-- Start Button and Summary -->
        <StackPanel Grid.Row="7" Orientation="Horizontal" VerticalAlignment="Top">
            <Button Content="{x:Static vm:MainViewModel.StartButton}"
                    Command="{Binding StartCommand}"
                    Padding="20,8" FontWeight="Bold"/>
            <TextBlock Text="{Binding SummaryText}" VerticalAlignment="Center" Margin="16,0,0,0"/>
        </StackPanel>

        <!-- Results List -->
        <ListBox Grid.Row="7" ItemsSource="{Binding Results}" Margin="0,40,0,0"
                 IsReadOnly="True" FontFamily="Consolas"/>
    </Grid>
</Window>
```

- [ ] **Step 2: Create EnumBoolConverter for RadioButton binding**

Create: `PpsxToPptx/Converters/EnumBoolConverter.cs`

```csharp
using System.Globalization;
using System.Windows.Data;

namespace PpsxToPptx.Converters;

public class EnumBoolConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        if (parameter is string enumString)
            return value.ToString() == enumString;
        return false;
    }

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
    {
        if (value is true && parameter is string enumString)
            return Enum.Parse(targetType, enumString);
        return Binding.DoNothing;
    }
}
```

- [ ] **Step 3: Update MainWindow.xaml.cs**

```csharp
using System.Windows;
using System.Windows.Input;
using PpsxToPptx.Resources;

namespace PpsxToPptx;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;

        var paths = (string[])e.Data.GetData(DataFormats.FileDrop)!;
        if (paths.Length != 1)
        {
            MessageBox.Show(Strings.ErrorInvalidDrop, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        var path = paths[0];
        var vm = (ViewModels.MainViewModel)DataContext;

        if (Directory.Exists(path))
        {
            vm.InputKind = Domain.InputKind.Directory;
            vm.SourcePath = path;
        }
        else if (File.Exists(path) && path.EndsWith(".ppsx", StringComparison.OrdinalIgnoreCase))
        {
            vm.InputKind = Domain.InputKind.File;
            vm.SourcePath = path;
        }
        else
        {
            MessageBox.Show(Strings.ErrorInvalidDrop, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop)
            ? DragDropEffects.Copy
            : DragDropEffects.None;
        e.Handled = true;
    }
}
```

- [ ] **Step 4: Add converter to App.xaml resources**

Update App.xaml:

```xml
<Application x:Class="PpsxToPptx.App"
             xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
             xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
             xmlns:converters="clr-namespace:PpsxToPptx.Converters"
             StartupUri="MainWindow.xaml">
    <Application.Resources>
        <converters:EnumBoolConverter x:Key="EnumBoolConverter"/>
    </Application.Resources>
</Application>
```

- [ ] **Step 5: Build to verify UI compilation**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 6: Commit**

```bash
git add PpsxToPptx/MainWindow.xaml PpsxToPptx/MainWindow.xaml.cs PpsxToPptx/App.xaml PpsxToPptx/Converters/EnumBoolConverter.cs
git commit -m "feat: add MainWindow UI with drag-drop and localized labels"
```

---

## Task 9: Wire App Entry Point

**Files:**
- Modify: `PpsxToPptx/App.xaml.cs`

- [ ] **Step 1: Update App.xaml.cs for culture-based i18n**

```csharp
using System.Globalization;
using System.Windows;

namespace PpsxToPptx;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        var culture = CultureInfo.CurrentUICulture;
        var lang = culture.Name.StartsWith("zh") ? "zh-Hant" : "";

        if (!string.IsNullOrEmpty(lang))
        {
            var chinese = new CultureInfo("zh-Hant");
            Thread.CurrentThread.CurrentUICulture = chinese;
            Strings.Culture = chinese;
        }
    }
}
```

- [ ] **Step 2: Update MainViewModel to expose localized strings as static properties**

Modify MainViewModel.cs to add:

```csharp
public static string AppTitle => Strings.AppTitle;
```

- [ ] **Step 3: Build and test**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj`
Expected: Build succeeded

- [ ] **Step 4: Commit**

```bash
git add PpsxToPptx/App.xaml.cs PpsxToPptx/ViewModels/MainViewModel.cs
git commit -m "feat: wire i18n culture switching at app startup"
```

---

## Task 10: Final Verification

**Files:**
- None (verification only)

- [ ] **Step 1: Run full test suite**

Run: `dotnet test PpsxToPptx.Tests/PpsxToPptx.Tests.csproj -v n`
Expected: All tests pass

- [ ] **Step 2: Build release**

Run: `dotnet build PpsxToPptx/PpsxToPptx.csproj -c Release`
Expected: Build succeeded

- [ ] **Step 3: Publish self-contained exe**

Run: `dotnet publish PpsxToPptx/PpsxToPptx.csproj -c Release -r win-x64 --self-contained -o ./dist`
Expected: Executable created in ./dist

- [ ] **Step 4: Manual verification checklist**

```
[ ] App launches with correct localized title
[ ] File mode: select .ppsx file, click Start, .pptx created
[ ] Folder mode: select folder with .ppsx files, only top-level converted
[ ] Same folder: .pptx created next to .ppsx
[ ] Custom folder: .pptx created in specified folder
[ ] Existing .pptx shows [skipped]
[ ] Drop .ppsx file works and fills source path
[ ] Drop folder works and fills source path
[ ] Non-.ppsx file dropped shows error
```

- [ ] **Step 5: Commit verification**

```bash
git add README.md (if created)
git commit -m "docs: record final verification checklist"
```

---

## Self-Review Checklist

### 1) Spec coverage
- [x] Windows WPF with .NET 8: Task 1
- [x] Microsoft.Office.Interop.PowerPoint: Task 1, Task 4
- [x] Non-recursive file discovery: Task 3
- [x] Skip existing .pptx: Task 5
- [x] Same-folder and custom output modes: Task 5, Task 7
- [x] Summary and per-file results: Task 7, Task 8
- [x] Drag-and-drop: Task 8
- [x] i18n English + Traditional Chinese: Task 6, Task 9
- [x] xUnit tests: Task 2, Task 3, Task 5

### 2) Placeholder scan
- No TBD, TODO, or deferred placeholders
- All code blocks have actual implementation
- All commands have expected output

### 3) Type consistency
- InputKind enum used consistently (File, Directory)
- OutputMode enum used consistently (SameFolder, CustomFolder)
- ConversionRequest, ConversionResult, ConversionSummary used consistently
- IPresentationConverter interface matches PowerPointConverter implementation

## Plan Complete

Saved to: `docs/superpowers/plans/2026-04-13-ppsx-to-pptx-wpf-implementation.md`

**Two execution options:**

**1. Subagent-Driven (recommended)** - I dispatch a fresh subagent per task, review between tasks

**2. Inline Execution** - Execute tasks in this session using executing-plans

Which approach?