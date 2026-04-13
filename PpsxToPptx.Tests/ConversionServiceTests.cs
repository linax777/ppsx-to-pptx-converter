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

        _converter.ShouldFailOn = "bad.ppsx";

        var summary = await _service.RunAsync(
            new ConversionRequest(_temp.Root, InputKind.Directory, OutputMode.SameFolder, null),
            progress: null);

        Assert.Equal(1, summary.Success);
        Assert.Equal(1, summary.Failed);
    }

    [Fact]
    public async Task RunAsync_DirectoryInput_NormalizesSourcePathType()
    {
        _temp.CreateFile("a.ppsx", "x");

        var request = new ConversionRequest(
            new FileInfo(_temp.Root.FullName),
            InputKind.Directory,
            OutputMode.SameFolder,
            null);

        var summary = await _service.RunAsync(request, progress: null);

        Assert.Equal(1, summary.Success);
        Assert.Equal(0, summary.Skipped);
        Assert.Equal(0, summary.Failed);
    }

    [Fact]
    public async Task RunAsync_ReportsFailureDetailToProgress()
    {
        var src = _temp.CreateFile("a.ppsx", "x");
        _converter.ShouldFailOn = "a.ppsx";
        var progress = new CapturingProgress();

        var summary = await _service.RunAsync(
            new ConversionRequest(src, InputKind.File, OutputMode.SameFolder, null),
            progress);

        Assert.Equal(0, summary.Success);
        Assert.Equal(0, summary.Skipped);
        Assert.Equal(1, summary.Failed);
        Assert.Contains(progress.Messages, message => message.Contains("boom"));
    }

    [Fact]
    public async Task RunAsync_ReportsSuccessWithTargetPptxName()
    {
        var src = _temp.CreateFile("demo.ppsx", "x");
        var progress = new CapturingProgress();

        var summary = await _service.RunAsync(
            new ConversionRequest(src, InputKind.File, OutputMode.SameFolder, null),
            progress);

        Assert.Equal(1, summary.Success);
        Assert.Contains(progress.Messages, message =>
            message.Contains("[success]") &&
            message.Contains("demo.pptx"));
    }

    [Fact]
    public async Task RunAsync_ProcessingLog_ShowsSourceAndTargetNames()
    {
        var src = _temp.CreateFile("demo.ppsx", "x");
        var progress = new CapturingProgress();

        var summary = await _service.RunAsync(
            new ConversionRequest(src, InputKind.File, OutputMode.SameFolder, null),
            progress);

        Assert.Equal(1, summary.Success);
        Assert.Contains(progress.Messages, message =>
            message.StartsWith("[processing]", StringComparison.OrdinalIgnoreCase) &&
            message.Contains("demo.ppsx") &&
            message.Contains("demo.pptx") &&
            message.Contains("->"));
    }

    [Fact]
    public async Task RunAsync_ProbeFailure_ThrowsWithFormattedMessage()
    {
        var src = _temp.CreateFile("a.ppsx", "x");
        _converter.ProbeException = new EmptyMessageException();
        var progress = new CapturingProgress();

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() =>
            _service.RunAsync(
                new ConversionRequest(src, InputKind.File, OutputMode.SameFolder, null),
                progress));

        Assert.Contains(nameof(EmptyMessageException), ex.Message);
        Assert.Contains(progress.Messages, message => message.Contains(nameof(EmptyMessageException)));
    }

    private class FakeConverter : IPresentationConverter
    {
        public FileInfo? CapturedTarget { get; private set; }
        public string? ShouldFailOn { get; set; }
        public Exception? ProbeException { get; set; }

        public void Probe()
        {
            if (ProbeException is not null)
                throw ProbeException;
        }

        public void Convert(FileInfo source, FileInfo target)
        {
            CapturedTarget = target;
            if (ShouldFailOn != null && source.Name == ShouldFailOn)
                throw new InvalidOperationException("boom");
            File.WriteAllBytes(target.FullName, Array.Empty<byte>());
        }
    }

    private class CapturingProgress : IProgress<string>
    {
        public List<string> Messages { get; } = new();

        public void Report(string value)
        {
            Messages.Add(value);
        }
    }

    private class EmptyMessageException : Exception
    {
        public override string Message => string.Empty;
    }

    public void Dispose() => _temp.Dispose();
}
