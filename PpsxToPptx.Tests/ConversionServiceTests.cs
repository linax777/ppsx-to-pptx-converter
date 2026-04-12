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
            File.WriteAllBytes(target.FullName, Array.Empty<byte>());
        }
    }

    public void Dispose() => _temp.Dispose();
}