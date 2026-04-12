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