using System.IO;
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