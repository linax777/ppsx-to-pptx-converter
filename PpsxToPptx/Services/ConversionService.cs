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
        try
        {
            _converter.Probe();
        }
        catch (Exception ex)
        {
            var detail = ExceptionMessageFormatter.Format(ex);
            progress?.Report($"[failed] startup: {detail}");
            throw new InvalidOperationException(detail, ex);
        }

        FileSystemInfo sourcePath = request.InputKind == InputKind.File
            ? new FileInfo(request.SourcePath.FullName)
            : new DirectoryInfo(request.SourcePath.FullName);
        FileInfo[] sources;
        try
        {
            sources = FileDiscovery.Discover(sourcePath, request.InputKind);
        }
        catch (Exception ex)
        {
            var detail = ExceptionMessageFormatter.Format(ex);
            progress?.Report($"[failed] input: {detail}");
            throw new InvalidOperationException(detail, ex);
        }

        var results = new List<ConversionResult>();

        foreach (var source in sources)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var target = ResolveTarget(source, request);
            progress?.Report($"[processing] {source.Name} -> {target.Name}");

            if (target.Exists)
            {
                results.Add(new ConversionResult(source, target, "skipped", "Target already exists"));
                progress?.Report($"[skipped] {target.Name}: Target already exists");
                continue;
            }

            try
            {
                await Task.Run(() => _converter.Convert(source, target), cancellationToken);
                results.Add(new ConversionResult(source, target, "success"));
                progress?.Report($"[success] {target.Name}");
            }
            catch (Exception ex)
            {
                var detail = ExceptionMessageFormatter.Format(ex);
                results.Add(new ConversionResult(source, target, "failed", detail));
                progress?.Report($"[failed] {target.Name}: {detail}");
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
