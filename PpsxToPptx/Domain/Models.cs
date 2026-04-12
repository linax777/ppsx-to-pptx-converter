using System.IO;

namespace PpsxToPptx.Domain;

public enum InputKind { File, Directory }

public enum OutputMode { SameFolder, CustomFolder }

public record ConversionRequest(
    FileSystemInfo SourcePath,
    InputKind InputKind,
    OutputMode OutputMode,
    DirectoryInfo? OutputDir);

public record ConversionResult(
    FileInfo Source,
    FileInfo Target,
    string Status,
    string Message = "");

public record ConversionSummary(int Success, int Skipped, int Failed);