using System.IO;
using System.Runtime.InteropServices;

namespace PpsxToPptx.Infrastructure;

public static class ExceptionMessageFormatter
{
    public static string Format(Exception? ex)
    {
        if (ex is null)
            return "Unknown error";

        var parts = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);

        for (var current = ex; current is not null; current = current.InnerException)
        {
            var message = string.IsNullOrWhiteSpace(current.Message)
                ? current.GetType().Name
                : current.Message.Trim();

            if (current is FileNotFoundException fileNotFound && !string.IsNullOrWhiteSpace(fileNotFound.FileName))
                message = $"{message} ({fileNotFound.FileName})";

            if (current is COMException)
                message = $"{message} (0x{current.HResult:X8})";

            if (seen.Add(message))
                parts.Add(message);
        }

        return parts.Count == 0 ? ex.GetType().Name : string.Join(" | ", parts);
    }
}
