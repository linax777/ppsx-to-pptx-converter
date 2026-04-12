using System.IO;
using PpsxToPptx.Domain;

namespace PpsxToPptx.Infrastructure;

public static class FileDiscovery
{
    public static FileInfo[] Discover(FileSystemInfo source, InputKind inputKind)
    {
        if (inputKind == InputKind.File)
        {
            var file = (FileInfo)source;
            if (!file.Exists)
                throw new InvalidOperationException("Source file does not exist.");
            if (!file.Extension.Equals(".ppsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("File input must use .ppsx extension.");
            return new[] { file };
        }

        var dir = (DirectoryInfo)source;
        if (!dir.Exists || !dir.Attributes.HasFlag(FileAttributes.Directory))
            throw new InvalidOperationException("Source must be a directory.");

        return dir.GetFiles("*.ppsx", SearchOption.TopDirectoryOnly)
            .OrderBy(f => f.Name)
            .ToArray();
    }
}
