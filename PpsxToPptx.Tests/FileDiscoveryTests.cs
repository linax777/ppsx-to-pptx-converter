using PpsxToPptx.Domain;
using PpsxToPptx.Infrastructure;

namespace PpsxToPptx.Tests;

public class FileDiscoveryTests : IDisposable
{
    private readonly TemporaryDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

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
