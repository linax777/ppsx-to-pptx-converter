using System.IO;
namespace PpsxToPptx.Infrastructure;

public interface IPresentationConverter
{
    void Probe();
    void Convert(FileInfo source, FileInfo target);
}
