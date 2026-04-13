using System.IO;
using System.Runtime.InteropServices;
using Ppt = Microsoft.Office.Interop.PowerPoint;

namespace PpsxToPptx.Infrastructure;

public class PowerPointConverter : IPresentationConverter
{
    private const int MsoFalse = 0;
    private const int MsoTrue = -1;
    private const int PpSaveAsOpenXMLPresentation = 24;

    public void Probe()
    {
        try
        {
            dynamic app = new Ppt.ApplicationClass();
            app.Quit();
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                "Unable to start PowerPoint. Please ensure Microsoft PowerPoint is installed.", ex);
        }
    }

    public void Convert(FileInfo source, FileInfo target)
    {
        dynamic? app = null;
        dynamic? presentation = null;

        try
        {
            app = new Ppt.ApplicationClass();
            presentation = app.Presentations.Open(
                source.FullName,
                WithWindow: MsoFalse,
                ReadOnly: MsoTrue);

            target.Directory?.Create();
            presentation.SaveAs(
                target.FullName,
                PpSaveAsOpenXMLPresentation);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"Conversion failed: {source.Name}", ex);
        }
        finally
        {
            presentation?.Close();
            app?.Quit();
            if (app != null)
                Marshal.FinalReleaseComObject(app);
        }
    }
}
