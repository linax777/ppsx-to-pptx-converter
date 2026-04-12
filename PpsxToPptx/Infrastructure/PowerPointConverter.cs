using System.IO;
using Ppt = Microsoft.Office.Interop.PowerPoint;

namespace PpsxToPptx.Infrastructure;

public class PowerPointConverter : IPresentationConverter
{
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
        dynamic app = null;
        dynamic presentation = null;

        try
        {
            app = new Ppt.ApplicationClass();
            presentation = app.Presentations.Open(
                source.FullName,
                WithWindow: 0,
                ReadOnly: -1);

            target.Directory?.Create();
            presentation.SaveAs(
                target.FullName,
                24);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"Conversion failed: {source.Name}", ex);
        }
        finally
        {
            if (presentation != null) presentation.Close();
            if (app != null) app.Quit();
        }
    }
}
