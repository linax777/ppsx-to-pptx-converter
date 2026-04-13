using System.IO;
using System.Runtime.InteropServices;

namespace PpsxToPptx.Infrastructure;

public class PowerPointConverter : IPresentationConverter
{
    private const int MsoFalse = 0;
    private const int MsoTrue = -1;
    private const int PpSaveAsOpenXMLPresentation = 24;

    public void Probe()
    {
        dynamic? app = null;
        try
        {
            app = CreatePowerPointApplication();
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                "Unable to start PowerPoint. Please ensure Microsoft PowerPoint is installed.", ex);
        }
        finally
        {
            SafeQuitAndRelease(app);
        }
    }

    public void Convert(FileInfo source, FileInfo target)
    {
        if (!source.Exists)
            throw new FileNotFoundException("Source file does not exist.", source.FullName);

        dynamic? app = null;
        dynamic? presentation = null;

        try
        {
            app = CreatePowerPointApplication();
            presentation = app.Presentations.Open(
                source.FullName,
                MsoTrue,
                MsoFalse,
                MsoFalse);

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
            if (presentation != null)
            {
                try
                {
                    presentation.Close();
                }
                finally
                {
                    Marshal.FinalReleaseComObject(presentation);
                }
            }

            SafeQuitAndRelease(app);
        }
    }

    private static dynamic CreatePowerPointApplication()
    {
        var appType = Type.GetTypeFromProgID("PowerPoint.Application");
        if (appType is null)
            throw new InvalidOperationException("PowerPoint.Application COM type is not registered.");

        return Activator.CreateInstance(appType)
            ?? throw new InvalidOperationException("Failed to create PowerPoint COM application instance.");
    }

    private static void SafeQuitAndRelease(dynamic? app)
    {
        if (app == null)
            return;

        try
        {
            app.Quit();
        }
        finally
        {
            Marshal.FinalReleaseComObject(app);
        }
    }
}
