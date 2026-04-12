using System.Globalization;
using System.Windows;
using PpsxToPptx.Resources;

namespace PpsxToPptx;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        var culture = CultureInfo.CurrentUICulture;
        
        if (culture.Name.StartsWith("zh"))
        {
            var chinese = new CultureInfo("zh-Hant");
            Thread.CurrentThread.CurrentUICulture = chinese;
            Thread.CurrentThread.CurrentCulture = chinese;
            Strings.Culture = chinese;
        }
    }
}