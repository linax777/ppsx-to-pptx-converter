using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using PpsxToPptx.Converters;
using PpsxToPptx.ViewModels;

namespace PpsxToPptx.Tests;

public class MainWindowTests
{
    [Fact]
    public void MainWindow_SetsDataContextToMainViewModel()
    {
        RunInSta(() =>
        {
            var window = new MainWindow();
            Assert.IsType<MainViewModel>(window.DataContext);
        });
    }

    [Fact]
    public void LanguageMenu_UsesMenuItemsAsOptions()
    {
        RunInSta(() =>
        {
            var window = new MainWindow();
            var dock = Assert.IsType<DockPanel>(window.Content);
            var menu = Assert.IsType<Menu>(dock.Children[0]);
            var languageMenu = Assert.IsType<MenuItem>(menu.Items[1]);

            Assert.All(languageMenu.Items.Cast<object>(), item => Assert.IsType<MenuItem>(item));
        });
    }

    [Fact]
    public void LanguageMenuHeader_UpdatesAfterLanguageSwitch()
    {
        RunInSta(() =>
        {
            LocalizationManager.SetCulture("en-US");

            var window = new MainWindow();
            var vm = Assert.IsType<MainViewModel>(window.DataContext);
            var dock = Assert.IsType<DockPanel>(window.Content);
            var menu = Assert.IsType<Menu>(dock.Children[0]);
            var languageMenu = Assert.IsType<MenuItem>(menu.Items[1]);

            Assert.Equal("_Language", languageMenu.Header?.ToString());

            vm.SwitchToChineseCommand.Execute(null);

            Assert.Equal("_語言", languageMenu.Header?.ToString());
        });
    }

    [Fact]
    public void MainContentLabel_UpdatesAfterLanguageSwitch()
    {
        RunInSta(() =>
        {
            LocalizationManager.SetCulture("en-US");

            var window = new MainWindow();
            var vm = Assert.IsType<MainViewModel>(window.DataContext);
            var dock = Assert.IsType<DockPanel>(window.Content);
            var grid = Assert.IsType<Grid>(dock.Children[1]);
            var inputLabel = Assert.IsType<TextBlock>(
                grid.Children.Cast<UIElement>()
                    .First(child => child is TextBlock text && Grid.GetRow(text) == 0));

            window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            Assert.Equal("Input", inputLabel.Text);

            vm.SwitchToChineseCommand.Execute(null);
            window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.Equal("輸入", inputLabel.Text);
        });
    }

    private static void RunInSta(Action action)
    {
        Exception? error = null;

        var thread = new Thread(() =>
        {
            try
            {
                if (Application.Current is null)
                {
                    var app = new Application();
                    app.Resources.Add("EnumBoolConverter", new EnumBoolConverter());
                }

                action();
            }
            catch (Exception ex)
            {
                error = ex;
            }
        });

        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();

        if (error is not null)
            ExceptionDispatchInfo.Capture(error).Throw();
    }
}
