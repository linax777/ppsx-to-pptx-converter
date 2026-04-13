using System.IO;
using System.Windows;
using System.Windows.Input;
using PpsxToPptx.Resources;

namespace PpsxToPptx;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.MainViewModel();
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;

        var paths = (string[])e.Data.GetData(DataFormats.FileDrop)!;
        if (paths.Length != 1)
        {
            MessageBox.Show(Strings.ErrorInvalidDrop, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        var path = paths[0];
        var vm = (ViewModels.MainViewModel)DataContext;

        if (Directory.Exists(path))
        {
            vm.InputKind = Domain.InputKind.Directory;
            vm.SourcePath = path;
        }
        else if (File.Exists(path) && path.EndsWith(".ppsx", StringComparison.OrdinalIgnoreCase))
        {
            vm.InputKind = Domain.InputKind.File;
            vm.SourcePath = path;
        }
        else
        {
            MessageBox.Show(Strings.ErrorInvalidDrop, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop)
            ? DragDropEffects.Copy
            : DragDropEffects.None;
        e.Handled = true;
    }
}
