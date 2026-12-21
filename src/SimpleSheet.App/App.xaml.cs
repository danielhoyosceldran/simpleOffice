using Microsoft.UI.Xaml;

namespace SimpleSheet.App;

public partial class App : Application
{
    private MainWindow? _window;

    public App()
    {
        InitializeComponent();
        UnhandledException += (_, e) =>
        {
            e.Handled = true;
            _window?.ShowError("Se ha producido un error inesperado", e.Exception);
        };
    }

    protected override void OnLaunched(LaunchActivatedEventArgs args)
    {
        var path = Environment.GetCommandLineArgs().Skip(1).FirstOrDefault(File.Exists);
        _window = new MainWindow(path);
        _window.Activate();
    }
}
