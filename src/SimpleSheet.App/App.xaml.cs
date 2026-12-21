using Microsoft.UI.Xaml;
using SimpleOffice.Localization;

namespace SimpleSheet.App;

public partial class App : Application
{
    private MainWindow? _window;

    public App()
    {
        Loc.Initialize();   // antes de crear ninguna ventana
        InitializeComponent();
        UnhandledException += (_, e) =>
        {
            e.Handled = true;
            _window?.ShowError(Loc.T("Common.UnexpectedError"), e.Exception);
        };
    }

    protected override void OnLaunched(LaunchActivatedEventArgs args)
    {
        var path = SimpleOffice.Common.WindowSetup.FileFromCommandLine();
        _window = new MainWindow(path);
        _window.Activate();
    }
}
