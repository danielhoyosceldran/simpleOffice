using Microsoft.UI.Xaml;

namespace SimpleDocs.App;

public partial class DocsApp : Application
{
    private DocsWindow? _window;

    public DocsApp()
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
        _window = new DocsWindow(SimpleOffice.Common.WindowSetup.FileFromCommandLine());
        _window.Activate();
    }
}
