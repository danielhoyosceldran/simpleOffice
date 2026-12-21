using Microsoft.UI.Xaml;
using SimpleOffice.Localization;

namespace SimpleDocs.App;

public partial class DocsApp : Application
{
    private DocsWindow? _window;

    public DocsApp()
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
        // simpleDocs.exe documento.docx --pdf salida.pdf  → exporta a PDF y se cierra.
        var argv = Environment.GetCommandLineArgs();
        int pdf = Array.FindIndex(argv, a => a.Equals("--pdf", StringComparison.OrdinalIgnoreCase));
        string? pdfOut = pdf > 0 && pdf + 1 < argv.Length ? Path.GetFullPath(argv[pdf + 1]) : null;
        _window = new DocsWindow(SimpleOffice.Common.WindowSetup.FileFromCommandLine(), pdfOut);
        _window.Activate();
    }
}
