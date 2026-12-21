using System.Runtime.InteropServices;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Windows.Graphics;
using WinRT.Interop;

namespace SimpleOffice.Common;

/// <summary>Configuración de ventana común a todas las apps de simpleOffice.</summary>
public static class WindowSetup
{
    [DllImport("user32.dll")]
    private static extern uint GetDpiForWindow(IntPtr hwnd);

    /// <summary>Barra de título propia, icono, tamaño inicial centrado y ancho mínimo.</summary>
    public static void Apply(Window window, UIElement titleBar, string iconFileName, int width, int height)
    {
        window.ExtendsContentIntoTitleBar = true;
        window.SetTitleBar(titleBar);
        var icon = Path.Combine(AppContext.BaseDirectory, "Assets", iconFileName);
        if (File.Exists(icon)) window.AppWindow.SetIcon(icon);
        ResizeToDpi(window, width, height);
        if (window.AppWindow.Presenter is OverlappedPresenter op) op.PreferredMinimumWidth = 640;
    }

    /// <summary>Redimensiona en píxeles independientes del DPI y centra en la pantalla.</summary>
    public static void ResizeToDpi(Window window, int width, int height)
    {
        var hwnd = WindowNative.GetWindowHandle(window);
        double scale = GetDpiForWindow(hwnd) / 96.0;
        if (scale <= 0) scale = 1;
        var area = DisplayArea.GetFromWindowId(window.AppWindow.Id, DisplayAreaFallback.Primary).WorkArea;
        int w = Math.Min((int)(width * scale), area.Width);
        int h = Math.Min((int)(height * scale), area.Height);
        window.AppWindow.MoveAndResize(new RectInt32(area.X + (area.Width - w) / 2, area.Y + (area.Height - h) / 2, w, h));
    }

    /// <summary>Primer argumento de la línea de comandos que sea un archivo existente.</summary>
    public static string? FileFromCommandLine() =>
        Environment.GetCommandLineArgs().Skip(1).FirstOrDefault(File.Exists);
}
