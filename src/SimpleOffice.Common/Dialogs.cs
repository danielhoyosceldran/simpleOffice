using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using SimpleOffice.Localization;

namespace SimpleOffice.Common;

/// <summary>Diálogos comunes.</summary>
public static class Dialogs
{
    private static bool _open;

    public static async Task<ContentDialogResult> AskAsync(XamlRoot root, string title, string message,
        string primary, string? secondary, string close)
    {
        var dialog = new ContentDialog
        {
            Title = title,
            Content = message,
            PrimaryButtonText = primary,
            CloseButtonText = close,
            DefaultButton = ContentDialogButton.Primary,
            XamlRoot = root,
        };
        if (secondary is not null) dialog.SecondaryButtonText = secondary;
        _open = true;
        try { return await dialog.ShowAsync(); }
        finally { _open = false; }
    }

    /// <summary>Mensaje informativo. Si ya hay un diálogo abierto, se ignora.</summary>
    public static async void ShowMessage(XamlRoot? root, string title, string message, string? okText = null)
    {
        if (root is null || _open) return;
        try
        {
            _open = true;
            await new ContentDialog { Title = title, Content = message, CloseButtonText = okText ?? Loc.T("Common.Ok"), XamlRoot = root }.ShowAsync();
        }
        catch (Exception)
        {
            // Otro diálogo abierto por la plataforma.
        }
        finally
        {
            _open = false;
        }
    }

    /// <summary>"¿Guardar cambios?" → Primary = guardar, Secondary = descartar, None = cancelar.</summary>
    public static Task<ContentDialogResult> AskSaveChangesAsync(XamlRoot root, string appName, string documentName) =>
        AskAsync(root, appName, Loc.T("Common.SaveChanges", documentName), Loc.T("Common.Save"), Loc.T("Common.DontSave"), Loc.T("Common.Cancel"));
}
