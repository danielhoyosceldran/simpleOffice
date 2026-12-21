using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using SimpleOffice.Localization;

namespace SimpleOffice.Common;

/// <summary>Menú «Idioma»: el elegido se guarda para toda la suite y se aplica al volver a abrir la app.</summary>
public static class LanguageMenu
{
    public static void Populate(MenuFlyout menu, Func<XamlRoot?> xamlRoot)
    {
        menu.Items.Clear();
        foreach (var (code, name) in Loc.Languages)
        {
            var item = new RadioMenuFlyoutItem { Text = name, GroupName = "language", IsChecked = code == Loc.Language, Tag = code };
            item.Click += (sender, _) =>
            {
                var chosen = (string)((FrameworkElement)sender).Tag;
                if (chosen == Loc.Language) return;
                LanguageSettings.Save(chosen);
                // El aviso ya sale en el idioma recién elegido.
                Dialogs.ShowMessage(xamlRoot(), Loc.TIn(chosen, "Common.Language.RestartTitle"), Loc.TIn(chosen, "Common.Language.RestartBody"),
                    Loc.TIn(chosen, "Common.Ok"));
            };
            menu.Items.Add(item);
        }
    }
}
