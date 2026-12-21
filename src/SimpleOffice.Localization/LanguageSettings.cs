using Microsoft.Win32;

namespace SimpleOffice.Localization;

/// <summary>Idioma elegido por el usuario, común a todas las apps (HKCU\Software\simpleOffice\Language).</summary>
public static class LanguageSettings
{
    private const string KeyPath = @"Software\simpleOffice";
    private const string ValueName = "Language";

    /// <summary>Idioma guardado, o null si no hay (se usa entonces el de Windows).</summary>
    public static string? Load()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(KeyPath);
            return key?.GetValue(ValueName) as string;
        }
        catch (Exception) { return null; }
    }

    public static void Save(string language)
    {
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(KeyPath);
            key.SetValue(ValueName, language);
        }
        catch (Exception) { /* sin permisos: el idioma solo vale para esta sesión */ }
    }
}
