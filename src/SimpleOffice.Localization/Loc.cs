using System.Collections.Frozen;
using System.Globalization;
using System.Reflection;
using System.Text.Json;

namespace SimpleOffice.Localization;

/// <summary>
/// Textos de interfaz de toda la suite. Idiomas: en, es, ca, it, fr (en = reserva).
/// Las cadenas están en <c>Strings\&lt;idioma&gt;.json</c> (recursos incrustados).
/// </summary>
public static class Loc
{
    public const string Fallback = "en";

    /// <summary>Idioma → nombre en su propio idioma (para el selector).</summary>
    public static readonly IReadOnlyDictionary<string, string> Languages = new Dictionary<string, string>
    {
        ["en"] = "English",
        ["es"] = "Español",
        ["ca"] = "Català",
        ["it"] = "Italiano",
        ["fr"] = "Français",
    };

    private static readonly Dictionary<string, FrozenDictionary<string, string>> Tables = new();
    private static string _language = Fallback;

    /// <summary>Idioma activo (código de dos letras).</summary>
    public static string Language => _language;

    /// <summary>Elige el idioma (preferencia guardada o idioma de Windows) y lo aplica a la interfaz.</summary>
    public static void Initialize(string? forced = null)
    {
        SetLanguage(Resolve(forced ?? LanguageSettings.Load(), CultureInfo.CurrentUICulture));
    }

    /// <summary>Código soportado para un valor guardado o, si no vale, para la cultura dada; si no, inglés.</summary>
    public static string Resolve(string? preferred, CultureInfo systemUi)
    {
        if (Normalize(preferred) is { } p) return p;
        return Normalize(systemUi.TwoLetterISOLanguageName) ?? Fallback;
    }

    private static string? Normalize(string? code)
    {
        if (string.IsNullOrWhiteSpace(code)) return null;
        var two = code.Trim().ToLowerInvariant();
        if (two.Length > 2) two = two[..2];
        return Languages.ContainsKey(two) ? two : null;
    }

    public static void SetLanguage(string language)
    {
        _language = Normalize(language) ?? Fallback;
        var culture = CultureInfo.GetCultureInfo(_language);
        // Solo cambia el idioma de la interfaz: el formato de números y fechas sigue el de Windows.
        CultureInfo.CurrentUICulture = culture;
        CultureInfo.DefaultThreadCurrentUICulture = culture;
    }

    /// <summary>Texto de la clave en el idioma activo (o en inglés, o la propia clave si falta).</summary>
    public static string T(string key) => Lookup(_language, key) ?? Lookup(Fallback, key) ?? key;

    public static string T(string key, params object?[] args) =>
        string.Format(CultureInfo.CurrentCulture, T(key), args);

    /// <summary>Plural sencillo: usa <paramref name="key"/>.one si n == 1 y <paramref name="key"/>.other si no.</summary>
    public static string Plural(string key, long n, params object?[] args)
    {
        var all = new object?[args.Length + 1];
        all[0] = n;
        args.CopyTo(all, 1);
        return T(n == 1 ? key + ".one" : key + ".other", all);
    }

    /// <summary>Texto de la clave en un idioma concreto (p. ej. para avisar en el idioma recién elegido).</summary>
    public static string TIn(string language, string key) =>
        Lookup(Normalize(language) ?? Fallback, key) ?? Lookup(Fallback, key) ?? key;

    /// <summary>Etiqueta de idioma BCP-47 para los documentos que se guardan (corrector ortográfico, w:lang…).</summary>
    public static string DocumentLanguageTag => _language switch
    {
        "es" => "es-ES",
        "ca" => "ca-ES",
        "it" => "it-IT",
        "fr" => "fr-FR",
        _ => "en-US",
    };

    /// <summary>Todas las claves de un idioma (para las pruebas).</summary>
    public static IReadOnlyDictionary<string, string> Table(string language) => Load(language);

    private static string? Lookup(string language, string key) =>
        Load(language).TryGetValue(key, out var v) ? v : null;

    private static FrozenDictionary<string, string> Load(string language)
    {
        lock (Tables)
        {
            if (Tables.TryGetValue(language, out var cached)) return cached;
            using var stream = typeof(Loc).Assembly.GetManifestResourceStream($"Strings.{language}.json");
            var table = stream is null
                ? FrozenDictionary<string, string>.Empty
                : JsonSerializer.Deserialize<Dictionary<string, string>>(stream)!.ToFrozenDictionary();
            Tables[language] = table;
            return table;
        }
    }
}
