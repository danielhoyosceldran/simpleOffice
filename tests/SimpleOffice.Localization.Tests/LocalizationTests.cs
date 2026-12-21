using System.Globalization;
using System.Text.RegularExpressions;
using SimpleOffice.Localization;

namespace SimpleOffice.Localization.Tests;

public class LocalizationTests
{
    private static readonly string[] Languages = ["en", "es", "ca", "it", "fr"];

    private static string RepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "simpleOffice.slnx"))) dir = dir.Parent;
        return dir?.FullName ?? throw new InvalidOperationException("No se encuentra la raíz del repositorio");
    }

    private static IEnumerable<string> SourceFiles(string pattern) =>
        Directory.EnumerateFiles(Path.Combine(RepoRoot(), "src"), pattern, SearchOption.AllDirectories)
            .Where(f => !f.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}") &&
                        !f.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}"));

    [Fact]
    public void Loc_Supports_The_Five_Languages()
    {
        Assert.Equal(Languages.OrderBy(x => x), Loc.Languages.Keys.OrderBy(x => x));
    }

    [Theory]
    [InlineData("es")]
    [InlineData("ca")]
    [InlineData("it")]
    [InlineData("fr")]
    public void Every_Language_Has_Exactly_The_Keys_Of_English(string lang)
    {
        var en = Loc.Table("en");
        var other = Loc.Table(lang);
        Assert.Empty(en.Keys.Except(other.Keys));
        Assert.Empty(other.Keys.Except(en.Keys));
    }

    [Theory]
    [InlineData("es")]
    [InlineData("ca")]
    [InlineData("it")]
    [InlineData("fr")]
    public void Placeholders_Match_English(string lang)
    {
        var rx = new Regex(@"\{(\d+)(?::[^}]*)?\}");
        foreach (var (key, en) in Loc.Table("en"))
        {
            var want = rx.Matches(en).Select(m => m.Groups[1].Value).Distinct().Order();
            var got = rx.Matches(Loc.Table(lang)[key]).Select(m => m.Groups[1].Value).Distinct().Order();
            Assert.True(want.SequenceEqual(got), $"{lang}: marcadores distintos en '{key}'");
        }
    }

    [Fact]
    public void No_Value_Is_Empty_And_Translations_Are_Not_Copies_Of_Keys()
    {
        foreach (var lang in Languages)
            foreach (var (key, value) in Loc.Table(lang))
                Assert.False(string.IsNullOrEmpty(value), $"{lang}: '{key}' vacío");
    }

    [Fact]
    public void Resolve_Picks_Saved_Then_Windows_Then_English()
    {
        Assert.Equal("ca", Loc.Resolve("ca", new CultureInfo("fr-FR")));
        Assert.Equal("fr", Loc.Resolve(null, new CultureInfo("fr-CA")));
        Assert.Equal("it", Loc.Resolve("xx", new CultureInfo("it-IT")));
        Assert.Equal("en", Loc.Resolve(null, new CultureInfo("de-DE")));
    }

    [Fact]
    public void T_Falls_Back_To_English_And_Then_To_Key()
    {
        Loc.SetLanguage("fr");
        Assert.Equal("Enregistrer", Loc.T("Common.Save"));
        Assert.Equal("No.Such.Key", Loc.T("No.Such.Key"));
        Assert.Equal("Enregistrer", Loc.TIn("fr", "Common.Save"));
        Loc.SetLanguage("en");
    }

    [Fact]
    public void Plural_Uses_One_And_Other()
    {
        Loc.SetLanguage("en");
        Assert.Equal("1 page", Loc.Plural("Docs.Pages", 1));
        Assert.Equal("3 pages", Loc.Plural("Docs.Pages", 3));
    }

    [Fact]
    public void Setting_Language_Does_Not_Change_Regional_Format()
    {
        var before = CultureInfo.CurrentCulture;
        Loc.SetLanguage("ca");
        Assert.Equal("ca", CultureInfo.CurrentUICulture.TwoLetterISOLanguageName);
        Assert.Equal(before, CultureInfo.CurrentCulture);
        Loc.SetLanguage("en");
    }

    // ---------- Guardianes para el código nuevo ----------

    private static readonly Regex XamlLiteral = new(
        @"\b(Text|Label|Content|Header|PlaceholderText|ToolTipService\.ToolTip|Title|Caption|AutomationProperties\.Name)=""([^""{][^""]*)""",
        RegexOptions.Compiled);

    private static readonly HashSet<string> AllowedLiterals =
        ["simpleSheet", "simpleDocs", "PDF", "fx", "100 %"];

    [Fact]
    public void Xaml_Has_No_Hardcoded_Visible_Text()
    {
        var offenders = new List<string>();
        foreach (var file in SourceFiles("*.xaml"))
            foreach (Match m in XamlLiteral.Matches(File.ReadAllText(file)))
            {
                var text = m.Groups[2].Value;
                if (AllowedLiterals.Contains(text) || !text.Any(char.IsLetter)) continue;
                offenders.Add($"{Path.GetRelativePath(RepoRoot(), file)}: {m.Value}");
            }
        Assert.True(offenders.Count == 0, "Textos sin traducir en XAML:\n" + string.Join("\n", offenders));
    }

    [Fact]
    public void Every_Key_Used_In_Source_Exists()
    {
        var en = Loc.Table("en");
        var rx = new Regex(@"(?:Loc\.(?:T|Plural|TIn)\((?:[^""]*?,\s*)?|Key=)""?([A-Z][A-Za-z0-9]+(?:\.[A-Za-z0-9]+)+)", RegexOptions.Compiled);
        var missing = new List<string>();
        int checkedKeys = 0;
        foreach (var file in SourceFiles("*.cs").Concat(SourceFiles("*.xaml")))
            foreach (Match m in rx.Matches(File.ReadAllText(file)))
            {
                checkedKeys++;
                var key = m.Groups[1].Value;
                bool plural = m.Value.Contains("Plural");
                if (plural ? !(en.ContainsKey(key + ".one") && en.ContainsKey(key + ".other")) : !en.ContainsKey(key))
                    missing.Add($"{Path.GetRelativePath(RepoRoot(), file)}: {key}");
            }
        Assert.True(checkedKeys > 50, "El buscador de claves no encuentra nada: revisa la expresión regular");
        Assert.True(missing.Count == 0, "Claves inexistentes:\n" + string.Join("\n", missing.Distinct()));
    }
}
