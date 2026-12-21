namespace SimpleDocs.Core;

/// <summary>Color RGB opaco.</summary>
public readonly record struct RgbColor(byte R, byte G, byte B)
{
    public string Hex => $"{R:X2}{G:X2}{B:X2}";

    public static bool TryParse(string? text, out RgbColor color)
    {
        color = default;
        if (string.IsNullOrWhiteSpace(text)) return false;
        var t = text.Trim().TrimStart('#');
        if (t.Length != 6 || !uint.TryParse(t, System.Globalization.NumberStyles.HexNumber, null, out var v)) return false;
        color = new RgbColor((byte)(v >> 16), (byte)(v >> 8), (byte)v);
        return true;
    }

    public static readonly RgbColor Black = new(0, 0, 0);
}

public enum TextAlignment { Left, Center, Right, Justify }
public enum ListKind { None, Bullet, Number }
public enum VerticalPosition { Normal, Superscript, Subscript }

/// <summary>Formato de un fragmento de texto. Null = valor por defecto del documento.</summary>
public sealed record RunFormat
{
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public VerticalPosition Position { get; init; }
    public string? Font { get; init; }
    public double? SizePt { get; init; }
    public RgbColor? Color { get; init; }
    public RgbColor? Highlight { get; init; }

    public static readonly RunFormat Default = new();
}

/// <summary>
/// Fragmento de texto con un formato. '\n' = salto de línea, '\t' = tabulador.
/// Una imagen es un fragmento con <see cref="Image"/> y un único carácter <see cref="ObjectChar"/>
/// (el mismo que usa el editor para los objetos incrustados).
/// </summary>
public sealed record Run(string Text, RunFormat Format)
{
    public const char ObjectChar = '\uFFFC';

    public Run(string text) : this(text, RunFormat.Default) { }

    public InlineImage? Image { get; init; }

    public static Run ForImage(InlineImage image, RunFormat? format = null) =>
        new(ObjectChar.ToString(), format ?? RunFormat.Default) { Image = image };
}

/// <summary>Párrafo: texto con formato y propiedades de párrafo.</summary>
public sealed class Paragraph
{
    public List<Run> Runs { get; } = new();

    /// <summary>0 = normal; 1-3 = título.</summary>
    public int HeadingLevel { get; set; }
    public TextAlignment Alignment { get; set; }
    public ListKind List { get; set; }
    /// <summary>Nivel de lista (0-8).</summary>
    public int ListLevel { get; set; }
    /// <summary>Sangría izquierda (pt). En listas se calcula a partir del nivel.</summary>
    public double IndentLeftPt { get; set; }
    /// <summary>Sangría de primera línea (pt); negativa = francesa.</summary>
    public double FirstLineIndentPt { get; set; }
    public double SpaceBeforePt { get; set; }
    public double SpaceAfterPt { get; set; } = 6;
    /// <summary>Interlineado múltiple (1 = sencillo).</summary>
    public double LineSpacing { get; set; } = 1.15;
    public bool PageBreakBefore { get; set; }

    public string Text => string.Concat(Runs.Select(r => r.Text));

    public Paragraph() { }

    public Paragraph(string text, RunFormat? format = null)
    {
        if (text.Length > 0) Runs.Add(new Run(text, format ?? RunFormat.Default));
    }

    /// <summary>Une fragmentos contiguos con el mismo formato y elimina los vacíos.</summary>
    public void Normalize()
    {
        for (int i = Runs.Count - 1; i >= 0; i--)
        {
            if (Runs[i].Text.Length == 0) { Runs.RemoveAt(i); continue; }
            if (i > 0 && Runs[i - 1].Format == Runs[i].Format && Runs[i - 1].Image is null && Runs[i].Image is null)
            {
                Runs[i - 1] = Runs[i - 1] with { Text = Runs[i - 1].Text + Runs[i].Text };
                Runs.RemoveAt(i);
            }
        }
    }
}

/// <summary>Documento de texto.</summary>
public sealed class TextDocument
{
    public const string DefaultFont = "Calibri";
    public const double DefaultSizePt = 11;

    public List<Paragraph> Paragraphs { get; } = new();

    /// <summary>Elementos que no se pudieron conservar al importar: claves de <see cref="LostFeature"/> (se traducen en la interfaz).</summary>
    public HashSet<string> LostFeatures { get; } = new();

    /// <summary>Texto sin imágenes.</summary>
    public string PlainText => string.Join("\n", Paragraphs.Select(p => p.Text.Replace(Run.ObjectChar.ToString(), "")));

    /// <summary>Ancho útil de la página A4 con márgenes de 3 cm (pt): tope para el ancho de las imágenes.</summary>
    public const double ContentWidthPt = 425.2;

    public static TextDocument FromPlainText(string text)
    {
        var doc = new TextDocument();
        foreach (var line in text.ReplaceLineEndings("\n").Split('\n'))
            doc.Paragraphs.Add(new Paragraph(line));
        if (doc.Paragraphs.Count == 0) doc.Paragraphs.Add(new Paragraph());
        return doc;
    }

    /// <summary>Tamaño de letra de los títulos (pt).</summary>
    public static double HeadingSize(int level) => level switch { 1 => 20, 2 => 16, 3 => 13, _ => DefaultSizePt };

    public static int CountWords(string text)
    {
        int words = 0;
        bool inWord = false;
        foreach (var ch in text)
        {
            bool letter = !char.IsWhiteSpace(ch) && ch != '\uFFFC';
            if (letter && !inWord) words++;
            inWord = letter;
        }
        return words;
    }
}

/// <summary>Claves de texto de lo que se pierde al importar; la interfaz las traduce con <c>Loc.T</c>.</summary>
public static class LostFeature
{
    public const string Tables = "Docs.Lost.Tables";
    public const string Images = "Docs.Lost.Images";
    /// <summary>Formas, gráficos y otros dibujos que no son imágenes.</summary>
    public const string Drawings = "Docs.Lost.Drawings";
    /// <summary>Imágenes flotantes: se muestran en línea con el texto.</summary>
    public const string ImageLayout = "Docs.Lost.ImageLayout";
    public const string DocFormat = "Docs.Lost.DocFormat";
}
