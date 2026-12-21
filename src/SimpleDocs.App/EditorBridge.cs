using System.Text;
using Microsoft.UI.Text;
using SimpleDocs.Core;
using Windows.UI;
using TextAlignment = SimpleDocs.Core.TextAlignment;

namespace SimpleDocs.App;

/// <summary>
/// Traduce entre el modelo <see cref="TextDocument"/> y el documento del RichEditBox (TOM).
/// Unidades de TOM: puntos tipográficos, igual que el modelo.
/// </summary>
internal static class EditorBridge
{
    public const float ListIndentPt = 18;
    private const int TomForward = 0x3FFFFFFF;

    // ========================= Modelo → editor =========================

    public static void Load(RichEditTextDocument d, TextDocument doc)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < doc.Paragraphs.Count; i++)
        {
            if (i > 0) sb.Append('\r');
            sb.Append(doc.Paragraphs[i].Text.Replace('\n', '\v'));
        }

        d.BatchDisplayUpdates();
        try
        {
            SetDefaults(d);
            d.SetText(TextSetOptions.None, sb.ToString());

            // Formato de párrafo por defecto para todo y, después, solo lo que cambie.
            var all = d.GetRange(0, TomForward);
            ApplyParagraph(all.ParagraphFormat, new Paragraph());
            ResetCharacter(all.CharacterFormat);

            int pos = 0;
            foreach (var p in doc.Paragraphs)
            {
                int length = p.Runs.Sum(r => r.Text.Length);
                if (!IsDefaultParagraph(p)) ApplyParagraph(d.GetRange(pos, pos + length).ParagraphFormat, p);
                int rpos = pos;
                foreach (var run in p.Runs)
                {
                    if (run.Format != RunFormat.Default)
                        ApplyCharacter(d.GetRange(rpos, rpos + run.Text.Length).CharacterFormat, run.Format);
                    rpos += run.Text.Length;
                }
                pos += length + 1;
            }
            d.Selection.SetRange(0, 0);
        }
        finally
        {
            d.ApplyDisplayUpdates();
        }
        d.ClearUndoRedoHistory();
    }

    public static void SetDefaults(RichEditTextDocument d)
    {
        var f = d.GetDefaultCharacterFormat();
        f.Name = TextDocument.DefaultFont;
        f.Size = (float)TextDocument.DefaultSizePt;
        f.ForegroundColor = Colors.Black;
        d.SetDefaultCharacterFormat(f);
        var pf = d.GetDefaultParagraphFormat();
        pf.SpaceAfter = 6;
        pf.SetLineSpacing(LineSpacingRule.Multiple, 1.15f);
        d.SetDefaultParagraphFormat(pf);
    }

    private static bool IsDefaultParagraph(Paragraph p) =>
        p.HeadingLevel == 0 && p.Alignment == TextAlignment.Left && p.List == ListKind.None &&
        p.IndentLeftPt == 0 && p.FirstLineIndentPt == 0 && p.SpaceBeforePt == 0 && p.SpaceAfterPt == 6 &&
        Math.Abs(p.LineSpacing - 1.15) < 0.001 && !p.PageBreakBefore;

    public static void ApplyParagraph(ITextParagraphFormat pf, Paragraph p)
    {
        // El estilo va primero: aplicarlo restablece el resto del formato de párrafo.
        pf.Style = HeadingStyle(p.HeadingLevel);
        pf.Alignment = p.Alignment switch
        {
            TextAlignment.Center => ParagraphAlignment.Center,
            TextAlignment.Right => ParagraphAlignment.Right,
            TextAlignment.Justify => ParagraphAlignment.Justify,
            _ => ParagraphAlignment.Left,
        };
        SetList(pf, p.List, p.ListLevel);
        if (p.List == ListKind.None) pf.SetIndents((float)p.FirstLineIndentPt, (float)p.IndentLeftPt, 0);
        pf.SpaceBefore = (float)p.SpaceBeforePt;
        pf.SpaceAfter = (float)p.SpaceAfterPt;
        pf.SetLineSpacing(LineSpacingRule.Multiple, (float)p.LineSpacing);
        pf.PageBreakBefore = p.PageBreakBefore ? FormatEffect.On : FormatEffect.Off;
    }

    public static ParagraphStyle HeadingStyle(int level) => level switch
    {
        1 => ParagraphStyle.Heading1,
        2 => ParagraphStyle.Heading2,
        3 => ParagraphStyle.Heading3,
        _ => ParagraphStyle.Normal,
    };

    /// <summary>Lista con su sangría. Los niveles se representan con la sangría izquierda.</summary>
    public static void SetList(ITextParagraphFormat pf, ListKind kind, int level)
    {
        if (kind == ListKind.None)
        {
            if (pf.ListType is not (MarkerType.None or MarkerType.Undefined))
            {
                pf.ListType = MarkerType.None;
                pf.SetIndents(0, 0, 0);
            }
            return;
        }
        pf.ListType = kind == ListKind.Bullet
            ? MarkerType.Bullet
            : (level % 3) switch { 0 => MarkerType.Arabic, 1 => MarkerType.LowercaseEnglishLetter, _ => MarkerType.LowercaseRoman };
        if (kind == ListKind.Number) pf.ListStyle = MarkerStyle.Period;
        pf.ListStart = 1;
        pf.ListTab = ListIndentPt;
        pf.SetIndents(-ListIndentPt, ListIndentPt * (level + 1), 0);
    }

    public static void ResetCharacter(ITextCharacterFormat cf)
    {
        cf.Bold = FormatEffect.Off;
        cf.Italic = FormatEffect.Off;
        cf.Underline = UnderlineType.None;
        cf.Strikethrough = FormatEffect.Off;
        cf.Superscript = FormatEffect.Off;
        cf.Subscript = FormatEffect.Off;
        cf.Name = TextDocument.DefaultFont;
        cf.Size = (float)TextDocument.DefaultSizePt;
        cf.ForegroundColor = Colors.Black;
        cf.BackgroundColor = Colors.Transparent;
    }

    private static void ApplyCharacter(ITextCharacterFormat cf, RunFormat f)
    {
        if (f.Bold) cf.Bold = FormatEffect.On;
        if (f.Italic) cf.Italic = FormatEffect.On;
        if (f.Underline) cf.Underline = UnderlineType.Single;
        if (f.Strike) cf.Strikethrough = FormatEffect.On;
        if (f.Position == VerticalPosition.Superscript) cf.Superscript = FormatEffect.On;
        else if (f.Position == VerticalPosition.Subscript) cf.Subscript = FormatEffect.On;
        if (f.Font is { } font) cf.Name = font;
        if (f.SizePt is { } size && size > 0) cf.Size = (float)size;
        if (f.Color is { } c) cf.ForegroundColor = ToColor(c);
        if (f.Highlight is { } h) cf.BackgroundColor = ToColor(h);
    }

    public static Color ToColor(RgbColor c) => Color.FromArgb(255, c.R, c.G, c.B);

    private static class Colors
    {
        public static readonly Color Black = Color.FromArgb(255, 0, 0, 0);
        public static readonly Color Transparent = Color.FromArgb(0, 255, 255, 255);
    }

    // ========================= Editor → modelo =========================

    public static TextDocument Read(RichEditTextDocument d)
    {
        d.GetText(TextGetOptions.None, out var all);
        int len = all.Length;
        if (len > 0 && all[len - 1] == '\r') len--; // marca final de párrafo que siempre existe

        var doc = new TextDocument();
        int pos = 0;
        while (true)
        {
            int pEnd = all.IndexOf('\r', pos);
            if (pEnd < 0 || pEnd > len) pEnd = len;

            var para = ReadParagraph(d.GetRange(pos, pEnd).ParagraphFormat);
            int rpos = pos;
            while (rpos < pEnd)
            {
                var probe = d.GetRange(rpos, rpos + 1);
                probe.Expand(TextRangeUnit.CharacterFormat);
                int rEnd = Math.Min(probe.EndPosition, pEnd);
                if (rEnd <= rpos) rEnd = rpos + 1;
                var text = CleanText(all.AsSpan(rpos, rEnd - rpos));
                if (text.Length > 0) para.Runs.Add(new Run(text, ReadCharacter(d.GetRange(rpos, rEnd).CharacterFormat)));
                rpos = rEnd;
            }
            para.Normalize();
            doc.Paragraphs.Add(para);
            if (pEnd >= len) break;
            pos = pEnd + 1;
        }
        return doc;
    }

    private static string CleanText(ReadOnlySpan<char> s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (var ch in s)
        {
            if (ch == '\v') sb.Append('\n');
            else if (ch == '\uFFFC' || (ch < ' ' && ch != '\t')) continue; // objetos incrustados y controles
            else sb.Append(ch);
        }
        return sb.ToString();
    }

    private static Paragraph ReadParagraph(ITextParagraphFormat pf)
    {
        var p = new Paragraph
        {
            Alignment = pf.Alignment switch
            {
                ParagraphAlignment.Center => TextAlignment.Center,
                ParagraphAlignment.Right => TextAlignment.Right,
                ParagraphAlignment.Justify => TextAlignment.Justify,
                _ => TextAlignment.Left,
            },
            HeadingLevel = pf.Style switch
            {
                ParagraphStyle.Heading1 => 1,
                ParagraphStyle.Heading2 => 2,
                ParagraphStyle.Undefined or ParagraphStyle.None or ParagraphStyle.Normal => 0,
                _ => 3,
            },
            SpaceBeforePt = Round(pf.SpaceBefore),
            SpaceAfterPt = Round(pf.SpaceAfter),
            PageBreakBefore = pf.PageBreakBefore == FormatEffect.On,
            LineSpacing = pf.LineSpacingRule switch
            {
                LineSpacingRule.Multiple => Math.Round(pf.LineSpacing, 2),
                LineSpacingRule.OneAndHalf => 1.5,
                LineSpacingRule.Double => 2,
                _ => 1,
            },
        };
        var marker = pf.ListType;
        p.List = marker switch
        {
            MarkerType.None or MarkerType.Undefined => ListKind.None,
            MarkerType.Bullet or MarkerType.UnicodeSequence => ListKind.Bullet,
            _ => ListKind.Number,
        };
        if (p.List != ListKind.None)
            p.ListLevel = Math.Clamp((int)Math.Round(pf.LeftIndent / ListIndentPt) - 1, 0, 8);
        else
        {
            p.IndentLeftPt = Round(pf.LeftIndent);
            p.FirstLineIndentPt = Round(pf.FirstLineIndent);
        }
        return p;
    }

    private static double Round(float v) => float.IsFinite(v) && Math.Abs(v) < 10000 ? Math.Round(v, 1) : 0;

    private static RunFormat ReadCharacter(ITextCharacterFormat cf)
    {
        var fg = cf.ForegroundColor;
        var bg = cf.BackgroundColor;
        double size = cf.Size;
        var name = cf.Name;
        return new RunFormat
        {
            Bold = cf.Bold == FormatEffect.On,
            Italic = cf.Italic == FormatEffect.On,
            Underline = cf.Underline is not (UnderlineType.None or UnderlineType.Undefined),
            Strike = cf.Strikethrough == FormatEffect.On,
            Position = cf.Superscript == FormatEffect.On ? VerticalPosition.Superscript
                : cf.Subscript == FormatEffect.On ? VerticalPosition.Subscript
                : VerticalPosition.Normal,
            Font = string.IsNullOrEmpty(name) || name.Equals(TextDocument.DefaultFont, StringComparison.OrdinalIgnoreCase) ? null : name,
            SizePt = size <= 0 || Math.Abs(size - TextDocument.DefaultSizePt) < 0.01 ? null : Math.Round(size * 2) / 2,
            Color = fg.A == 0 || (fg.R == 0 && fg.G == 0 && fg.B == 0) ? null : new RgbColor(fg.R, fg.G, fg.B),
            Highlight = bg.A == 0 || (bg.R == 255 && bg.G == 255 && bg.B == 255) ? null : new RgbColor(bg.R, bg.G, bg.B),
        };
    }

    // ========================= Utilidades =========================

    /// <summary>Rango que abarca los párrafos completos de la selección.</summary>
    public static ITextRange SelectedParagraphs(RichEditTextDocument d)
    {
        var sel = d.Selection;
        var r = d.GetRange(sel.StartPosition, sel.EndPosition);
        r.Expand(TextRangeUnit.Paragraph);
        return r;
    }

    public static int FindForward(RichEditTextDocument d, int from, string text, bool matchCase, out ITextRange range)
    {
        range = d.GetRange(from, from);
        return range.FindText(text, TomForward, matchCase ? FindOptions.Case : FindOptions.None);
    }
}
