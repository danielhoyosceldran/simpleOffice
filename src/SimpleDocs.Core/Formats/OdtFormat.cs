using SimpleOffice.Localization;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace SimpleDocs.Core.Formats;

/// <summary>Lectura y escritura de OpenDocument Text (.odt) para el subconjunto de simpleDocs.</summary>
public static class OdtFormat
{
    private static readonly XNamespace Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    private static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    private static readonly XNamespace Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    private static readonly XNamespace Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    private static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    private static readonly XNamespace Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    private static readonly XNamespace Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    private static readonly XNamespace Manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
    private static readonly XNamespace Meta = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
    private static readonly XNamespace XLink = "http://www.w3.org/1999/xlink";
    private const string MimeType = "application/vnd.oasis.opendocument.text";

    // ========================= Lectura =========================

    private sealed class StyleInfo
    {
        public string? Parent;
        public XElement? TextProps;
        public XElement? ParaProps;
        public int OutlineLevel;
        public string? Name;
        public string? DisplayName;
    }

    private sealed class ReadContext
    {
        public readonly Dictionary<string, StyleInfo> ParaStyles = new();
        public readonly Dictionary<string, StyleInfo> TextStyles = new();
        public readonly Dictionary<string, Dictionary<int, ListKind>> ListStyles = new();
        public XElement? DefaultTextProps;
        public XElement? DefaultParaProps;
        public TextDocument Doc = null!;
        public ZipArchive? Zip;
    }

    public static TextDocument Read(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var content = Load(zip, "content.xml") ?? throw new InvalidDataException(Loc.T("Docs.Err.NotOdt"));
        var styles = Load(zip, "styles.xml");
        var ctx = new ReadContext { Doc = new TextDocument(), Zip = zip };
        if (styles?.Root is { } sr)
        {
            CollectStyles(sr.Element(Office + "styles"), ctx);
            CollectStyles(sr.Element(Office + "automatic-styles"), ctx);
        }
        CollectStyles(content.Root?.Element(Office + "automatic-styles"), ctx);

        var body = content.Root?.Element(Office + "body")?.Element(Office + "text")
                   ?? throw new InvalidDataException(Loc.T("Docs.Err.OdtNoText"));
        ReadBlocks(body, ctx, null, -1);
        if (ctx.Doc.Paragraphs.Count == 0) ctx.Doc.Paragraphs.Add(new Paragraph());
        return ctx.Doc;
    }

    private static XDocument? Load(ZipArchive zip, string path)
    {
        var entry = zip.GetEntry(path);
        if (entry is null) return null;
        using var s = entry.Open();
        return XDocument.Load(s, LoadOptions.PreserveWhitespace);
    }

    private static void CollectStyles(XElement? container, ReadContext ctx)
    {
        if (container is null) return;
        foreach (var ds in container.Elements(Style + "default-style"))
        {
            if ((string?)ds.Attribute(Style + "family") != "paragraph") continue;
            ctx.DefaultTextProps = ds.Element(Style + "text-properties") ?? ctx.DefaultTextProps;
            ctx.DefaultParaProps = ds.Element(Style + "paragraph-properties") ?? ctx.DefaultParaProps;
        }
        foreach (var st in container.Elements(Style + "style"))
        {
            var name = (string?)st.Attribute(Style + "name");
            if (name is null) continue;
            var info = new StyleInfo
            {
                Name = name,
                DisplayName = (string?)st.Attribute(Style + "display-name"),
                Parent = (string?)st.Attribute(Style + "parent-style-name"),
                TextProps = st.Element(Style + "text-properties"),
                ParaProps = st.Element(Style + "paragraph-properties"),
                OutlineLevel = int.TryParse((string?)st.Attribute(Style + "default-outline-level"), out var ol) ? ol : 0,
            };
            var family = (string?)st.Attribute(Style + "family");
            if (family == "paragraph") ctx.ParaStyles[name] = info;
            else if (family == "text") ctx.TextStyles[name] = info;
        }
        foreach (var ls in container.Elements(Text + "list-style"))
        {
            var name = (string?)ls.Attribute(Style + "name");
            if (name is null) continue;
            var levels = new Dictionary<int, ListKind>();
            foreach (var lvl in ls.Elements())
            {
                if (!int.TryParse((string?)lvl.Attribute(Text + "level"), out var n)) continue;
                levels[n - 1] = lvl.Name == Text + "list-level-style-number" ? ListKind.Number : ListKind.Bullet;
            }
            ctx.ListStyles[name] = levels;
        }
    }

    /// <summary>Cadena de estilos desde el más general al más concreto.</summary>
    private static List<StyleInfo> Chain(Dictionary<string, StyleInfo> styles, string? name)
    {
        var list = new List<StyleInfo>();
        var seen = new HashSet<string>();
        while (name is not null && seen.Add(name) && styles.TryGetValue(name, out var st))
        {
            list.Add(st);
            name = st.Parent;
        }
        list.Reverse();
        return list;
    }

    private static void ReadBlocks(XElement container, ReadContext ctx, string? listStyle, int listLevel)
    {
        foreach (var el in container.Elements())
        {
            if (el.Name == Text + "p" || el.Name == Text + "h")
                ctx.Doc.Paragraphs.Add(ReadParagraph(el, ctx, listStyle, listLevel));
            else if (el.Name == Text + "list")
            {
                var style = (string?)el.Attribute(Text + "style-name") ?? listStyle;
                foreach (var item in el.Elements())
                    if (item.Name == Text + "list-item" || item.Name == Text + "list-header")
                        ReadBlocks(item, ctx, style, listLevel + 1);
            }
            else if (el.Name == Table + "table")
            {
                ctx.Doc.LostFeatures.Add(LostFeature.Tables);
                foreach (var row in el.Descendants(Table + "table-row"))
                {
                    var para = new Paragraph();
                    bool first = true;
                    foreach (var cell in row.Elements(Table + "table-cell"))
                    {
                        if (!first) para.Runs.Add(new Run("\t"));
                        first = false;
                        bool firstP = true;
                        foreach (var p in cell.Descendants().Where(d => d.Name == Text + "p" || d.Name == Text + "h"))
                        {
                            if (!firstP) para.Runs.Add(new Run(" "));
                            firstP = false;
                            para.Runs.AddRange(ReadParagraph(p, ctx, null, -1).Runs);
                        }
                    }
                    para.Normalize();
                    ctx.Doc.Paragraphs.Add(para);
                }
            }
            else if (el.Name == Draw + "frame")
            {
                // Marco anclado a la página: pasa a ser un párrafo con la imagen.
                var para = new Paragraph();
                bool lastSpace = true;
                ReadInline(new XElement("wrapper", el), para, RunFormat.Default, ctx, ref lastSpace);
                if (para.Runs.Count > 0) ctx.Doc.Paragraphs.Add(para);
            }
            else if (el.Name == Text + "section" || el.Name == Text + "index-body" ||
                     el.Name == Text + "table-of-content" || el.Name == Text + "alphabetical-index")
            {
                ReadBlocks(el.Name == Text + "table-of-content" ? el.Element(Text + "index-body") ?? el : el, ctx, listStyle, listLevel);
            }
        }
    }

    private static Paragraph ReadParagraph(XElement p, ReadContext ctx, string? listStyle, int listLevel)
    {
        var para = new Paragraph { SpaceAfterPt = 0, LineSpacing = 1 };
        var styleName = (string?)p.Attribute(Text + "style-name");
        var chain = Chain(ctx.ParaStyles, styleName);

        if (ctx.DefaultParaProps is { } dpp) ApplyParaProps(dpp, para);
        foreach (var st in chain) if (st.ParaProps is { } pp) ApplyParaProps(pp, para);

        if (p.Name == Text + "h")
            para.HeadingLevel = Math.Clamp(int.TryParse((string?)p.Attribute(Text + "outline-level"), out var l) ? l : 1, 1, 3);
        else
        {
            foreach (var st in chain)
            {
                if (st.OutlineLevel > 0) para.HeadingLevel = Math.Min(3, st.OutlineLevel);
                var n = (st.DisplayName ?? st.Name ?? "").Replace("_20_", " ");
                if (n.StartsWith("Heading ", StringComparison.OrdinalIgnoreCase) && int.TryParse(n[8..], out var hl))
                    para.HeadingLevel = Math.Clamp(hl, 1, 3);
            }
        }

        if (listLevel >= 0)
        {
            para.ListLevel = Math.Clamp(listLevel, 0, 8);
            para.List = listStyle is not null && ctx.ListStyles.TryGetValue(listStyle, out var levels) &&
                        levels.TryGetValue(listLevel, out var kind) ? kind : ListKind.Bullet;
        }

        var baseFormat = RunFormat.Default;
        if (ctx.DefaultTextProps is { } dtp) baseFormat = ApplyTextProps(dtp, baseFormat);
        foreach (var st in chain) if (st.TextProps is { } tp) baseFormat = ApplyTextProps(tp, baseFormat);
        if (para.HeadingLevel > 0) baseFormat = baseFormat with { Bold = true, SizePt = TextDocument.HeadingSize(para.HeadingLevel) };

        bool lastSpace = true;
        ReadInline(p, para, baseFormat, ctx, ref lastSpace);
        // Quitar el espacio final que pueda quedar.
        if (para.Runs.Count > 0 && para.Runs[^1].Text.EndsWith(' ') && para.Runs[^1].Text.TrimEnd().Length >= 0)
        {
            var last = para.Runs[^1];
            var trimmed = last.Text.TrimEnd(' ');
            para.Runs[^1] = last with { Text = trimmed };
        }
        para.Normalize();
        return para;
    }

    private static void ReadInline(XElement parent, Paragraph para, RunFormat format, ReadContext ctx, ref bool lastSpace)
    {
        foreach (var node in parent.Nodes())
        {
            if (node is XText t)
            {
                var sb = new StringBuilder();
                foreach (var ch in t.Value)
                {
                    if (ch is ' ' or '\t' or '\r' or '\n')
                    {
                        if (!lastSpace) sb.Append(' ');
                        lastSpace = true;
                    }
                    else
                    {
                        sb.Append(ch);
                        lastSpace = false;
                    }
                }
                if (sb.Length > 0) para.Runs.Add(new Run(sb.ToString(), format));
                continue;
            }
            if (node is not XElement el) continue;
            var name = el.Name;
            if (name == Text + "span")
            {
                var f = format;
                foreach (var st in Chain(ctx.TextStyles, (string?)el.Attribute(Text + "style-name")))
                    if (st.TextProps is { } tp) f = ApplyTextProps(tp, f);
                ReadInline(el, para, f, ctx, ref lastSpace);
            }
            else if (name == Text + "s")
            {
                int c = int.TryParse((string?)el.Attribute(Text + "c"), out var n) ? n : 1;
                para.Runs.Add(new Run(new string(' ', Math.Clamp(c, 1, 1000)), format));
                lastSpace = false;
            }
            else if (name == Text + "tab") { para.Runs.Add(new Run("\t", format)); lastSpace = false; }
            else if (name == Text + "line-break") { para.Runs.Add(new Run("\n", format)); lastSpace = true; }
            else if (name == Text + "note" || name == Office + "annotation" || name == Text + "bookmark" ||
                     name == Text + "bookmark-start" || name == Text + "bookmark-end" || name == Text + "soft-page-break" ||
                     name == Office + "annotation-end")
            {
                // Se ignoran.
            }
            else if (name == Draw + "frame" && ReadFrame(el, ctx) is { } image)
            {
                para.Runs.Add(Run.ForImage(image, format));
                lastSpace = false;
            }
            else if (name == Draw + "frame" || name == Draw + "image" || name == Draw + "custom-shape" ||
                     name == Draw + "g" || name == Draw + "rect" || name == Draw + "ellipse" || name == Draw + "line" ||
                     name == Draw + "polygon" || name == Draw + "path" || name == Draw + "connector")
            {
                ctx.Doc.LostFeatures.Add(LostFeature.Drawings);
                para.Runs.Add(new Run(Loc.T("Docs.ImagePlaceholder"), format));
                lastSpace = false;
            }
            else
            {
                // text:a, campos (fecha, número de página...), etc.: se conserva su texto.
                ReadInline(el, para, format, ctx, ref lastSpace);
            }
        }
    }

    /// <summary>
    /// Imagen de un marco <c>draw:frame</c>: la primera <c>draw:image</c> que se pueda leer (enlazada dentro del
    /// paquete o en base64). Null si el marco no contiene una imagen (cuadro de texto, objeto...).
    /// </summary>
    private static InlineImage? ReadFrame(XElement frame, ReadContext ctx)
    {
        foreach (var img in frame.Elements(Draw + "image"))
        {
            byte[]? data = null;
            var href = (string?)img.Attribute(XLink + "href");
            if (href is not null && ctx.Zip is not null && !href.Contains("://"))
            {
                var path = href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href.TrimStart('/');
                if (ctx.Zip.GetEntry(path) is { } entry)
                {
                    using var s = entry.Open();
                    using var ms = new MemoryStream();
                    s.CopyTo(ms);
                    data = ms.ToArray();
                }
            }
            else if (img.Element(Office + "binary-data") is { } bin)
            {
                try { data = Convert.FromBase64String(bin.Value); } catch (FormatException) { }
            }
            if (data is null || Images.Detect(data) is null) continue;
            var image = InlineImage.FromBytes(data,
                Length((string?)frame.Attribute(Svg + "width")) ?? 0, Length((string?)frame.Attribute(Svg + "height")) ?? 0);
            if (image is null) continue;
            if ((string?)frame.Attribute(Text + "anchor-type") is { } anchor && anchor != "as-char")
                ctx.Doc.LostFeatures.Add(LostFeature.ImageLayout);
            return image;
        }
        return null;
    }

    private static double? Length(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        var v = value.Trim();
        (string unit, double factor)[] units = [("cm", 72 / 2.54), ("mm", 72 / 25.4), ("in", 72), ("pt", 1), ("pc", 12), ("px", 0.75)];
        foreach (var (unit, factor) in units)
        {
            if (!v.EndsWith(unit, StringComparison.OrdinalIgnoreCase)) continue;
            if (double.TryParse(v[..^unit.Length], NumberStyles.Float, CultureInfo.InvariantCulture, out var n))
                return Math.Round(n * factor, 2);
        }
        return null;
    }

    private static void ApplyParaProps(XElement pp, Paragraph para)
    {
        var align = (string?)pp.Attribute(Fo + "text-align");
        if (align is not null)
            para.Alignment = align switch
            {
                "center" => TextAlignment.Center,
                "end" or "right" => TextAlignment.Right,
                "justify" => TextAlignment.Justify,
                _ => TextAlignment.Left,
            };
        if (Length((string?)pp.Attribute(Fo + "margin-left")) is { } ml) para.IndentLeftPt = ml;
        if (Length((string?)pp.Attribute(Fo + "text-indent")) is { } ti) para.FirstLineIndentPt = ti;
        if (Length((string?)pp.Attribute(Fo + "margin-top")) is { } mt) para.SpaceBeforePt = mt;
        if (Length((string?)pp.Attribute(Fo + "margin-bottom")) is { } mb) para.SpaceAfterPt = mb;
        var lh = (string?)pp.Attribute(Fo + "line-height");
        if (lh is not null && lh.EndsWith('%') &&
            double.TryParse(lh[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var pct))
            para.LineSpacing = Math.Round(pct / 100, 2);
        if ((string?)pp.Attribute(Fo + "break-before") == "page") para.PageBreakBefore = true;
    }

    private static RunFormat ApplyTextProps(XElement tp, RunFormat f)
    {
        var weight = (string?)tp.Attribute(Fo + "font-weight");
        if (weight is not null) f = f with { Bold = weight == "bold" || (int.TryParse(weight, out var w) && w >= 600) };
        var style = (string?)tp.Attribute(Fo + "font-style");
        if (style is not null) f = f with { Italic = style is "italic" or "oblique" };
        var ul = (string?)tp.Attribute(Style + "text-underline-style");
        if (ul is not null) f = f with { Underline = ul != "none" };
        var lt = (string?)tp.Attribute(Style + "text-line-through-style");
        if (lt is not null) f = f with { Strike = lt != "none" };
        var font = (string?)tp.Attribute(Style + "font-name") ?? (string?)tp.Attribute(Fo + "font-family");
        if (!string.IsNullOrWhiteSpace(font)) f = f with { Font = font.Trim('\'', '"') };
        var size = (string?)tp.Attribute(Fo + "font-size");
        if (size is not null && Length(size) is { } pt) f = f with { SizePt = pt };
        var color = (string?)tp.Attribute(Fo + "color");
        if (color is not null && RgbColor.TryParse(color, out var c)) f = f with { Color = c };
        var bg = (string?)tp.Attribute(Fo + "background-color");
        if (bg is not null) f = f with { Highlight = RgbColor.TryParse(bg, out var b) ? b : null };
        var pos = (string?)tp.Attribute(Style + "text-position");
        if (pos is not null)
        {
            var first = pos.Split(' ')[0];
            f = f with
            {
                Position = first == "super" || (first.EndsWith('%') && !first.StartsWith('-') && first != "0%") ? VerticalPosition.Superscript
                    : first == "sub" || first.StartsWith('-') ? VerticalPosition.Subscript
                    : VerticalPosition.Normal,
            };
        }
        return f;
    }

    // ========================= Escritura =========================

    public static void Write(TextDocument doc, Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);
        // "mimetype" debe ser la primera entrada y sin comprimir.
        var mt = zip.CreateEntry("mimetype", CompressionLevel.NoCompression);
        using (var s = mt.Open()) s.Write(Encoding.ASCII.GetBytes(MimeType));

        var fonts = new SortedSet<string>(StringComparer.OrdinalIgnoreCase) { TextDocument.DefaultFont };
        foreach (var p in doc.Paragraphs) foreach (var r in p.Runs) if (r.Format.Font is { } f) fonts.Add(f);

        var media = new List<InlineImage>();
        WriteEntry(zip, "content.xml", Content(doc, fonts, media));
        WriteEntry(zip, "styles.xml", Styles(fonts));
        for (int i = 0; i < media.Count; i++)
        {
            var entry = zip.CreateEntry(PicturePath(media[i], i), CompressionLevel.NoCompression);
            using var s = entry.Open();
            s.Write(media[i].Data);
        }
        WriteEntry(zip, "meta.xml", new XDocument(new XElement(Office + "document-meta",
            new XAttribute(XNamespace.Xmlns + "office", Office), new XAttribute(XNamespace.Xmlns + "meta", Meta),
            new XAttribute(Office + "version", "1.3"),
            new XElement(Office + "meta", new XElement(Meta + "generator", "simpleDocs")))));
        WriteEntry(zip, "META-INF/manifest.xml", new XDocument(new XElement(Manifest + "manifest",
            new XAttribute(XNamespace.Xmlns + "manifest", Manifest), new XAttribute(Manifest + "version", "1.3"),
            FileEntry("/", MimeType), FileEntry("content.xml", "text/xml"),
            FileEntry("styles.xml", "text/xml"), FileEntry("meta.xml", "text/xml"),
            media.Select((m, i) => FileEntry(PicturePath(m, i), Images.ContentType(m.Format))))));
    }

    private static string PicturePath(InlineImage image, int index) => $"Pictures/image{index + 1}.{Images.Extension(image.Format)}";

    private static XElement FileEntry(string path, string type) =>
        new(Manifest + "file-entry", new XAttribute(Manifest + "full-path", path), new XAttribute(Manifest + "media-type", type));

    private static void WriteEntry(ZipArchive zip, string path, XDocument xml)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
        using var s = entry.Open();
        using var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        xml.Declaration = new XDeclaration("1.0", "UTF-8", null);
        xml.Save(w);
    }

    private static string Pt(double v) => v.ToString("0.##", CultureInfo.InvariantCulture) + "pt";

    private static XAttribute[] Namespaces() =>
    [
        new(XNamespace.Xmlns + "office", Office), new(XNamespace.Xmlns + "style", Style),
        new(XNamespace.Xmlns + "text", Text), new(XNamespace.Xmlns + "fo", Fo),
        new(XNamespace.Xmlns + "table", Table), new(XNamespace.Xmlns + "draw", Draw),
        new(XNamespace.Xmlns + "svg", Svg), new(XNamespace.Xmlns + "xlink", XLink), new(Office + "version", "1.3"),
    ];

    private static XElement FontDecls(IEnumerable<string> fonts) =>
        new(Office + "font-face-decls", fonts.Select(f => new XElement(Style + "font-face",
            new XAttribute(Style + "name", f), new XAttribute(Svg + "font-family", f.Contains(' ') ? $"'{f}'" : f))));

    private static XElement TextProps(RunFormat f)
    {
        var tp = new XElement(Style + "text-properties");
        if (f.Bold) { tp.SetAttributeValue(Fo + "font-weight", "bold"); tp.SetAttributeValue(Style + "font-weight-complex", "bold"); }
        if (f.Italic) { tp.SetAttributeValue(Fo + "font-style", "italic"); tp.SetAttributeValue(Style + "font-style-complex", "italic"); }
        if (f.Underline)
        {
            tp.SetAttributeValue(Style + "text-underline-style", "solid");
            tp.SetAttributeValue(Style + "text-underline-width", "auto");
            tp.SetAttributeValue(Style + "text-underline-color", "font-color");
        }
        if (f.Strike) tp.SetAttributeValue(Style + "text-line-through-style", "solid");
        if (f.Font is { } font) tp.SetAttributeValue(Style + "font-name", font);
        if (f.SizePt is { } sz) tp.SetAttributeValue(Fo + "font-size", Pt(sz));
        if (f.Color is { } c) tp.SetAttributeValue(Fo + "color", "#" + c.Hex.ToLowerInvariant());
        if (f.Highlight is { } h) tp.SetAttributeValue(Fo + "background-color", "#" + h.Hex.ToLowerInvariant());
        if (f.Position != VerticalPosition.Normal)
            tp.SetAttributeValue(Style + "text-position", f.Position == VerticalPosition.Superscript ? "super 58%" : "sub 58%");
        return tp;
    }

    private static XDocument Content(TextDocument doc, IEnumerable<string> fonts, List<InlineImage> media)
    {
        var autoStyles = new XElement(Office + "automatic-styles");
        if (doc.Paragraphs.Any(p => p.Runs.Any(r => r.Image is not null)))
            // Imágenes como un carácter más, apoyadas en la línea base.
            autoStyles.Add(new XElement(Style + "style", new XAttribute(Style + "name", "fr1"), new XAttribute(Style + "family", "graphic"),
                new XElement(Style + "graphic-properties", new XAttribute(Style + "vertical-pos", "top"),
                    new XAttribute(Style + "vertical-rel", "baseline"), new XAttribute(Fo + "padding", "0cm"),
                    new XAttribute(Fo + "border", "none"))));
        var paraStyleKeys = new Dictionary<string, string>();
        var textStyleKeys = new Dictionary<RunFormat, string>();

        string ParaStyle(Paragraph p)
        {
            var parent = p.HeadingLevel > 0 ? $"Heading_20_{p.HeadingLevel}" : "Standard";
            var pp = new XElement(Style + "paragraph-properties",
                new XAttribute(Fo + "margin-top", Pt(p.SpaceBeforePt)),
                new XAttribute(Fo + "margin-bottom", Pt(p.SpaceAfterPt)),
                new XAttribute(Fo + "line-height", (p.LineSpacing * 100).ToString("0.##", CultureInfo.InvariantCulture) + "%"),
                new XAttribute(Fo + "text-align", p.Alignment switch
                {
                    TextAlignment.Center => "center",
                    TextAlignment.Right => "end",
                    TextAlignment.Justify => "justify",
                    _ => "start",
                }));
            if (p.List == ListKind.None && (p.IndentLeftPt != 0 || p.FirstLineIndentPt != 0))
            {
                pp.SetAttributeValue(Fo + "margin-left", Pt(p.IndentLeftPt));
                pp.SetAttributeValue(Fo + "text-indent", Pt(p.FirstLineIndentPt));
            }
            if (p.PageBreakBefore) pp.SetAttributeValue(Fo + "break-before", "page");
            var key = parent + "|" + pp;
            if (paraStyleKeys.TryGetValue(key, out var name)) return name;
            name = "P" + (paraStyleKeys.Count + 1);
            paraStyleKeys[key] = name;
            autoStyles.Add(new XElement(Style + "style", new XAttribute(Style + "name", name),
                new XAttribute(Style + "family", "paragraph"), new XAttribute(Style + "parent-style-name", parent), pp));
            return name;
        }

        string TextStyle(RunFormat f)
        {
            if (textStyleKeys.TryGetValue(f, out var name)) return name;
            name = "T" + (textStyleKeys.Count + 1);
            textStyleKeys[f] = name;
            autoStyles.Add(new XElement(Style + "style", new XAttribute(Style + "name", name),
                new XAttribute(Style + "family", "text"), TextProps(f)));
            return name;
        }

        var body = new XElement(Office + "text");
        // Pila de listas abiertas: (text:list, último text:list-item).
        var stack = new List<(XElement list, XElement? item)>();
        ListKind openKind = ListKind.None;

        foreach (var p in doc.Paragraphs)
        {
            var el = new XElement(p.HeadingLevel > 0 ? Text + "h" : Text + "p",
                new XAttribute(Text + "style-name", ParaStyle(p)));
            if (p.HeadingLevel > 0) el.Add(new XAttribute(Text + "outline-level", p.HeadingLevel));
            AddInline(el, p, f => f == RunFormat.Default ? null : TextStyle(f), media);

            if (p.List == ListKind.None)
            {
                stack.Clear();
                openKind = ListKind.None;
                body.Add(el);
                continue;
            }
            if (p.List != openKind) { stack.Clear(); openKind = p.List; }
            int depth = p.ListLevel + 1;
            while (stack.Count > depth) stack.RemoveAt(stack.Count - 1);
            while (stack.Count < depth)
            {
                var list = new XElement(Text + "list");
                if (stack.Count == 0)
                {
                    list.SetAttributeValue(Text + "style-name", p.List == ListKind.Bullet ? "L_Bullet" : "L_Number");
                    body.Add(list);
                }
                else
                {
                    var (parentList, parentItem) = stack[^1];
                    if (parentItem is null)
                    {
                        parentItem = new XElement(Text + "list-item");
                        parentList.Add(parentItem);
                        stack[^1] = (parentList, parentItem);
                    }
                    parentItem.Add(list);
                }
                stack.Add((list, null));
            }
            var item = new XElement(Text + "list-item", el);
            stack[^1].list.Add(item);
            stack[^1] = (stack[^1].list, item);
        }

        return new XDocument(new XElement(Office + "document-content", Namespaces(),
            FontDecls(fonts), autoStyles, new XElement(Office + "body", body)));
    }

    private static void AddInline(XElement target, Paragraph p, Func<RunFormat, string?> styleFor, List<InlineImage> media)
    {
        foreach (var run in p.Runs)
        {
            if (run.Image is { } image)
            {
                media.Add(image);
                target.Add(new XElement(Draw + "frame",
                    new XAttribute(Draw + "style-name", "fr1"), new XAttribute(Draw + "name", "Image" + media.Count),
                    new XAttribute(Text + "anchor-type", "as-char"),
                    new XAttribute(Svg + "width", Pt(image.WidthPt)), new XAttribute(Svg + "height", Pt(image.HeightPt)),
                    new XAttribute(Draw + "z-index", 0),
                    new XElement(Draw + "image", new XAttribute(XLink + "href", PicturePath(image, media.Count - 1)),
                        new XAttribute(XLink + "type", "simple"), new XAttribute(XLink + "show", "embed"), new XAttribute(XLink + "actuate", "onLoad"))));
                continue;
            }
            var style = styleFor(run.Format);
            XElement container = target;
            if (style is not null)
            {
                container = new XElement(Text + "span", new XAttribute(Text + "style-name", style));
                target.Add(container);
            }
            var sb = new StringBuilder();
            void Flush()
            {
                if (sb.Length > 0) { container.Add(new XText(sb.ToString())); sb.Clear(); }
            }
            var text = run.Text;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\t') { Flush(); container.Add(new XElement(Text + "tab")); }
                else if (ch == '\n') { Flush(); container.Add(new XElement(Text + "line-break")); }
                else if (ch == Run.ObjectChar) continue;
                else if (ch == ' ' && (i == 0 || text[i - 1] == ' ' || text[i - 1] == '\n' || text[i - 1] == '\t'))
                {
                    // Espacios iniciales o repetidos: text:s (si no, se colapsarían).
                    int n = 1;
                    while (i + 1 < text.Length && text[i + 1] == ' ') { n++; i++; }
                    Flush();
                    var s = new XElement(Text + "s");
                    if (n > 1) s.SetAttributeValue(Text + "c", n);
                    container.Add(s);
                }
                else if (XmlConvert.IsXmlChar(ch) || char.IsSurrogate(ch)) sb.Append(ch);
            }
            Flush();
        }
    }

    private static XDocument Styles(IEnumerable<string> fonts)
    {
        XElement ListStyle(string name, bool bullet)
        {
            var ls = new XElement(Text + "list-style", new XAttribute(Style + "name", name));
            string[] bullets = ["•", "◦", "▪"];
            for (int lvl = 1; lvl <= 10; lvl++)
            {
                var props = new XElement(Style + "list-level-properties",
                    new XAttribute(Text + "list-level-position-and-space-mode", "label-alignment"),
                    new XElement(Style + "list-level-label-alignment",
                        new XAttribute(Text + "label-followed-by", "listtab"),
                        new XAttribute(Text + "list-tab-stop-position", Pt(36 * lvl)),
                        new XAttribute(Fo + "text-indent", Pt(-18)),
                        new XAttribute(Fo + "margin-left", Pt(36 * lvl))));
                ls.Add(bullet
                    ? new XElement(Text + "list-level-style-bullet", new XAttribute(Text + "level", lvl),
                        new XAttribute(Text + "bullet-char", bullets[(lvl - 1) % 3]), props)
                    : new XElement(Text + "list-level-style-number", new XAttribute(Text + "level", lvl),
                        new XAttribute(Style + "num-suffix", "."),
                        new XAttribute(Style + "num-format", ((lvl - 1) % 3) switch { 0 => "1", 1 => "a", _ => "i" }), props));
            }
            return ls;
        }

        XElement Heading(int level) => new(Style + "style",
            new XAttribute(Style + "name", $"Heading_20_{level}"), new XAttribute(Style + "display-name", $"Heading {level}"),
            new XAttribute(Style + "family", "paragraph"), new XAttribute(Style + "parent-style-name", "Standard"),
            new XAttribute(Style + "next-style-name", "Standard"), new XAttribute(Style + "default-outline-level", level),
            new XElement(Style + "paragraph-properties", new XAttribute(Fo + "margin-top", Pt(level == 1 ? 18 : 12)),
                new XAttribute(Fo + "margin-bottom", Pt(6)), new XAttribute(Fo + "keep-with-next", "always")),
            new XElement(Style + "text-properties", new XAttribute(Fo + "font-size", Pt(TextDocument.HeadingSize(level))),
                new XAttribute(Fo + "font-weight", "bold")));

        return new XDocument(new XElement(Office + "document-styles", Namespaces(),
            FontDecls(fonts),
            new XElement(Office + "styles",
                new XElement(Style + "default-style", new XAttribute(Style + "family", "paragraph"),
                    new XElement(Style + "paragraph-properties", new XAttribute(Fo + "margin-bottom", Pt(6))),
                    new XElement(Style + "text-properties", new XAttribute(Style + "font-name", TextDocument.DefaultFont),
                        new XAttribute(Fo + "font-size", Pt(TextDocument.DefaultSizePt)),
                        new XAttribute(Fo + "language", Loc.DocumentLanguageTag[..2]), new XAttribute(Fo + "country", Loc.DocumentLanguageTag[3..]))),
                new XElement(Style + "style", new XAttribute(Style + "name", "Standard"), new XAttribute(Style + "family", "paragraph")),
                Heading(1), Heading(2), Heading(3),
                ListStyle("L_Bullet", true), ListStyle("L_Number", false)),
            new XElement(Office + "automatic-styles",
                new XElement(Style + "page-layout", new XAttribute(Style + "name", "pm1"),
                    new XElement(Style + "page-layout-properties",
                        new XAttribute(Fo + "page-width", "21cm"), new XAttribute(Fo + "page-height", "29.7cm"),
                        new XAttribute(Fo + "margin-top", "2.5cm"), new XAttribute(Fo + "margin-bottom", "2.5cm"),
                        new XAttribute(Fo + "margin-left", "3cm"), new XAttribute(Fo + "margin-right", "3cm")))),
            new XElement(Office + "master-styles",
                new XElement(Style + "master-page", new XAttribute(Style + "name", "Standard"),
                    new XAttribute(Style + "page-layout-name", "pm1")))));
    }
}
