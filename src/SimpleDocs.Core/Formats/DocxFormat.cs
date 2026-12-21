using SimpleOffice.Localization;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace SimpleDocs.Core.Formats;

/// <summary>
/// Lectura y escritura de Word (.docx, Office Open XML) para el subconjunto que maneja simpleDocs:
/// texto con formato, títulos, listas, alineación, sangrías, espaciado, saltos de página e imágenes en línea.
/// Las tablas se importan de forma simplificada y las imágenes flotantes pasan a estar en línea con el texto.
/// </summary>
public static class DocxFormat
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Pr = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string ImageRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    private const double EmuPerPt = 12700;
    private const string MainType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    // ========================= Lectura =========================

    public static TextDocument Read(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var docPath = FindMainDocument(zip);
        var docXml = LoadXml(zip, docPath) ?? throw new InvalidDataException(Loc.T("Docs.Err.NoWordDoc"));
        var dir = docPath.Contains('/') ? docPath[..(docPath.LastIndexOf('/') + 1)] : "";
        var ctx = new ReadContext(LoadXml(zip, dir + "styles.xml"), LoadXml(zip, dir + "numbering.xml"))
        {
            Zip = zip,
            Rels = ReadRelationships(zip, docPath),
        };

        var doc = new TextDocument();
        var body = docXml.Root?.Element(W + "body") ?? throw new InvalidDataException(Loc.T("Docs.Err.NoBody"));
        ReadBlocks(body, doc, ctx);
        if (doc.Paragraphs.Count == 0) doc.Paragraphs.Add(new Paragraph());
        return doc;
    }

    private static string FindMainDocument(ZipArchive zip)
    {
        var rels = LoadXml(zip, "_rels/.rels");
        var target = rels?.Root?.Elements(Pr + "Relationship")
            .FirstOrDefault(e => (string?)e.Attribute("Type") == MainType)?.Attribute("Target")?.Value;
        return target?.TrimStart('/') ?? "word/document.xml";
    }

    private static ZipArchiveEntry? FindEntry(ZipArchive zip, string path) =>
        zip.GetEntry(path) ?? zip.Entries.FirstOrDefault(e => e.FullName.Equals(path, StringComparison.OrdinalIgnoreCase));

    private static XDocument? LoadXml(ZipArchive zip, string path)
    {
        var entry = FindEntry(zip, path);
        if (entry is null) return null;
        using var s = entry.Open();
        return XDocument.Load(s, LoadOptions.PreserveWhitespace);
    }

    /// <summary>Relaciones de una parte (Id → ruta dentro del zip); las externas se omiten.</summary>
    private static Dictionary<string, string> ReadRelationships(ZipArchive zip, string partPath)
    {
        int slash = partPath.LastIndexOf('/');
        var dir = slash >= 0 ? partPath[..(slash + 1)] : "";
        var map = new Dictionary<string, string>();
        var rels = LoadXml(zip, dir + "_rels/" + partPath[(slash + 1)..] + ".rels");
        foreach (var rel in rels?.Root?.Elements(Pr + "Relationship") ?? [])
        {
            var id = (string?)rel.Attribute("Id");
            var target = (string?)rel.Attribute("Target");
            if (id is null || target is null || (string?)rel.Attribute("TargetMode") == "External") continue;
            map[id] = ResolvePath(dir, target);
        }
        return map;
    }

    private static string ResolvePath(string dir, string target)
    {
        if (target.StartsWith('/')) return target.TrimStart('/');
        var parts = new List<string>(dir.Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var part in target.Split('/'))
        {
            if (part == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (part is not ("." or "")) parts.Add(part);
        }
        return string.Join('/', parts);
    }

    private sealed class ReadContext
    {
        public ZipArchive? Zip;
        public Dictionary<string, string> Rels = new();
        public readonly Dictionary<string, int> HeadingStyles = new(StringComparer.OrdinalIgnoreCase);
        public readonly Dictionary<string, XElement> ParagraphStyles = new(StringComparer.OrdinalIgnoreCase);
        public readonly Dictionary<string, Dictionary<int, ListKind>> Numbering = new();
        public readonly XElement? DefaultRunProps;
        public readonly XElement? DefaultParaProps;
        public bool PendingPageBreak;

        public ReadContext(XDocument? styles, XDocument? numbering)
        {
            if (styles?.Root is { } sr)
            {
                DefaultRunProps = sr.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr");
                DefaultParaProps = sr.Element(W + "docDefaults")?.Element(W + "pPrDefault")?.Element(W + "pPr");
                foreach (var st in sr.Elements(W + "style"))
                {
                    if ((string?)st.Attribute(W + "type") != "paragraph") continue;
                    var id = (string?)st.Attribute(W + "styleId");
                    if (id is null) continue;
                    ParagraphStyles[id] = st;
                    var name = (string?)st.Element(W + "name")?.Attribute(W + "val") ?? id;
                    int level = HeadingLevelFromName(name);
                    if (level == 0) level = HeadingLevelFromName(id);
                    var outline = st.Element(W + "pPr")?.Element(W + "outlineLvl")?.Attribute(W + "val");
                    if (level == 0 && outline is not null && int.TryParse(outline.Value, out var ol) && ol <= 2) level = ol + 1;
                    if (level > 0) HeadingStyles[id] = Math.Min(level, 3);
                }
            }
            if (numbering?.Root is { } nr)
            {
                var abstracts = new Dictionary<string, Dictionary<int, ListKind>>();
                foreach (var an in nr.Elements(W + "abstractNum"))
                {
                    var id = (string?)an.Attribute(W + "abstractNumId");
                    if (id is null) continue;
                    var levels = new Dictionary<int, ListKind>();
                    foreach (var lvl in an.Elements(W + "lvl"))
                    {
                        int ilvl = (int?)lvl.Attribute(W + "ilvl") ?? 0;
                        var fmt = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val") ?? "bullet";
                        levels[ilvl] = fmt is "bullet" or "none" ? ListKind.Bullet : ListKind.Number;
                    }
                    abstracts[id] = levels;
                }
                foreach (var num in nr.Elements(W + "num"))
                {
                    var id = (string?)num.Attribute(W + "numId");
                    var abs = (string?)num.Element(W + "abstractNumId")?.Attribute(W + "val");
                    if (id is not null && abs is not null && abstracts.TryGetValue(abs, out var levels)) Numbering[id] = levels;
                }
            }
        }

        private static int HeadingLevelFromName(string name)
        {
            var n = name.Replace(" ", "").ToLowerInvariant();
            foreach (var prefix in new[] { "heading", "título", "titulo", "títol", "titol", "titolo", "berschrift", "titre" })
            {
                int i = n.IndexOf(prefix, StringComparison.Ordinal);
                if (i < 0) continue;
                var rest = n[(i + prefix.Length)..];
                if (rest.Length > 0 && char.IsAsciiDigit(rest[0])) return rest[0] - '0';
            }
            return 0;
        }
    }

    private static void ReadBlocks(XElement container, TextDocument doc, ReadContext ctx)
    {
        foreach (var el in container.Elements())
        {
            if (el.Name == W + "p") doc.Paragraphs.Add(ReadParagraph(el, ctx, doc));
            else if (el.Name == W + "tbl") ReadTable(el, doc, ctx);
            else if (el.Name == W + "sdt") ReadBlocks(el.Element(W + "sdtContent") ?? el, doc, ctx);
            else if (el.Name == W + "customXml") ReadBlocks(el, doc, ctx);
        }
    }

    /// <summary>Las tablas se aplanan: una fila = un párrafo con las celdas separadas por tabuladores.</summary>
    private static void ReadTable(XElement tbl, TextDocument doc, ReadContext ctx)
    {
        doc.LostFeatures.Add(LostFeature.Tables);
        foreach (var tr in tbl.Elements(W + "tr"))
        {
            var row = new Paragraph();
            if (ctx.PendingPageBreak) { row.PageBreakBefore = true; ctx.PendingPageBreak = false; }
            bool first = true;
            foreach (var tc in tr.Elements(W + "tc"))
            {
                if (!first) row.Runs.Add(new Run("\t"));
                first = false;
                bool firstPara = true;
                foreach (var p in tc.Descendants(W + "p"))
                {
                    var para = ReadParagraph(p, ctx, doc);
                    if (!firstPara) row.Runs.Add(new Run(" "));
                    firstPara = false;
                    row.Runs.AddRange(para.Runs);
                }
            }
            row.Normalize();
            ctx.PendingPageBreak = false;
            doc.Paragraphs.Add(row);
        }
    }

    private static Paragraph ReadParagraph(XElement p, ReadContext ctx, TextDocument doc)
    {
        var para = new Paragraph();
        var pPr = p.Element(W + "pPr");
        var styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
        XElement? stylePPr = null, styleRPr = null;
        if (styleId is not null && ctx.ParagraphStyles.TryGetValue(styleId, out var st))
        {
            stylePPr = st.Element(W + "pPr");
            styleRPr = st.Element(W + "rPr");
        }
        else if (ctx.ParagraphStyles.TryGetValue("Normal", out var normal))
        {
            stylePPr = normal.Element(W + "pPr");
            styleRPr = normal.Element(W + "rPr");
        }
        if (styleId is not null && ctx.HeadingStyles.TryGetValue(styleId, out var level)) para.HeadingLevel = level;

        // Propiedades de párrafo: valores por defecto → estilo → directas.
        foreach (var src in new[] { ctx.DefaultParaProps, stylePPr, pPr })
            if (src is not null) ApplyParaProps(src, para, ctx);

        if (ctx.PendingPageBreak) { para.PageBreakBefore = true; ctx.PendingPageBreak = false; }

        var baseFormat = RunFormat.Default;
        foreach (var src in new[] { ctx.DefaultRunProps, styleRPr })
            if (src is not null) baseFormat = ApplyRunProps(src, baseFormat);
        if (para.HeadingLevel > 0) baseFormat = baseFormat with { Bold = true, SizePt = TextDocument.HeadingSize(para.HeadingLevel) };

        ReadInline(p, para, baseFormat, ctx, doc);
        para.Normalize();
        return para;
    }

    private static void ApplyParaProps(XElement pPr, Paragraph para, ReadContext ctx)
    {
        var jc = (string?)pPr.Element(W + "jc")?.Attribute(W + "val");
        if (jc is not null)
            para.Alignment = jc switch
            {
                "center" => TextAlignment.Center,
                "right" or "end" => TextAlignment.Right,
                "both" or "distribute" => TextAlignment.Justify,
                _ => TextAlignment.Left,
            };
        if (pPr.Element(W + "ind") is { } ind)
        {
            var left = ind.Attribute(W + "left") ?? ind.Attribute(W + "start");
            if (left is not null) para.IndentLeftPt = Twips(left.Value);
            if (ind.Attribute(W + "firstLine") is { } fl) para.FirstLineIndentPt = Twips(fl.Value);
            if (ind.Attribute(W + "hanging") is { } h) para.FirstLineIndentPt = -Twips(h.Value);
        }
        if (pPr.Element(W + "spacing") is { } sp)
        {
            if (sp.Attribute(W + "before") is { } b) para.SpaceBeforePt = Twips(b.Value);
            if (sp.Attribute(W + "after") is { } a) para.SpaceAfterPt = Twips(a.Value);
            if (sp.Attribute(W + "line") is { } l && double.TryParse(l.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var line))
            {
                var rule = (string?)sp.Attribute(W + "lineRule") ?? "auto";
                if (rule == "auto") para.LineSpacing = Math.Round(line / 240.0, 2);
            }
        }
        if (pPr.Element(W + "pageBreakBefore") is { } pbb && IsOn(pbb)) para.PageBreakBefore = true;
        if (pPr.Element(W + "outlineLvl") is { } olvl && para.HeadingLevel == 0 &&
            int.TryParse((string?)olvl.Attribute(W + "val"), out var ol) && ol <= 2)
            para.HeadingLevel = ol + 1;
        if (pPr.Element(W + "numPr") is { } numPr)
        {
            var numId = (string?)numPr.Element(W + "numId")?.Attribute(W + "val");
            int ilvl = (int?)numPr.Element(W + "ilvl")?.Attribute(W + "val") ?? 0;
            if (numId is null || numId == "0") para.List = ListKind.None;
            else
            {
                para.ListLevel = Math.Clamp(ilvl, 0, 8);
                para.List = ctx.Numbering.TryGetValue(numId, out var levels) && levels.TryGetValue(ilvl, out var kind) ? kind : ListKind.Bullet;
            }
        }
    }

    private static double Twips(string value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? Math.Round(v / 20.0, 2) : 0;

    private static bool IsOn(XElement toggle)
    {
        var v = (string?)toggle.Attribute(W + "val");
        return v is null or "1" or "true" or "on";
    }

    private static RunFormat ApplyRunProps(XElement rPr, RunFormat f)
    {
        if (rPr.Element(W + "b") is { } b) f = f with { Bold = IsOn(b) };
        if (rPr.Element(W + "i") is { } i) f = f with { Italic = IsOn(i) };
        if (rPr.Element(W + "u") is { } u) f = f with { Underline = (string?)u.Attribute(W + "val") is not ("none" or null) || u.Attribute(W + "val") is null };
        if (rPr.Element(W + "strike") is { } s) f = f with { Strike = IsOn(s) };
        if (rPr.Element(W + "dstrike") is { } ds && IsOn(ds)) f = f with { Strike = true };
        if (rPr.Element(W + "vertAlign") is { } va)
            f = f with
            {
                Position = (string?)va.Attribute(W + "val") switch
                {
                    "superscript" => VerticalPosition.Superscript,
                    "subscript" => VerticalPosition.Subscript,
                    _ => VerticalPosition.Normal,
                },
            };
        if (rPr.Element(W + "rFonts") is { } rf)
        {
            var font = (string?)rf.Attribute(W + "ascii") ?? (string?)rf.Attribute(W + "hAnsi");
            if (!string.IsNullOrEmpty(font)) f = f with { Font = font };
        }
        if (rPr.Element(W + "sz") is { } sz && double.TryParse((string?)sz.Attribute(W + "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var half))
            f = f with { SizePt = half / 2 };
        if (rPr.Element(W + "color") is { } c)
        {
            var val = (string?)c.Attribute(W + "val");
            f = f with { Color = val is not null && val != "auto" && RgbColor.TryParse(val, out var col) ? col : null };
        }
        if (rPr.Element(W + "highlight") is { } hl)
        {
            var val = (string?)hl.Attribute(W + "val");
            f = f with { Highlight = HighlightColor(val) };
        }
        else if (rPr.Element(W + "shd") is { } shd)
        {
            var fill = (string?)shd.Attribute(W + "fill");
            if (fill is not null && fill != "auto" && RgbColor.TryParse(fill, out var col) && col != new RgbColor(255, 255, 255))
                f = f with { Highlight = col };
        }
        return f;
    }

    private static readonly Dictionary<string, RgbColor> HighlightNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["yellow"] = new(255, 255, 0), ["green"] = new(0, 255, 0), ["cyan"] = new(0, 255, 255),
        ["magenta"] = new(255, 0, 255), ["blue"] = new(0, 0, 255), ["red"] = new(255, 0, 0),
        ["darkBlue"] = new(0, 0, 139), ["darkCyan"] = new(0, 139, 139), ["darkGreen"] = new(0, 100, 0),
        ["darkMagenta"] = new(139, 0, 139), ["darkRed"] = new(139, 0, 0), ["darkYellow"] = new(128, 128, 0),
        ["darkGray"] = new(169, 169, 169), ["lightGray"] = new(211, 211, 211), ["black"] = new(0, 0, 0),
    };

    private static RgbColor? HighlightColor(string? name) =>
        name is not null && HighlightNames.TryGetValue(name, out var c) ? c : null;

    private static void ReadInline(XElement parent, Paragraph para, RunFormat baseFormat, ReadContext ctx, TextDocument doc)
    {
        bool inFieldCode = false;
        foreach (var el in parent.Elements())
        {
            var name = el.Name;
            if (name == W + "r")
            {
                var f = baseFormat;
                if (el.Element(W + "rPr") is { } rPr) f = ApplyRunProps(rPr, f);
                var sb = new StringBuilder();
                void Flush()
                {
                    if (sb.Length > 0) { para.Runs.Add(new Run(sb.ToString(), f)); sb.Clear(); }
                }
                foreach (var c in el.Elements())
                {
                    if (c.Name == W + "fldChar")
                    {
                        var type = (string?)c.Attribute(W + "fldCharType");
                        if (type == "begin") inFieldCode = true;
                        else if (type is "separate" or "end") inFieldCode = false;
                    }
                    else if (inFieldCode) continue;
                    else if (c.Name == W + "t") sb.Append(c.Value);
                    else if (c.Name == W + "tab" || c.Name == W + "ptab") sb.Append('\t');
                    else if (c.Name == W + "br" || c.Name == W + "cr")
                    {
                        if ((string?)c.Attribute(W + "type") == "page")
                        {
                            // Salto de página: pasa al párrafo siguiente.
                            ctx.PendingPageBreak = true;
                        }
                        else sb.Append('\n');
                    }
                    else if (c.Name == W + "noBreakHyphen") sb.Append('\u2011');
                    else if (c.Name == W + "softHyphen") sb.Append('\u00AD');
                    else if (c.Name == W + "sym")
                    {
                        var code = (string?)c.Attribute(W + "char");
                        if (code is not null && int.TryParse(code, NumberStyles.HexNumber, null, out var cp) && cp < 0xF000) sb.Append((char)cp);
                    }
                    else if (c.Name == W + "drawing" || c.Name == W + "pict" || c.Name == W + "object" || c.Name == Mc + "AlternateContent")
                    {
                        Flush();
                        if (ReadGraphic(c, ctx, doc) is { } image) para.Runs.Add(Run.ForImage(image, f));
                        else
                        {
                            doc.LostFeatures.Add(LostFeature.Drawings);
                            sb.Append(Loc.T("Docs.ImagePlaceholder"));
                        }
                    }
                }
                Flush();
            }
            else if (name == W + "hyperlink" || name == W + "smartTag" || name == W + "fldSimple" ||
                     name == W + "ins" || name == W + "customXml" || name == W + "bdo" || name == W + "dir")
            {
                ReadInline(el, para, baseFormat, ctx, doc);
            }
            else if (name == W + "sdt")
            {
                ReadInline(el.Element(W + "sdtContent") ?? el, para, baseFormat, ctx, doc);
            }
            // w:del (texto borrado con control de cambios), w:bookmark*, w:proofErr... se ignoran.
        }
    }

    /// <summary>
    /// Imagen de un dibujo: DrawingML (w:drawing), VML antiguo (w:pict, vista previa de w:object) o
    /// mc:AlternateContent (se prueba cada alternativa). Null si no es una imagen (formas, gráficos...).
    /// </summary>
    private static InlineImage? ReadGraphic(XElement el, ReadContext ctx, TextDocument doc)
    {
        if (el.Name == Mc + "AlternateContent")
        {
            foreach (var alt in el.Elements())
                foreach (var g in alt.Elements())
                    if (ReadGraphic(g, ctx, doc) is { } img) return img;
            return null;
        }
        if (el.Name == W + "drawing")
        {
            var frame = el.Element(Wp + "inline") ?? el.Element(Wp + "anchor");
            var embed = (string?)frame?.Descendants(A + "blip").FirstOrDefault()?.Attribute(R + "embed");
            if (frame is null || embed is null || LoadImage(ctx, embed) is not { } data) return null;
            var extent = frame.Element(Wp + "extent");
            double w = ((double?)extent?.Attribute("cx") ?? 0) / EmuPerPt, h = ((double?)extent?.Attribute("cy") ?? 0) / EmuPerPt;
            var image = InlineImage.FromBytes(data, Math.Round(w, 2), Math.Round(h, 2));
            if (image is not null && frame.Name == Wp + "anchor") doc.LostFeatures.Add(LostFeature.ImageLayout);
            return image;
        }
        // VML: <v:shape style="width:120pt;height:80pt"><v:imagedata r:id="rId5"/></v:shape>
        var imageData = el.Descendants(V + "imagedata").FirstOrDefault();
        var id = (string?)imageData?.Attribute(R + "id");
        if (id is null || LoadImage(ctx, id) is not { } bytes) return null;
        var style = (string?)imageData!.Parent?.Attribute("style") ?? "";
        double sw = 0, sh = 0;
        foreach (var decl in style.Split(';'))
        {
            var kv = decl.Split(':', 2);
            if (kv.Length != 2) continue;
            var key = kv[0].Trim().ToLowerInvariant();
            if (key == "width") sw = CssLength(kv[1]);
            else if (key == "height") sh = CssLength(kv[1]);
            else if (key == "position" && kv[1].Trim() == "absolute") doc.LostFeatures.Add(LostFeature.ImageLayout);
        }
        return InlineImage.FromBytes(bytes, sw, sh);
    }

    private static byte[]? LoadImage(ReadContext ctx, string relId)
    {
        if (ctx.Zip is null || !ctx.Rels.TryGetValue(relId, out var path) || FindEntry(ctx.Zip, path) is not { } entry) return null;
        using var s = entry.Open();
        using var ms = new MemoryStream();
        s.CopyTo(ms);
        var bytes = ms.ToArray();
        return Images.Detect(bytes) is null ? null : bytes;
    }

    /// <summary>Longitud CSS de VML (pt, in, cm, mm, px) en puntos.</summary>
    private static double CssLength(string value)
    {
        var v = value.Trim().ToLowerInvariant();
        (string unit, double factor)[] units = [("pt", 1), ("in", 72), ("cm", 72 / 2.54), ("mm", 72 / 25.4), ("px", 0.75)];
        foreach (var (unit, factor) in units)
            if (v.EndsWith(unit, StringComparison.Ordinal) &&
                double.TryParse(v[..^unit.Length], NumberStyles.Float, CultureInfo.InvariantCulture, out var n))
                return Math.Round(n * factor, 2);
        return double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var px) ? px * 0.75 : 0;
    }

    // ========================= Escritura =========================

    public static void Write(TextDocument doc, Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);
        var numbering = new List<(int numId, int abstractId)>();
        var media = new List<InlineImage>();
        var documentXml = DocumentXml(doc, numbering, media);

        WriteEntry(zip, "[Content_Types].xml", ContentTypes(media.Select(m => m.Format).Distinct()));
        WriteEntry(zip, "_rels/.rels", new XDocument(new XElement(Pr + "Relationships",
            Rel("rId1", MainType, "word/document.xml"))));
        WriteEntry(zip, "word/_rels/document.xml.rels", new XDocument(new XElement(Pr + "Relationships",
            Rel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml"),
            Rel("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml"),
            media.Select((m, i) => Rel(ImageRelId(i), ImageRelType, MediaPath(m, i))))));
        WriteEntry(zip, "word/styles.xml", Styles());
        WriteEntry(zip, "word/document.xml", documentXml);
        WriteEntry(zip, "word/numbering.xml", NumberingXml(numbering));
        for (int i = 0; i < media.Count; i++)
        {
            // Las imágenes ya están comprimidas (PNG, JPEG...): se guardan tal cual.
            var entry = zip.CreateEntry("word/" + MediaPath(media[i], i), CompressionLevel.NoCompression);
            using var s = entry.Open();
            s.Write(media[i].Data);
        }
    }

    private static string ImageRelId(int index) => "rIdImg" + (index + 1);
    private static string MediaPath(InlineImage image, int index) => $"media/image{index + 1}.{Images.Extension(image.Format)}";

    private static XElement Rel(string id, string type, string target) =>
        new(Pr + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target));

    private static void WriteEntry(ZipArchive zip, string path, XDocument xml)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
        using var s = entry.Open();
        using var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        xml.Declaration = new XDeclaration("1.0", "UTF-8", "yes");
        xml.Save(w);
    }

    private static XDocument ContentTypes(IEnumerable<ImageFormat> imageFormats) => new(new XElement(Ct + "Types",
        new XElement(Ct + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
        new XElement(Ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
        imageFormats.Select(f => new XElement(Ct + "Default", new XAttribute("Extension", Images.Extension(f)), new XAttribute("ContentType", Images.ContentType(f)))),
        new XElement(Ct + "Override", new XAttribute("PartName", "/word/document.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")),
        new XElement(Ct + "Override", new XAttribute("PartName", "/word/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")),
        new XElement(Ct + "Override", new XAttribute("PartName", "/word/numbering.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"))));

    private static XAttribute Val(object v) => new(W + "val", Convert.ToString(v, CultureInfo.InvariantCulture)!);
    private static string TwipsStr(double pt) => ((int)Math.Round(pt * 20)).ToString(CultureInfo.InvariantCulture);

    private static XDocument Styles()
    {
        XElement Heading(int level) => new(W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", $"Heading{level}"),
            new XElement(W + "name", Val($"heading {level}")),
            new XElement(W + "basedOn", Val("Normal")), new XElement(W + "next", Val("Normal")), new XElement(W + "qFormat"),
            new XElement(W + "pPr", new XElement(W + "keepNext"),
                new XElement(W + "spacing", new XAttribute(W + "before", level == 1 ? "360" : "240"), new XAttribute(W + "after", "120")),
                new XElement(W + "outlineLvl", Val(level - 1))),
            new XElement(W + "rPr", new XElement(W + "b"), new XElement(W + "sz", Val((int)(TextDocument.HeadingSize(level) * 2)))));

        return new XDocument(new XElement(W + "styles", new XAttribute(XNamespace.Xmlns + "w", W),
            new XElement(W + "docDefaults",
                new XElement(W + "rPrDefault", new XElement(W + "rPr",
                    new XElement(W + "rFonts", new XAttribute(W + "ascii", TextDocument.DefaultFont), new XAttribute(W + "hAnsi", TextDocument.DefaultFont), new XAttribute(W + "cs", TextDocument.DefaultFont)),
                    new XElement(W + "sz", Val((int)(TextDocument.DefaultSizePt * 2))),
                    new XElement(W + "lang", Val(Loc.DocumentLanguageTag)))),
                new XElement(W + "pPrDefault", new XElement(W + "pPr",
                    new XElement(W + "spacing", new XAttribute(W + "after", "120"), new XAttribute(W + "line", "276"), new XAttribute(W + "lineRule", "auto"))))),
            new XElement(W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "default", "1"), new XAttribute(W + "styleId", "Normal"),
                new XElement(W + "name", Val("Normal")), new XElement(W + "qFormat")),
            Heading(1), Heading(2), Heading(3),
            new XElement(W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", "ListParagraph"),
                new XElement(W + "name", Val("List Paragraph")), new XElement(W + "basedOn", Val("Normal")))));
    }

    private static XDocument DocumentXml(TextDocument doc, List<(int numId, int abstractId)> numbering, List<InlineImage> media)
    {
        var body = new XElement(W + "body");
        ListKind prevList = ListKind.None;
        int currentNum = 0;
        foreach (var p in doc.Paragraphs)
        {
            if (p.List == ListKind.None) { prevList = ListKind.None; }
            else if (p.List != prevList || currentNum == 0 || (p.ListLevel == 0 && prevList == ListKind.None))
            {
                // Cada bloque de lista contiguo tiene su propia numeración (que empieza en 1).
                currentNum = numbering.Count + 1;
                numbering.Add((currentNum, p.List == ListKind.Bullet ? 0 : 1));
                prevList = p.List;
            }
            body.Add(ParagraphXml(p, p.List == ListKind.None ? 0 : currentNum, media));
        }
        body.Add(new XElement(W + "sectPr",
            new XElement(W + "pgSz", new XAttribute(W + "w", "11906"), new XAttribute(W + "h", "16838")),
            new XElement(W + "pgMar", new XAttribute(W + "top", "1417"), new XAttribute(W + "right", "1701"),
                new XAttribute(W + "bottom", "1417"), new XAttribute(W + "left", "1701"),
                new XAttribute(W + "header", "708"), new XAttribute(W + "footer", "708"), new XAttribute(W + "gutter", "0"))));
        return new XDocument(new XElement(W + "document",
            new XAttribute(XNamespace.Xmlns + "w", W), new XAttribute(XNamespace.Xmlns + "r", R),
            new XAttribute(XNamespace.Xmlns + "wp", Wp), new XAttribute(XNamespace.Xmlns + "a", A),
            new XAttribute(XNamespace.Xmlns + "pic", Pic), body));
    }

    private static XElement ParagraphXml(Paragraph p, int numId, List<InlineImage> media)
    {
        var pPr = new XElement(W + "pPr");
        if (p.HeadingLevel > 0) pPr.Add(new XElement(W + "pStyle", Val($"Heading{p.HeadingLevel}")));
        else if (numId > 0) pPr.Add(new XElement(W + "pStyle", Val("ListParagraph")));
        if (p.PageBreakBefore) pPr.Add(new XElement(W + "pageBreakBefore"));
        if (numId > 0)
            pPr.Add(new XElement(W + "numPr", new XElement(W + "ilvl", Val(p.ListLevel)), new XElement(W + "numId", Val(numId))));
        pPr.Add(new XElement(W + "spacing",
            new XAttribute(W + "before", TwipsStr(p.SpaceBeforePt)), new XAttribute(W + "after", TwipsStr(p.SpaceAfterPt)),
            new XAttribute(W + "line", ((int)Math.Round(p.LineSpacing * 240)).ToString(CultureInfo.InvariantCulture)),
            new XAttribute(W + "lineRule", "auto")));
        if (numId == 0 && (p.IndentLeftPt != 0 || p.FirstLineIndentPt != 0))
        {
            var ind = new XElement(W + "ind", new XAttribute(W + "left", TwipsStr(p.IndentLeftPt)));
            if (p.FirstLineIndentPt > 0) ind.Add(new XAttribute(W + "firstLine", TwipsStr(p.FirstLineIndentPt)));
            else if (p.FirstLineIndentPt < 0) ind.Add(new XAttribute(W + "hanging", TwipsStr(-p.FirstLineIndentPt)));
            pPr.Add(ind);
        }
        if (p.Alignment != TextAlignment.Left)
            pPr.Add(new XElement(W + "jc", Val(p.Alignment switch
            {
                TextAlignment.Center => "center",
                TextAlignment.Right => "right",
                _ => "both",
            })));

        var para = new XElement(W + "p", pPr);
        foreach (var run in p.Runs)
        {
            if (run.Image is { } image)
            {
                media.Add(image);
                para.Add(new XElement(W + "r", DrawingXml(image, media.Count)));
            }
            else AddRunXml(para, run);
        }
        return para;
    }

    private static void AddRunXml(XElement para, Run run)
    {
        var f = run.Format;
        var rPr = new XElement(W + "rPr");
        if (f.Font is not null)
            rPr.Add(new XElement(W + "rFonts", new XAttribute(W + "ascii", f.Font), new XAttribute(W + "hAnsi", f.Font), new XAttribute(W + "cs", f.Font)));
        if (f.Bold) rPr.Add(new XElement(W + "b"));
        if (f.Italic) rPr.Add(new XElement(W + "i"));
        if (f.Strike) rPr.Add(new XElement(W + "strike"));
        if (f.Color is { } c) rPr.Add(new XElement(W + "color", Val(c.Hex)));
        if (f.SizePt is { } sz) rPr.Add(new XElement(W + "sz", Val((int)Math.Round(sz * 2))));
        if (f.Highlight is { } h) rPr.Add(new XElement(W + "shd", Val("clear"), new XAttribute(W + "color", "auto"), new XAttribute(W + "fill", h.Hex)));
        if (f.Underline) rPr.Add(new XElement(W + "u", Val("single")));
        if (f.Position != VerticalPosition.Normal)
            rPr.Add(new XElement(W + "vertAlign", Val(f.Position == VerticalPosition.Superscript ? "superscript" : "subscript")));

        // Un w:r por segmento; tabuladores y saltos de línea son elementos propios.
        var r = new XElement(W + "r");
        if (rPr.HasElements) r.Add(rPr);
        var sb = new StringBuilder();
        void Flush()
        {
            if (sb.Length == 0) return;
            r.Add(new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), sb.ToString()));
            sb.Clear();
        }
        foreach (var ch in run.Text)
        {
            if (ch == '\t') { Flush(); r.Add(new XElement(W + "tab")); }
            else if (ch == '\n') { Flush(); r.Add(new XElement(W + "br")); }
            else if (ch == Run.ObjectChar) continue;
            else if (XmlConvert.IsXmlChar(ch) || char.IsSurrogate(ch)) sb.Append(ch);
        }
        Flush();
        para.Add(r);
    }

    /// <summary>Imagen en línea con el texto (DrawingML, como la escribe Word).</summary>
    private static XElement DrawingXml(InlineImage image, int number)
    {
        var cx = ((long)Math.Round(image.WidthPt * EmuPerPt)).ToString(CultureInfo.InvariantCulture);
        var cy = ((long)Math.Round(image.HeightPt * EmuPerPt)).ToString(CultureInfo.InvariantCulture);
        var name = $"image{number}.{Images.Extension(image.Format)}";
        return new XElement(W + "drawing",
            new XElement(Wp + "inline", new XAttribute("distT", 0), new XAttribute("distB", 0), new XAttribute("distL", 0), new XAttribute("distR", 0),
                new XElement(Wp + "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                new XElement(Wp + "effectExtent", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", 0), new XAttribute("b", 0)),
                new XElement(Wp + "docPr", new XAttribute("id", number), new XAttribute("name", name)),
                new XElement(Wp + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noChangeAspect", 1))),
                new XElement(A + "graphic",
                    new XElement(A + "graphicData", new XAttribute("uri", Pic.NamespaceName),
                        new XElement(Pic + "pic",
                            new XElement(Pic + "nvPicPr",
                                new XElement(Pic + "cNvPr", new XAttribute("id", 0), new XAttribute("name", name)),
                                new XElement(Pic + "cNvPicPr")),
                            new XElement(Pic + "blipFill",
                                new XElement(A + "blip", new XAttribute(R + "embed", ImageRelId(number - 1))),
                                new XElement(A + "stretch", new XElement(A + "fillRect"))),
                            new XElement(Pic + "spPr",
                                new XElement(A + "xfrm",
                                    new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                                    new XElement(A + "ext", new XAttribute("cx", cx), new XAttribute("cy", cy))),
                                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))))))));
    }

    private static XElement BulletFont(string font) =>
        new(W + "rPr", new XElement(W + "rFonts", new XAttribute(W + "ascii", font), new XAttribute(W + "hAnsi", font), new XAttribute(W + "hint", "default")));

    private static XDocument NumberingXml(List<(int numId, int abstractId)> nums)
    {
        string[] bullets = ["\u2022", "o", "\u25AA"];
        XElement Abstract(int id, bool bullet)
        {
            var an = new XElement(W + "abstractNum", new XAttribute(W + "abstractNumId", id), new XElement(W + "multiLevelType", Val("hybridMultilevel")));
            for (int lvl = 0; lvl < 9; lvl++)
            {
                an.Add(new XElement(W + "lvl", new XAttribute(W + "ilvl", lvl),
                    new XElement(W + "start", Val(1)),
                    new XElement(W + "numFmt", Val(bullet ? "bullet" : lvl % 3 == 0 ? "decimal" : lvl % 3 == 1 ? "lowerLetter" : "lowerRoman")),
                    new XElement(W + "lvlText", Val(bullet ? bullets[lvl % 3] : $"%{lvl + 1}.")),
                    new XElement(W + "lvlJc", Val("left")),
                    new XElement(W + "pPr", new XElement(W + "ind",
                        new XAttribute(W + "left", (720 * (lvl + 1)).ToString(CultureInfo.InvariantCulture)),
                        new XAttribute(W + "hanging", "360"))),
                    bullet ? BulletFont(lvl % 3 == 0 ? "Symbol" : lvl % 3 == 1 ? "Courier New" : "Wingdings") : null));
            }
            return an;
        }

        // Con fuente Symbol la viñeta se escribe con el código privado F0B7.
        var root = new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W), Abstract(0, true), Abstract(1, false));
        foreach (var lvlText in root.Descendants(W + "lvlText").Where(e => (string?)e.Attribute(W + "val") == "\u2022"))
            lvlText.SetAttributeValue(W + "val", "\uF0B7");
        foreach (var lvlText in root.Descendants(W + "lvlText").Where(e => (string?)e.Attribute(W + "val") == "\u25AA"))
            lvlText.SetAttributeValue(W + "val", "\uF0A7");
        foreach (var (numId, abstractId) in nums)
        {
            var num = new XElement(W + "num", new XAttribute(W + "numId", numId), new XElement(W + "abstractNumId", Val(abstractId)));
            if (abstractId == 1)
                num.Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", 0), new XElement(W + "startOverride", Val(1))));
            root.Add(num);
        }
        return new XDocument(root);
    }
}
