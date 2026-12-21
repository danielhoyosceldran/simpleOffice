using System.IO.Compression;
using System.Xml.Linq;
using SimpleDocs.Core;
using SimpleDocs.Core.Formats;

namespace SimpleDocs.Tests;

public class FormatTests
{
    private static TextDocument Sample()
    {
        var doc = new TextDocument();
        doc.Paragraphs.Add(new Paragraph("Informe anual") { HeadingLevel = 1 });
        var p = new Paragraph { Alignment = TextAlignment.Justify, FirstLineIndentPt = 18 };
        p.Runs.Add(new Run("Texto normal, "));
        p.Runs.Add(new Run("negrita", RunFormat.Default with { Bold = true }));
        p.Runs.Add(new Run(" y "));
        p.Runs.Add(new Run("cursiva roja", RunFormat.Default with { Italic = true, Color = new RgbColor(200, 0, 0) }));
        p.Runs.Add(new Run(" con  dos espacios,\ttab y\nsalto. Ñandú €", RunFormat.Default with { Font = "Arial", SizePt = 12 }));
        doc.Paragraphs.Add(p);
        doc.Paragraphs.Add(new Paragraph("Uno") { List = ListKind.Bullet });
        doc.Paragraphs.Add(new Paragraph("Uno-a") { List = ListKind.Bullet, ListLevel = 1 });
        doc.Paragraphs.Add(new Paragraph("Dos") { List = ListKind.Bullet });
        doc.Paragraphs.Add(new Paragraph("Paso 1") { List = ListKind.Number });
        doc.Paragraphs.Add(new Paragraph("Paso 2") { List = ListKind.Number });
        doc.Paragraphs.Add(new Paragraph("Centrado subrayado", RunFormat.Default with { Underline = true, Strike = true, Highlight = new RgbColor(255, 255, 0) })
            { Alignment = TextAlignment.Center, PageBreakBefore = true, SpaceBeforePt = 12, LineSpacing = 1.5 });
        doc.Paragraphs.Add(new Paragraph());
        doc.Paragraphs.Add(new Paragraph("Final") { HeadingLevel = 3 });
        return doc;
    }

    private static void AssertSameContent(TextDocument expected, TextDocument actual)
    {
        Assert.Equal(expected.Paragraphs.Count, actual.Paragraphs.Count);
        for (int i = 0; i < expected.Paragraphs.Count; i++)
        {
            var e = expected.Paragraphs[i];
            var a = actual.Paragraphs[i];
            Assert.Equal(e.Text, a.Text);
            Assert.Equal(e.HeadingLevel, a.HeadingLevel);
            Assert.Equal(e.Alignment, a.Alignment);
            Assert.Equal(e.List, a.List);
            Assert.Equal(e.ListLevel, a.ListLevel);
            Assert.Equal(e.PageBreakBefore, a.PageBreakBefore);
            Assert.Equal(e.SpaceBeforePt, a.SpaceBeforePt, 1);
            Assert.Equal(e.LineSpacing, a.LineSpacing, 2);
            if (e.List == ListKind.None) Assert.Equal(e.FirstLineIndentPt, a.FirstLineIndentPt, 1);
        }
        // Formato de caracteres del párrafo 2.
        var runs = actual.Paragraphs[1].Runs;
        Assert.Contains(runs, r => r.Text == "negrita" && r.Format.Bold && !r.Format.Italic);
        Assert.Contains(runs, r => r.Text == "cursiva roja" && r.Format.Italic && r.Format.Color == new RgbColor(200, 0, 0));
        Assert.Contains(runs, r => r.Text.StartsWith(" con") && r.Format.Font == "Arial" && r.Format.SizePt == 12);
        var last = actual.Paragraphs[7].Runs.Single();
        Assert.True(last.Format.Underline && last.Format.Strike);
        Assert.Equal(new RgbColor(255, 255, 0), last.Format.Highlight);
        Assert.True(actual.Paragraphs[0].Runs[0].Format.Bold);
    }

    [Fact]
    public void DocxRoundTrip()
    {
        var doc = Sample();
        using var ms = new MemoryStream();
        DocxFormat.Write(doc, ms);
        ms.Position = 0;
        AssertSameContent(doc, DocxFormat.Read(ms));
    }

    [Fact]
    public void OdtRoundTrip()
    {
        var doc = Sample();
        using var ms = new MemoryStream();
        OdtFormat.Write(doc, ms);
        ms.Position = 0;
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: true))
        {
            Assert.Equal("mimetype", zip.Entries[0].FullName);
            Assert.Equal(zip.Entries[0].Length, zip.Entries[0].CompressedLength);
        }
        ms.Position = 0;
        AssertSameContent(doc, OdtFormat.Read(ms));
    }

    [Fact]
    public void DocxWritesSeparateNumberingPerList()
    {
        var doc = new TextDocument();
        doc.Paragraphs.Add(new Paragraph("a") { List = ListKind.Number });
        doc.Paragraphs.Add(new Paragraph("b") { List = ListKind.Number });
        doc.Paragraphs.Add(new Paragraph("texto"));
        doc.Paragraphs.Add(new Paragraph("c") { List = ListKind.Number });
        using var ms = new MemoryStream();
        DocxFormat.Write(doc, ms);
        ms.Position = 0;
        using var zip = new ZipArchive(ms);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var xml = XDocument.Load(zip.GetEntry("word/document.xml")!.Open());
        var ids = xml.Descendants(w + "numId").Select(e => (string)e.Attribute(w + "val")!).ToList();
        Assert.Equal(["1", "1", "2"], ids);
    }

    [Fact]
    public void DocxReadsStylesAndFields()
    {
        // Documento escrito "a mano" como lo haría Word: estilo con nombre localizado, campo, tabla.
        const string body = """
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
              <w:p><w:pPr><w:pStyle w:val="Ttulo2"/></w:pPr><w:r><w:t>Capítulo</w:t></w:r></w:p>
              <w:p><w:r><w:t xml:space="preserve">Página </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
                <w:r><w:br w:type="page"/></w:r></w:p>
              <w:tbl><w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
              <w:p><w:del><w:r><w:delText>borrado</w:delText></w:r></w:del><w:ins><w:r><w:t>nuevo</w:t></w:r></w:ins></w:p>
            </w:body></w:document>
            """;
        const string styles = """
            <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Ttulo2"><w:name w:val="heading 2"/><w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>
            </w:styles>
            """;
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string content)
            {
                using var w = new StreamWriter(zip.CreateEntry(name).Open());
                w.Write(content);
            }
            Add("word/document.xml", body);
            Add("word/styles.xml", styles);
        }
        ms.Position = 0;
        var doc = DocxFormat.Read(ms);
        Assert.Equal(2, doc.Paragraphs[0].HeadingLevel);
        Assert.Equal(new RgbColor(0x2F, 0x54, 0x96), doc.Paragraphs[0].Runs[0].Format.Color);
        Assert.Equal("Página 3", doc.Paragraphs[1].Text);
        Assert.Equal("A1\tB1", doc.Paragraphs[2].Text);
        Assert.True(doc.Paragraphs[2].PageBreakBefore);
        Assert.Equal("nuevo", doc.Paragraphs[3].Text);
        Assert.Contains(LostFeature.Tables, doc.LostFeatures);
    }

    [Fact]
    public void OdtCollapsesWhitespaceLikeLibreOffice()
    {
        const string content = """
            <office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
              xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>
              <text:p>  Hola
                 mundo<text:s text:c="2"/>fin </text:p>
              <text:list><text:list-item><text:p>item</text:p></text:list-item></text:list>
            </office:text></office:body></office:document-content>
            """;
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        using (var w = new StreamWriter(zip.CreateEntry("content.xml").Open())) w.Write(content);
        ms.Position = 0;
        var doc = OdtFormat.Read(ms);
        Assert.Equal("Hola mundo  fin", doc.Paragraphs[0].Text);
        Assert.Equal(ListKind.Bullet, doc.Paragraphs[1].List);
    }

    [Fact]
    public void DocControlCharactersBecomeParagraphs()
    {
        var text = "Título\rLínea\u000Bpartida\r\u0013 PAGE \u00145\u0015 de 9\r\u000CTras salto\rA\u0007B\u0007\u0007\r";
        var doc = DocBinaryFormat.BuildDocument(text);
        Assert.Equal(["Título", "Línea\npartida", "5 de 9", "Tras salto", "A\tB"], doc.Paragraphs.Select(p => p.Text));
        Assert.True(doc.Paragraphs[3].PageBreakBefore);
        Assert.Contains(LostFeature.Tables, doc.LostFeatures);
    }

    [Fact]
    public void ReadsRealWord97File()
    {
        // Documento .doc real que trae Windows (si existe en este equipo).
        var path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "MSDRM", "MsoIrmProtector.doc");
        if (!File.Exists(path)) return;
        Assert.Equal(DocFormat.Doc, DocumentFile.DetectFormat(path));
        var doc = DocumentFile.Read(path, DocFormat.Doc);
        Assert.True(doc.Paragraphs.Count > 0);
        Assert.False(string.IsNullOrWhiteSpace(doc.PlainText));
        Assert.DoesNotContain('\u0013', doc.PlainText);
    }

    [Fact]
    public void FilesRoundTripThroughDisk()
    {
        var dir = Path.Combine(Path.GetTempPath(), "simpleDocsTests_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var doc = Sample();
            foreach (var (ext, fmt) in new[] { (".docx", DocFormat.Docx), (".odt", DocFormat.Odt) })
            {
                var path = Path.Combine(dir, "doc" + ext);
                DocumentFile.Write(doc, path, fmt);
                Assert.Equal(fmt, DocumentFile.DetectFormat(path));
                AssertSameContent(doc, DocumentFile.Read(path, fmt));
            }
            var txt = Path.Combine(dir, "doc.txt");
            DocumentFile.Write(doc, txt, DocFormat.Txt);
            Assert.Equal(doc.PlainText.Replace("\n", "\r\n"), File.ReadAllText(txt));
        }
        finally { Directory.Delete(dir, true); }
    }

    [Theory]
    [InlineData("hola  mundo\n otra", 3)]
    [InlineData("", 0)]
    [InlineData("  una ", 1)]
    public void CountsWords(string text, int expected) => Assert.Equal(expected, TextDocument.CountWords(text));
}
