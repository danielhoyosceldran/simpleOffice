using System.IO.Compression;
using System.Xml.Linq;
using SimpleDocs.Core;
using SimpleDocs.Core.Formats;

namespace SimpleDocs.Tests;

public class ImageTests
{
    /// <summary>PNG válido de 4×2 píxeles.</summary>
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAAASFvFNAAAAEklEQVR4nGP4z8DwHwyBNAMDAE/6Bfvzm2LUAAAAAElFTkSuQmCC");

    /// <summary>JPEG mínimo: solo las cabeceras que hacen falta para el tamaño (3×5).</summary>
    private static readonly byte[] Jpeg =
    [
        0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00,
        0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x00, 0x05, 0x00, 0x03, 0x01, 0x01, 0x11, 0x00, 0xFF, 0xD9,
    ];

    private static TextDocument WithImages()
    {
        var doc = new TextDocument();
        var p = new Paragraph();
        p.Runs.Add(new Run("Antes "));
        p.Runs.Add(Run.ForImage(new InlineImage(Png, ImageFormat.Png, 120, 60)));
        p.Runs.Add(new Run(" en medio "));
        p.Runs.Add(Run.ForImage(new InlineImage(Jpeg, ImageFormat.Jpeg, 30, 50)));
        doc.Paragraphs.Add(p);
        var centered = new Paragraph { Alignment = TextAlignment.Center };
        centered.Runs.Add(Run.ForImage(new InlineImage(Png, ImageFormat.Png, 200, 100)));
        doc.Paragraphs.Add(centered);
        doc.Paragraphs.Add(new Paragraph("Después"));
        return doc;
    }

    private static void AssertSameImages(TextDocument expected, TextDocument actual)
    {
        Assert.Equal(expected.Paragraphs.Count, actual.Paragraphs.Count);
        for (int i = 0; i < expected.Paragraphs.Count; i++)
        {
            var e = expected.Paragraphs[i];
            var a = actual.Paragraphs[i];
            Assert.Equal(e.Text, a.Text);
            Assert.Equal(e.Alignment, a.Alignment);
            var ei = e.Runs.Where(r => r.Image is not null).Select(r => r.Image!).ToList();
            var ai = a.Runs.Where(r => r.Image is not null).Select(r => r.Image!).ToList();
            Assert.Equal(ei.Count, ai.Count);
            for (int k = 0; k < ei.Count; k++)
            {
                Assert.Equal(ei[k].Format, ai[k].Format);
                Assert.Equal(ei[k].Data, ai[k].Data);
                Assert.Equal(ei[k].WidthPt, ai[k].WidthPt, 1);
                Assert.Equal(ei[k].HeightPt, ai[k].HeightPt, 1);
            }
        }
        Assert.Empty(actual.LostFeatures);
    }

    [Fact]
    public void DocxRoundTripKeepsImages()
    {
        var doc = WithImages();
        using var ms = new MemoryStream();
        DocxFormat.Write(doc, ms);
        ms.Position = 0;
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: true))
        {
            Assert.NotNull(zip.GetEntry("word/media/image1.png"));
            Assert.NotNull(zip.GetEntry("word/media/image2.jpeg"));
            var types = XDocument.Load(zip.GetEntry("[Content_Types].xml")!.Open()).ToString();
            Assert.Contains("image/png", types);
            Assert.Contains("image/jpeg", types);
        }
        ms.Position = 0;
        AssertSameImages(doc, DocxFormat.Read(ms));
    }

    [Fact]
    public void OdtRoundTripKeepsImages()
    {
        var doc = WithImages();
        using var ms = new MemoryStream();
        OdtFormat.Write(doc, ms);
        ms.Position = 0;
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: true))
        {
            Assert.Equal("mimetype", zip.Entries[0].FullName);
            Assert.NotNull(zip.GetEntry("Pictures/image1.png"));
            var manifest = XDocument.Load(zip.GetEntry("META-INF/manifest.xml")!.Open()).ToString();
            Assert.Contains("Pictures/image2.jpeg", manifest);
        }
        ms.Position = 0;
        AssertSameImages(doc, OdtFormat.Read(ms));
    }

    [Fact]
    public void TextExportDropsImages()
    {
        var doc = WithImages();
        Assert.Equal("Antes  en medio \n\nDespués", doc.PlainText);
        Assert.Equal(3, TextDocument.CountWords(doc.Paragraphs[0].Text));
    }

    [Fact]
    public void ImageRunsAreNotMerged()
    {
        var p = new Paragraph();
        var img = new InlineImage(Png, ImageFormat.Png, 10, 5);
        p.Runs.Add(Run.ForImage(img));
        p.Runs.Add(Run.ForImage(img));
        p.Runs.Add(new Run("a"));
        p.Runs.Add(new Run("b"));
        p.Normalize();
        Assert.Equal(3, p.Runs.Count);
        Assert.Equal("ab", p.Runs[2].Text);
    }

    [Fact]
    public void DetectsFormatsAndPixelSizes()
    {
        Assert.Equal(ImageFormat.Png, Images.Detect(Png));
        Assert.Equal(ImageFormat.Jpeg, Images.Detect(Jpeg));
        Assert.Null(Images.Detect("hola"u8));
        Assert.True(Images.TryGetPixelSize(Png, out var w, out var h));
        Assert.Equal((4, 2), (w, h));
        Assert.True(Images.TryGetPixelSize(Jpeg, out w, out h));
        Assert.Equal((3, 5), (w, h));
    }

    [Fact]
    public void FromBytesUsesNaturalSizeAndFitsThePage()
    {
        var small = InlineImage.FromBytes(Png)!;
        Assert.Equal((3.0, 1.5), (small.WidthPt, small.HeightPt));   // 4×2 px a 96 ppp
        var big = InlineImage.FromBytes(Png, 1000, 500)!;
        Assert.Equal(TextDocument.ContentWidthPt, big.WidthPt, 2);
        Assert.Equal(TextDocument.ContentWidthPt / 2, big.HeightPt, 2);
        Assert.Null(InlineImage.FromBytes([1, 2, 3, 4]));
        Assert.Equal(40, new InlineImage(Png, ImageFormat.Png, 80, 20).WithWidth(160).HeightPt);
    }

    [Fact]
    public void RtfPictureRoundTrip()
    {
        var png = new InlineImage(Png, ImageFormat.Png, 112.5, 56.25);
        var jpeg = new InlineImage(Jpeg, ImageFormat.Jpeg, 30, 50);
        var rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}\pard A" + Inner(RtfPictures.Build(png)!) + " B " + Inner(RtfPictures.Build(jpeg)!) + @"\par}";
        var images = RtfPictures.Extract(rtf);
        Assert.Equal(2, images.Count);
        Assert.Equal(png, images[0]! with { Data = Png });
        Assert.Equal(Png, images[0]!.Data);
        Assert.Equal(ImageFormat.Jpeg, images[1]!.Format);
        Assert.Equal(Jpeg, images[1]!.Data);
        Assert.Equal((30.0, 50.0), (images[1]!.WidthPt, images[1]!.HeightPt));

        static string Inner(string fragment) => fragment[@"{\rtf1".Length..^1];   // quita {\rtf1 … }
    }

    [Fact]
    public void RtfExtractReadsWhatTheEditorWrites()
    {
        // Así escribe el editor (RichEdit) una imagen: propiedades en un grupo interno, escala y tamaño en twips.
        var hex = Convert.ToHexString(Png).ToLowerInvariant();
        var rtf = @"{\rtf1\fbidis\ansi\deff0{\fonttbl{\f0\fnil Segoe UI;}}\pard\f0\fs22 A{\pict{\*\picprop{\sp{\sn wzDescription}{\sv foto}}}"
                  + @"\pngblip\picw3969\pich1984\picwgoal2250\pichgoal1125\picscalex50\picscaley200\picascent1588" + "\r\n"
                  + hex[..20] + "\r\n" + hex[20..] + @"}B"
                  // Word añade una copia en formato antiguo dentro de \nonshppict: no es otra imagen.
                  + @"{\*\shppict{\pict\jpegblip\picwgoal600\pichgoal1000 " + Convert.ToHexString(Jpeg) + @"}}"
                  + @"{\nonshppict{\pict\wmetafile8\picw100\pich100 0100090000}}\par}";
        var images = RtfPictures.Extract(rtf);
        Assert.Equal(2, images.Count);
        Assert.Equal(Png, images[0]!.Data);
        Assert.Equal(56.25, images[0]!.WidthPt, 2);   // 2250 twips × 50 %
        Assert.Equal(112.5, images[0]!.HeightPt, 2);  // 1125 twips × 200 %
        Assert.Equal(ImageFormat.Jpeg, images[1]!.Format);
        Assert.Equal((30.0, 50.0), (images[1]!.WidthPt, images[1]!.HeightPt));
    }

    [Fact]
    public void RtfBitmapBecomesBmp()
    {
        // BMP de 1×1 a 24 bits: cabecera de archivo (14) + BITMAPINFOHEADER (40) + una fila de 4 bytes.
        var bmp = new byte[58];
        bmp[0] = (byte)'B'; bmp[1] = (byte)'M';
        BitConverter.GetBytes(58).CopyTo(bmp, 2);
        BitConverter.GetBytes(54).CopyTo(bmp, 10);
        BitConverter.GetBytes(40).CopyTo(bmp, 14);
        BitConverter.GetBytes(1).CopyTo(bmp, 18);
        BitConverter.GetBytes(1).CopyTo(bmp, 22);
        BitConverter.GetBytes((short)1).CopyTo(bmp, 26);
        BitConverter.GetBytes((short)24).CopyTo(bmp, 28);
        bmp[54] = 0xFF;
        var image = new InlineImage(bmp, ImageFormat.Bmp, 20, 20);
        var back = RtfPictures.Extract(RtfPictures.Build(image)!).Single()!;
        Assert.Equal(ImageFormat.Bmp, back.Format);
        Assert.Equal(bmp, back.Data);
        Assert.Null(RtfPictures.Build(image with { Format = ImageFormat.Gif }));
    }

    [Fact]
    public void DocxReadsWordPicturesAnchorsVmlAndShapes()
    {
        const string body = """
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                xmlns:v="urn:schemas-microsoft-com:vml"
                xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>
              <w:p><w:r><w:t xml:space="preserve">Foto: </w:t><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/>
                <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
              </wp:inline></w:drawing><w:t xml:space="preserve"> fin</w:t></w:r></w:p>
              <w:p><w:r><w:drawing><wp:anchor><wp:extent cx="254000" cy="254000"/>
                <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
              </wp:anchor></w:drawing></w:r></w:p>
              <w:p><w:r><w:pict><v:shape style="width:1in;height:36pt"><v:imagedata r:id="rId9"/></v:shape></w:pict></w:r></w:p>
              <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1" cy="1"/>
                <a:graphic><a:graphicData/></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback>
              </mc:AlternateContent></w:r></w:p>
            </w:body></w:document>
            """;
        const string rels = """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/foto.png"/>
              <Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../word/media/otra.jpg"/>
            </Relationships>
            """;
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, byte[] content)
            {
                using var s = zip.CreateEntry(name).Open();
                s.Write(content);
            }
            Add("word/document.xml", System.Text.Encoding.UTF8.GetBytes(body));
            Add("word/_rels/document.xml.rels", System.Text.Encoding.UTF8.GetBytes(rels));
            Add("word/media/foto.png", Png);
            Add("word/media/otra.jpg", Jpeg);
        }
        ms.Position = 0;
        var doc = DocxFormat.Read(ms);

        var first = doc.Paragraphs[0].Runs;
        Assert.Equal(3, first.Count);
        Assert.Equal("Foto: ", first[0].Text);
        Assert.Equal((100.0, 50.0), (first[1].Image!.WidthPt, first[1].Image!.HeightPt));
        Assert.Equal(" fin", first[2].Text);

        Assert.Equal(ImageFormat.Jpeg, doc.Paragraphs[1].Runs.Single().Image!.Format);
        Assert.Contains(LostFeature.ImageLayout, doc.LostFeatures);

        var vml = doc.Paragraphs[2].Runs.Single().Image!;
        Assert.Equal((72.0, 36.0), (vml.WidthPt, vml.HeightPt));

        // Forma sin imagen: marcador y aviso.
        Assert.Equal("[image]", doc.Paragraphs[3].Text);
        Assert.Contains(LostFeature.Drawings, doc.LostFeatures);
    }

    [Fact]
    public void OdtReadsLibreOfficeFrames()
    {
        const string content = """
            <office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
              xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
              xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
              xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
              xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:text>
              <text:p>Uno <draw:frame text:anchor-type="as-char" svg:width="2.54cm" svg:height="1.27cm">
                <draw:image xlink:href="Pictures/a.png"/></draw:frame> dos</text:p>
              <text:p><draw:frame text:anchor-type="paragraph" svg:width="1in" svg:height="1in">
                <draw:image><office:binary-data>BINARY</office:binary-data></draw:image></draw:frame></text:p>
              <text:p><draw:frame svg:width="1in" svg:height="1in"><draw:text-box><text:p>caja</text:p></draw:text-box></draw:frame></text:p>
            </office:text></office:body></office:document-content>
            """;
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (var w = new StreamWriter(zip.CreateEntry("content.xml").Open()))
                w.Write(content.Replace("BINARY", Convert.ToBase64String(Jpeg)));
            using var s = zip.CreateEntry("Pictures/a.png").Open();
            s.Write(Png);
        }
        ms.Position = 0;
        var doc = OdtFormat.Read(ms);

        var runs = doc.Paragraphs[0].Runs;
        Assert.Equal("Uno ", runs[0].Text);
        Assert.Equal((72.0, 36.0), (runs[1].Image!.WidthPt, runs[1].Image!.HeightPt));
        Assert.Equal(" dos", runs[2].Text);
        Assert.Equal(ImageFormat.Jpeg, doc.Paragraphs[1].Runs.Single().Image!.Format);
        Assert.Contains(LostFeature.ImageLayout, doc.LostFeatures);
        Assert.Equal("[image]", doc.Paragraphs[2].Text);
        Assert.Contains(LostFeature.Drawings, doc.LostFeatures);
    }
}
