using System.Text;
using System.Text.RegularExpressions;
using SimpleDocs.Core.Printing;

namespace SimpleDocs.Tests;

public class PrintingTests
{
    private static int CountPages(byte[] pdf) =>
        Regex.Matches(Encoding.Latin1.GetString(pdf), @"/Type\s*/Page(?!s)").Count;

    [Fact]
    public async Task ExportsPdfWithPageBreaks()
    {
        if (!OperatingSystem.IsWindows()) return;
        var path = Path.Combine(Path.GetTempPath(), $"simpleDocs_{Guid.NewGuid():N}.pdf");
        const string rtf = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Calibri;}}\fs24 Primera p\'e1gina con acentos\par\page Segunda p\'e1gina\par}";
        try
        {
            int pages;
            try { pages = await RtfPrinter.ExportPdfAsync(rtf, path, "test"); }
            catch (InvalidOperationException ex) when (ex.Message.Contains(RtfPrinter.PdfPrinterName)) { return; } // sin impresora PDF
            Assert.Equal(2, pages);
            Assert.Equal(RtfPrinter.LastPaginatedPages, RtfPrinter.LastRenderedPages);
            var bytes = await File.ReadAllBytesAsync(path);
            Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
            Assert.Equal(2, CountPages(bytes));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task HonorsPageBreakBeforeParagraphs()
    {
        if (!OperatingSystem.IsWindows()) return;
        // \\pagebb = «salto de página antes» (lo que guarda el editor), no un carácter de salto.
        const string rtf = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Calibri;}}\fs24 Uno\par Dos\par\pard\pagebb Tres\par\pard Cuatro\par\pard\pagebb Cinco\par}";
        var path = Path.Combine(Path.GetTempPath(), $"simpleDocs_{Guid.NewGuid():N}.pdf");
        try
        {
            int pages;
            try { pages = await RtfPrinter.ExportPdfAsync(rtf, path, "test"); }
            catch (InvalidOperationException ex) when (ex.Message.Contains(RtfPrinter.PdfPrinterName)) { return; }
            Assert.Equal(3, pages);
            Assert.Equal(3, RtfPrinter.LastPaginatedPages);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task LongDocumentFlowsOverSeveralPages()
    {
        if (!OperatingSystem.IsWindows()) return;
        var sb = new StringBuilder(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Calibri;}}\fs22 ");
        for (int i = 1; i <= 200; i++) sb.Append($@"P\'e1rrafo n\'famero {i} con algo de texto para ocupar sitio en la l\'ednea.\par ");
        sb.Append('}');
        var path = Path.Combine(Path.GetTempPath(), $"simpleDocs_{Guid.NewGuid():N}.pdf");
        try
        {
            int pages;
            try { pages = await RtfPrinter.ExportPdfAsync(sb.ToString(), path, "test"); }
            catch (InvalidOperationException ex) when (ex.Message.Contains(RtfPrinter.PdfPrinterName)) { return; }
            // 200 líneas de 11 pt en A4 con márgenes de 2,5 cm caben en unas 5 páginas.
            Assert.InRange(pages, 4, 7);
            // Las dos pasadas (contar y dibujar) tienen que coincidir: si no, se pierde o se repite texto.
            Assert.Equal(RtfPrinter.LastPaginatedPages, RtfPrinter.LastRenderedPages);
            Assert.Equal(pages, CountPages(await File.ReadAllBytesAsync(path)));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
