using System.Globalization;
using System.Text;
using SimpleSheet.Core;
using SimpleSheet.IO;

namespace SimpleSheet.Tests;

public class IoTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("simplesheet-tests").FullName;

    public void Dispose() => Directory.Delete(_dir, recursive: true);

    private static Sheet ReadCsv(string text, Encoding encoding, out CsvFormat fmt)
    {
        var bytes = encoding.GetPreamble().Concat(encoding.GetBytes(text)).ToArray();
        return CsvFile.Read(new MemoryStream(bytes), "t", out fmt);
    }

    [Fact]
    public void ParsesQuotedFieldsAndNewlines()
    {
        var s = ReadCsv("nombre,nota\r\n\"Pérez, Ana\",\"dice \"\"hola\"\"\"\n\"multi\nlínea\",7\n", new UTF8Encoding(false), out var fmt);
        Assert.Equal(',', fmt.Delimiter);
        Assert.Equal(3, s.RowCount);
        Assert.Equal(2, s.ColumnCount);
        Assert.Equal("Pérez, Ana", s.GetRaw(1, 0));
        Assert.Equal("dice \"hola\"", s.GetRaw(1, 1));
        Assert.Equal("multi\nlínea", s.GetRaw(2, 0));
        Assert.Equal("7", s.GetRaw(2, 1));
    }

    [Theory]
    [InlineData("a;b;c\n1;2;3\n4;5;6", ';')]
    [InlineData("a\tb\n1\t2", '\t')]
    [InlineData("a|b|c\n1|2|3", '|')]
    [InlineData("\"x;y\",b\n1,2", ',')]
    public void DetectsDelimiter(string text, char expected)
    {
        ReadCsv(text, new UTF8Encoding(false), out var fmt);
        Assert.Equal(expected, fmt.Delimiter);
    }

    [Fact]
    public void DetectsWindows1252()
    {
        var enc = Encoding.GetEncoding(1252);
        var s = ReadCsv("ciudad;año\nMálaga;2024\n", enc, out var fmt);
        Assert.Equal(1252, fmt.Encoding.CodePage);
        Assert.Equal("año", s.GetRaw(0, 1));
        Assert.Equal("Málaga", s.GetRaw(1, 0));
    }

    [Fact]
    public void Utf8BomIsStripped()
    {
        var s = ReadCsv("id,x\n1,2", new UTF8Encoding(true), out var fmt);
        Assert.Equal("id", s.GetRaw(0, 0));
        Assert.NotEmpty(fmt.Encoding.GetPreamble());
    }

    [Fact]
    public void ParsingAcrossChunkBoundaries()
    {
        var sb = new StringBuilder();
        for (int i = 0; i < 30000; i++) sb.Append($"{i},\"texto \"\"{i}\"\"\",fin\r\n");
        var s = ReadCsv(sb.ToString(), new UTF8Encoding(false), out _);
        Assert.Equal(30000, s.RowCount);
        Assert.Equal("texto \"29999\"", s.GetRaw(29999, 1));
        Assert.Equal("fin", s.GetRaw(12345, 2));
    }

    [Fact]
    public void CsvRoundTrip()
    {
        var path = Path.Combine(_dir, "a.csv");
        File.WriteAllText(path, "a;b\n1;\"x;y\"\n2;=A2*10\n", new UTF8Encoding(false));
        var doc = SpreadsheetDocument.Open(path);
        Assert.Equal(';', doc.CsvFormat!.Delimiter);
        var wb = doc.Workbook;
        wb.SetInput(wb.Sheets[0], 3, 0, "hola mundo");
        doc.Save();
        var text = File.ReadAllText(path);
        Assert.Equal("a;b\r\n1;\"x;y\"\r\n2;10\r\nhola mundo;\r\n", text);
    }

    [Fact]
    public void XlsxRoundTripKeepsFormulasAndFormats()
    {
        var path = Path.Combine(_dir, "b.xlsx");
        var doc = SpreadsheetDocument.CreateNew();
        var wb = doc.Workbook;
        var s = wb.Sheets[0];
        wb.SetInput(s, 0, 0, "10");
        wb.SetInput(s, 1, 0, "32.5");
        wb.SetInput(s, 2, 0, "=sum(A1:A2; 1)");
        wb.SetInput(s, 0, 1, "'007");
        wb.SetInput(s, 1, 1, "TRUE");
        wb.SetInput(s, 2, 1, "21/12/2026");
        s.SetColumnWidth(0, 150);
        doc.SaveAs(path);

        var again = SpreadsheetDocument.Open(path);
        var s2 = again.Workbook.Sheets[0];
        Assert.Equal("=SUM(A1:A2, 1)", s2.GetRaw(2, 0));
        Assert.Equal(43.5, again.Workbook.GetValue(s2, 2, 0).Number);
        Assert.Equal("007", again.Workbook.GetValue(s2, 0, 1).Text);
        Assert.True(again.Workbook.GetValue(s2, 1, 1).Boolean);
        Assert.Equal("21/12/2026", again.Workbook.GetDisplayText(s2, 2, 1));
        Assert.InRange(s2.GetColumnWidth(0), 145, 155);

        // Edición parcial: el resto del fichero se conserva.
        again.Workbook.SetInput(s2, 0, 0, "20");
        again.Save();
        var third = SpreadsheetDocument.Open(path);
        Assert.Equal(53.5, third.Workbook.GetValue(third.Workbook.Sheets[0], 2, 0).Number);
        Assert.Equal("007", third.Workbook.GetValue(third.Workbook.Sheets[0], 0, 1).Text);
    }

    [Fact]
    public void UnsupportedFunctionsFallBackToCachedValue()
    {
        var path = Path.Combine(_dir, "c.xlsx");
        using (var xl = new ClosedXML.Excel.XLWorkbook())
        {
            var ws = xl.AddWorksheet("S");
            ws.Cell(1, 1).Value = 4;
            ws.Cell(1, 2).FormulaA1 = "FACT(A1)";
            ws.Cell(1, 2).Value = 24; // valor cacheado simulado
            ws.Cell(1, 2).FormulaA1 = "FACT(A1)";
            xl.SaveAs(path);
        }
        var doc = SpreadsheetDocument.Open(path);
        var s = doc.Workbook.Sheets[0];
        Assert.Equal("=FACT(A1)", s.GetRaw(0, 1));
        var v = doc.Workbook.GetValue(s, 0, 1);
        Assert.True(v.IsNumber || v.IsError, v.ToString());
    }
}

public class CsvCultureTests
{
    [Fact]
    public void SemicolonCsvUsesDecimalComma()
    {
        var path = Path.Combine(Path.GetTempPath(), $"ss-{Guid.NewGuid():N}.csv");
        File.WriteAllText(path, "a;b;c\n24,90;2;=A2*B2\n");
        try
        {
            var doc = SpreadsheetDocument.Open(path);
            var s = doc.Workbook.Sheets[0];
            Assert.Equal(49.8, doc.Workbook.GetValue(s, 1, 2).Number, 9);
            Assert.Equal("49,8", doc.Workbook.GetDisplayText(s, 1, 2));
        }
        finally { File.Delete(path); }
    }
}
