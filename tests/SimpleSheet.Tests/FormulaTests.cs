using System.Globalization;
using SimpleSheet.Core;

namespace SimpleSheet.Tests;

public class FormulaTests
{
    private static (Workbook wb, Sheet s) NewBook()
    {
        var wb = new Workbook(CultureInfo.GetCultureInfo("en-GB"));
        var s = wb.AddSheet("Sheet1");
        return (wb, s);
    }

    private static void Set(Workbook wb, Sheet s, string a1, string value)
    {
        CellAddress.TryParse(a1, out var a);
        wb.SetInput(s, a.Row, a.Col, value);
    }

    private static CellValue Get(Workbook wb, Sheet s, string a1)
    {
        CellAddress.TryParse(a1, out var a);
        return wb.GetValue(s, a.Row, a.Col);
    }

    [Theory]
    [InlineData("1+2*3", 7)]
    [InlineData("(1+2)*3", 9)]
    [InlineData("2^3^2", 64)]
    [InlineData("-2^2", 4)]
    [InlineData("10%", 0.1)]
    [InlineData("ROUND(2.675, 2)", 2.68)]
    [InlineData("ROUND(1234.5, -2)", 1200)]
    [InlineData("ROUNDDOWN(-1.99, 0)", -1)]
    [InlineData("ROUNDUP(1.01, 0)", 2)]
    [InlineData("MOD(-3, 2)", 1)]
    [InlineData("POWER(2, 10)", 1024)]
    [InlineData("INT(-1.5)", -2)]
    [InlineData("LEN(\"hola\")", 4)]
    public void Arithmetic(string formula, double expected)
    {
        var (wb, s) = NewBook();
        var v = wb.Evaluate(s, formula);
        Assert.True(v.IsNumber, v.ToString());
        Assert.Equal(expected, v.Number, 9);
    }

    [Fact]
    public void ReferencesAndAggregates()
    {
        var (wb, s) = NewBook();
        Set(wb, s, "A1", "10");
        Set(wb, s, "A2", "20");
        Set(wb, s, "A3", "texto");
        Set(wb, s, "A4", "30");
        Set(wb, s, "B1", "=SUM(A1:A4)");
        Set(wb, s, "B2", "=AVERAGE(A:A)");
        Set(wb, s, "B3", "=MAX(A1:A4)-MIN(A1:A4)");
        Set(wb, s, "B4", "=COUNT(A1:A4)&\"/\"&COUNTA(A1:A4)");
        Set(wb, s, "B5", "=$A$1*2");

        Assert.Equal(60, Get(wb, s, "B1").Number);
        Assert.Equal(20, Get(wb, s, "B2").Number);
        Assert.Equal(20, Get(wb, s, "B3").Number);
        Assert.Equal("3/4", Get(wb, s, "B4").Text);
        Assert.Equal(20, Get(wb, s, "B5").Number);

        Set(wb, s, "A1", "100");
        Assert.Equal(150, Get(wb, s, "B1").Number);
    }

    [Fact]
    public void ErrorsAndCycles()
    {
        var (wb, s) = NewBook();
        Set(wb, s, "A1", "=1/0");
        Set(wb, s, "A2", "=A3");
        Set(wb, s, "A3", "=A2");
        Set(wb, s, "A4", "=IFERROR(A1, \"mal\")");
        Set(wb, s, "A5", "=NOEXISTE(1)");
        Set(wb, s, "A6", "=1+");
        Set(wb, s, "A7", "=\"a\"+1");

        Assert.Equal(ErrorCodes.Div0, Get(wb, s, "A1").Text);
        Assert.Equal(ErrorCodes.Cycle, Get(wb, s, "A2").Text);
        Assert.Equal("mal", Get(wb, s, "A4").Text);
        Assert.Equal(ErrorCodes.Name, Get(wb, s, "A5").Text);
        Assert.Equal(ErrorCodes.Syntax, Get(wb, s, "A6").Text);
        Assert.Equal(ErrorCodes.Value, Get(wb, s, "A7").Text);
    }

    [Fact]
    public void LongDependencyChainDoesNotOverflow()
    {
        var (wb, s) = NewBook();
        s.SetRaw(0, 0, "1");
        for (int r = 1; r < 20000; r++) s.SetRaw(r, 0, $"=A{r}+1");
        wb.Invalidate();
        Assert.Equal(20000, wb.GetValue(s, 19999, 0).Number);
    }

    [Fact]
    public void LogicalAndText()
    {
        var (wb, s) = NewBook();
        Assert.Equal("sí", wb.Evaluate(s, "IF(AND(1>0, OR(FALSE, 2=2)), \"sí\", \"no\")").Text);
        Assert.True(wb.Evaluate(s, "\"ABC\"=\"abc\"").Boolean);
        Assert.Equal("hola mundo", wb.Evaluate(s, "LOWER(TRIM(\"  HOLA   MUNDO \"))").Text);
        Assert.Equal("ell", wb.Evaluate(s, "MID(\"hello\", 2, 3)").Text);
        Assert.Equal("he", wb.Evaluate(s, "LEFT(\"hello\", 2)").Text);
        Assert.Equal("lo", wb.Evaluate(s, "RIGHT(\"hello\"; 2)").Text);
        Assert.Equal("a1b", wb.Evaluate(s, "CONCAT(\"a\", 1, \"b\")").Text);
        Assert.Equal(0, wb.Evaluate(s, "IF(FALSE,1,)").Number);
    }

    [Fact]
    public void ConditionalsAndLookups()
    {
        var (wb, s) = NewBook();
        string[] names = ["ana", "luis", "eva", "luis"];
        double[] amounts = [10, 20, 30, 40];
        for (int i = 0; i < names.Length; i++)
        {
            s.SetRaw(i, 0, names[i]);
            s.SetRaw(i, 1, amounts[i].ToString(CultureInfo.InvariantCulture));
        }
        wb.Invalidate();
        Assert.Equal(60, wb.Evaluate(s, "SUMIF(A1:A4, \"luis\", B1:B4)").Number);
        Assert.Equal(3, wb.Evaluate(s, "COUNTIF(B1:B4, \">15\")").Number);
        Assert.Equal(2, wb.Evaluate(s, "COUNTIF(A1:A4, \"*u*\")").Number);
        Assert.Equal(20, wb.Evaluate(s, "AVERAGEIF(B1:B4, \"<=30\", B1:B4)").Number);
        Assert.Equal(2, wb.Evaluate(s, "COUNTIF(A1:A4, \"luis\")").Number);
        Assert.Equal(30, wb.Evaluate(s, "VLOOKUP(\"eva\", A1:B4, 2, FALSE)").Number);
        Assert.Equal(ErrorCodes.NA, wb.Evaluate(s, "VLOOKUP(\"zoe\", A1:B4, 2, FALSE)").Text);
        Assert.Equal(20, wb.Evaluate(s, "VLOOKUP(25, B1:B4, 1)").Number);
        Assert.Equal(3, wb.Evaluate(s, "MATCH(\"eva\", A1:A4, 0)").Number);
        Assert.Equal(40, wb.Evaluate(s, "INDEX(B1:B4, 4)").Number);
        Assert.Equal(100, wb.Evaluate(s, "SUM(INDEX(A1:B4, 0, 2))").Number);
    }

    [Fact]
    public void CrossSheetReferences()
    {
        var (wb, s) = NewBook();
        var other = wb.AddSheet("Datos 2024");
        other.SetRaw(0, 0, "5");
        wb.Invalidate();
        Assert.Equal(10, wb.Evaluate(s, "'Datos 2024'!A1*2").Number);
        Assert.Equal(ErrorCodes.Ref, wb.Evaluate(s, "Nada!A1").Text);
    }

    [Fact]
    public void DisplayFormatting()
    {
        var (wb, s) = NewBook();
        Set(wb, s, "A1", "0.1");
        Set(wb, s, "A2", "0.2");
        Set(wb, s, "A3", "=A1+A2");
        Assert.Equal("0.3", wb.GetDisplayText(s, 2, 0));
        Assert.Equal(CellAlignment.Right, wb.GetDisplay(s, 2, 0).Alignment);

        s.NumberFormats[new CellAddress(0, 0)] = "0.00%";
        Assert.Equal("10.00%", wb.GetDisplayText(s, 0, 0));
        s.NumberFormats[new CellAddress(1, 0)] = "#,##0.00 [$€-x-euro1]";
        Assert.Equal("0.20 €", wb.GetDisplayText(s, 1, 0));
    }

    [Fact]
    public void DateInputIsStoredAsSerial()
    {
        var (wb, s) = NewBook();
        Set(wb, s, "A1", "21/12/2026");
        var v = wb.GetValue(s, 0, 0);
        Assert.True(v.IsNumber);
        Assert.Equal(new DateTime(2026, 12, 21).ToOADate(), v.Number);
        Assert.Equal("21/12/2026", wb.GetDisplayText(s, 0, 0));
        Assert.Equal("21/12/2026", wb.GetEditText(s, 0, 0));
        Set(wb, s, "A2", "=A1+1");
        Assert.Equal(v.Number + 1, wb.GetValue(s, 1, 0).Number);
    }

    [Theory]
    [InlineData("yyyy-mm-dd", "2026-12-21")]
    [InlineData("d mmm yyyy", "21 Dec 2026")]
    [InlineData("hh:mm", "00:00")]
    public void DateFormats(string code, string expected)
    {
        var ci = CultureInfo.GetCultureInfo("en-GB");
        Assert.Equal(expected, NumberFormatter.Format(new DateTime(2026, 12, 21).ToOADate(), code, ci));
    }

    [Fact]
    public void AddressParsing()
    {
        Assert.Equal("A", CellAddress.ColumnName(0));
        Assert.Equal("Z", CellAddress.ColumnName(25));
        Assert.Equal("AA", CellAddress.ColumnName(26));
        Assert.Equal("XFD", CellAddress.ColumnName(16383));
        Assert.True(CellAddress.TryParse("$b$12", out var a));
        Assert.Equal(new CellAddress(11, 1), a);
        Assert.False(CellAddress.TryParse("12", out _));
    }
}

public class SortTests
{
    [Fact]
    public void SortsRows()
    {
        var wb = new Workbook(CultureInfo.GetCultureInfo("en-GB"));
        var s = wb.AddSheet("S");
        string?[][] data = [["nombre", "n"], ["c", "3"], ["a", "10"], [null, "1"], ["b", "2"]];
        foreach (var row in data) s.AddRow(row);
        s.NumberFormats[new CellAddress(2, 1)] = "0.00";
        wb.Invalidate();

        wb.SortRows(s, 1, 4, 0, ascending: true);
        Assert.Equal(["a", "b", "c", null], Enumerable.Range(1, 4).Select(r => s.GetRaw(r, 0)));
        Assert.Equal("10.00", wb.GetDisplayText(s, 1, 1));
        Assert.Equal("nombre", s.GetRaw(0, 0));

        wb.SortRows(s, 1, 4, 1, ascending: false);
        Assert.Equal(["10", "3", "2", "1"], Enumerable.Range(1, 4).Select(r => s.GetRaw(r, 1)));
        Assert.True(s.AllDirty);
    }

    [Fact]
    public void InverseOrderRestores()
    {
        var wb = new Workbook(CultureInfo.InvariantCulture);
        var s = wb.AddSheet("S");
        foreach (var v in new[] { "3", "1", "2" }) s.AddRow([v]);
        var order = wb.SortRows(s, 0, 2, 0, true);
        wb.ApplyRowOrder(s, 0, Workbook.InverseOrder(0, order));
        Assert.Equal(["3", "1", "2"], Enumerable.Range(0, 3).Select(r => s.GetRaw(r, 0)));
    }
}
