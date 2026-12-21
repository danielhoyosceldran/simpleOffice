using System.Globalization;
using System.Text;
using ClosedXML.Excel;
using SimpleSheet.Core;

namespace SimpleSheet.IO;

/// <summary>Lectura y escritura de XLSX con ClosedXML (no necesita Excel instalado).</summary>
public static class XlsxFile
{
    public static Workbook Read(string path, out XLWorkbook source)
    {
        byte[] bytes;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            bytes = new byte[fs.Length];
            fs.ReadExactly(bytes);
        }
        source = new XLWorkbook(new MemoryStream(bytes));
        return Read(source);
    }

    public static Workbook Read(XLWorkbook xl)
    {
        var wb = new Workbook();
        var culture = wb.Culture;
        foreach (var ws in xl.Worksheets)
        {
            var sheet = wb.AddSheet(ws.Name);
            foreach (var cell in ws.CellsUsed(XLCellsUsedOptions.Contents))
            {
                int r = cell.Address.RowNumber - 1, c = cell.Address.ColumnNumber - 1;
                var addr = new CellAddress(r, c);
                bool numeric;
                if (cell.HasFormula)
                {
                    sheet.SetRaw(r, c, "=" + cell.FormulaA1);
                    var cached = ToCellValue(cell.CachedValue);
                    sheet.FileCachedValues[addr] = cached;
                    numeric = true;
                }
                else
                {
                    var v = cell.Value;
                    sheet.SetRaw(r, c, ToRaw(v, culture));
                    numeric = v.IsNumber || v.IsDateTime || v.IsTimeSpan;
                }

                if (numeric)
                {
                    var nf = cell.Style.NumberFormat;
                    var code = string.IsNullOrEmpty(nf.Format) ? NumberFormatter.BuiltIn(nf.NumberFormatId, culture) : nf.Format;
                    if (!string.IsNullOrEmpty(code) && !code.Equals("General", StringComparison.OrdinalIgnoreCase))
                        sheet.NumberFormats[addr] = code;
                }
            }

            double defaultWidth = ws.ColumnWidth;
            for (int c = 1; c <= sheet.ColumnCount; c++)
            {
                var col = ws.Column(c);
                if (col.IsHidden) { sheet.ColumnWidths[c - 1] = 12; continue; }
                if (Math.Abs(col.Width - defaultWidth) > 0.01)
                    sheet.ColumnWidths[c - 1] = CharsToPixels(col.Width);
            }
        }
        wb.MarkSaved();
        return wb;
    }

    public static double CharsToPixels(double chars) => Math.Round(chars * 7 + 5);
    public static double PixelsToChars(double px) => Math.Max(0, (px - 5) / 7);

    private static string? ToRaw(XLCellValue v, CultureInfo culture)
    {
        switch (v.Type)
        {
            case XLDataType.Blank: return null;
            case XLDataType.Boolean: return v.GetBoolean() ? "TRUE" : "FALSE";
            case XLDataType.Number: return v.GetNumber().ToString("R", culture);
            case XLDataType.DateTime: return v.GetDateTime().ToOADate().ToString("R", culture);
            case XLDataType.TimeSpan: return v.GetTimeSpan().TotalDays.ToString("R", culture);
            case XLDataType.Error: return "'" + ErrorText(v.GetError());
            default:
            {
                var text = v.GetText();
                if (text.Length == 0) return null;
                // Que un texto que "parece" número o fórmula siga siendo texto.
                var parsed = ValueParser.ParseLiteral(text, culture);
                bool needsQuote = text[0] is '=' or '\'' || !parsed.IsText;
                return needsQuote ? "'" + text : text;
            }
        }
    }

    private static CellValue ToCellValue(XLCellValue v) => v.Type switch
    {
        XLDataType.Blank => CellValue.Blank,
        XLDataType.Boolean => CellValue.FromBool(v.GetBoolean()),
        XLDataType.Number => CellValue.FromNumber(v.GetNumber()),
        XLDataType.DateTime => CellValue.FromNumber(v.GetDateTime().ToOADate()),
        XLDataType.TimeSpan => CellValue.FromNumber(v.GetTimeSpan().TotalDays),
        XLDataType.Error => CellValue.Error(ErrorText(v.GetError())),
        _ => CellValue.FromText(v.GetText()),
    };

    private static string ErrorText(XLError e) => e switch
    {
        XLError.DivisionByZero => ErrorCodes.Div0,
        XLError.IncompatibleValue => ErrorCodes.Value,
        XLError.CellReference => ErrorCodes.Ref,
        XLError.NameNotRecognized => ErrorCodes.Name,
        XLError.NoValueAvailable => ErrorCodes.NA,
        XLError.NumberInvalid => ErrorCodes.Num,
        XLError.NullValue => ErrorCodes.Null,
        _ => ErrorCodes.Value,
    };

    /// <summary>Crea un XLWorkbook nuevo con todo el contenido del libro.</summary>
    public static XLWorkbook Create(Workbook wb)
    {
        var xl = new XLWorkbook();
        foreach (var sheet in wb.Sheets)
        {
            var ws = xl.AddWorksheet(SafeSheetName(sheet.Name, xl));
            for (int r = 0; r < sheet.RowCount; r++)
                for (int c = 0; c < sheet.ColumnCount; c++)
                {
                    var raw = sheet.GetRaw(r, c);
                    if (raw is not null) WriteCell(ws.Cell(r + 1, c + 1), sheet, r, c, raw, wb.Culture);
                }
            foreach (var (col, width) in sheet.ColumnWidths)
                ws.Column(col + 1).Width = PixelsToChars(width);
        }
        if (xl.Worksheets.Count == 0) xl.AddWorksheet(SimpleOffice.Localization.Loc.T("Sheet.NewSheetName", 1));
        return xl;
    }

    /// <summary>Aplica solo las celdas modificadas sobre el libro original (conserva estilos, gráficos, etc.).</summary>
    public static void ApplyChanges(Workbook wb, XLWorkbook xl)
    {
        for (int i = 0; i < wb.Sheets.Count; i++)
        {
            var sheet = wb.Sheets[i];
            IXLWorksheet ws;
            if (i < xl.Worksheets.Count)
            {
                ws = xl.Worksheet(i + 1);
                if (ws.Name != sheet.Name) ws.Name = SafeSheetName(sheet.Name, xl);
            }
            else ws = xl.AddWorksheet(SafeSheetName(sheet.Name, xl));

            if (sheet.AllDirty)
            {
                var used = ws.RangeUsed(XLCellsUsedOptions.Contents);
                int rows = Math.Max(sheet.RowCount, used?.LastRow().RowNumber() ?? 0);
                int cols = Math.Max(sheet.ColumnCount, used?.LastColumn().ColumnNumber() ?? 0);
                for (int r = 0; r < rows; r++)
                    for (int c = 0; c < cols; c++)
                    {
                        var raw = sheet.GetRaw(r, c);
                        if (raw is null && ws.Cell(r + 1, c + 1).IsEmpty(XLCellsUsedOptions.Contents)) continue;
                        WriteCell(ws.Cell(r + 1, c + 1), sheet, r, c, raw, wb.Culture);
                    }
            }
            else
            {
                foreach (var addr in sheet.DirtyCells)
                    WriteCell(ws.Cell(addr.Row + 1, addr.Col + 1), sheet, addr.Row, addr.Col, sheet.GetRaw(addr), wb.Culture);
            }

            if (sheet.ColumnWidthsDirty)
                foreach (var (col, width) in sheet.ColumnWidths)
                    ws.Column(col + 1).Width = PixelsToChars(width);
        }
    }

    private static void WriteCell(IXLCell cell, Sheet sheet, int r, int c, string? raw, CultureInfo culture)
    {
        if (raw is null)
        {
            cell.Clear(XLClearOptions.Contents);
            return;
        }
        if (Workbook.IsFormula(raw))
        {
            cell.FormulaA1 = NormalizeFormula(raw[1..]);
        }
        else
        {
            var v = ValueParser.ParseLiteral(raw, culture);
            switch (v.Kind)
            {
                case CellValueKind.Number: cell.Value = v.Number; break;
                case CellValueKind.Boolean: cell.Value = v.Boolean; break;
                default: cell.Value = v.Text ?? ""; break;
            }
        }
        if (sheet.NumberFormats.TryGetValue(new CellAddress(r, c), out var fmt))
            cell.Style.NumberFormat.Format = fmt;
    }

    /// <summary>En el fichero los argumentos se separan siempre con ',' y las funciones van en mayúsculas.</summary>
    internal static string NormalizeFormula(string formula)
    {
        var sb = new StringBuilder(formula.Length);
        bool inString = false, inSheet = false;
        for (int i = 0; i < formula.Length; i++)
        {
            char ch = formula[i];
            if (ch == '"' && !inSheet) inString = !inString;
            else if (ch == '\'' && !inString) inSheet = !inSheet;
            if (!inString && !inSheet)
            {
                if (ch == ';') { sb.Append(','); continue; }
                if (char.IsAsciiLetter(ch) && (i == 0 || !char.IsAsciiLetterOrDigit(formula[i - 1]) && formula[i - 1] is not ('_' or '.' or '$')))
                {
                    int j = i;
                    while (j < formula.Length && (char.IsAsciiLetterOrDigit(formula[j]) || formula[j] is '_' or '.')) j++;
                    int k = j;
                    while (k < formula.Length && formula[k] == ' ') k++;
                    var word = formula[i..j];
                    sb.Append(k < formula.Length && formula[k] == '(' ? word.ToUpperInvariant() : word);
                    i = j - 1;
                    continue;
                }
            }
            sb.Append(ch);
        }
        return sb.ToString();
    }

    private static string SafeSheetName(string name, XLWorkbook xl)
    {
        var clean = new string(name.Where(ch => ch is not (':' or '\\' or '/' or '?' or '*' or '[' or ']')).ToArray()).Trim('\'');
        if (clean.Length == 0) clean = SimpleOffice.Localization.Loc.T("Sheet.AddSheet");
        if (clean.Length > 31) clean = clean[..31];
        var candidate = clean;
        int n = 2;
        while (xl.Worksheets.Any(w => w.Name.Equals(candidate, StringComparison.OrdinalIgnoreCase) && w.Name != name))
            candidate = (clean.Length > 28 ? clean[..28] : clean) + " " + n++;
        return candidate;
    }

    public static void Save(XLWorkbook xl, string path, bool fullRecalc)
    {
        if (fullRecalc) xl.FullCalculationOnLoad = true;
        var temp = path + ".tmp";
        using (var fs = new FileStream(temp, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            xl.SaveAs(fs);
        File.Move(temp, path, overwrite: true);
    }
}
