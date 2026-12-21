using ClosedXML.Excel;
using SimpleOffice.Localization;
using SimpleSheet.Core;

namespace SimpleSheet.IO;

public enum DocumentKind { New, Csv, Xlsx }

/// <summary>Un documento abierto: el libro más la información del fichero de origen.</summary>
public sealed class SpreadsheetDocument
{
    private XLWorkbook? _xlsx;

    private SpreadsheetDocument(Workbook workbook, string? path, DocumentKind kind, CsvFormat? csv)
    {
        Workbook = workbook;
        FilePath = path;
        Kind = kind;
        CsvFormat = csv;
    }

    public Workbook Workbook { get; }
    public string? FilePath { get; private set; }
    public DocumentKind Kind { get; private set; }
    public CsvFormat? CsvFormat { get; private set; }

    public string DisplayName => FilePath is null ? Loc.T("Common.Untitled") : Path.GetFileName(FilePath);

    public static readonly string[] OpenExtensions = [".csv", ".tsv", ".txt", ".xlsx"];

    public static SpreadsheetDocument CreateNew()
    {
        var wb = new Workbook();
        wb.AddSheet(Loc.T("Sheet.NewSheetName", 1));
        return new SpreadsheetDocument(wb, null, DocumentKind.New, null);
    }

    public static DocumentKind KindFromPath(string path) =>
        Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".csv" or ".tsv" or ".txt" => DocumentKind.Csv,
            ".xlsx" => DocumentKind.Xlsx,
            _ => throw new NotSupportedException(Loc.T("Common.UnsupportedFormat", Path.GetExtension(path))),
        };

    public static SpreadsheetDocument Open(string path)
    {
        switch (KindFromPath(path))
        {
            case DocumentKind.Csv:
            {
                var sheet = CsvFile.Read(path, out var fmt);
                var wb = new Workbook(CsvFile.CultureFor(fmt.Delimiter, System.Globalization.CultureInfo.CurrentCulture));
                wb.AddSheet(sheet);
                wb.MarkSaved();
                return new SpreadsheetDocument(wb, path, DocumentKind.Csv, fmt);
            }
            default:
            {
                var wb = XlsxFile.Read(path, out var xl);
                if (wb.Sheets.Count == 0) wb.AddSheet(Loc.T("Sheet.NewSheetName", 1));
                return new SpreadsheetDocument(wb, path, DocumentKind.Xlsx, null) { _xlsx = xl };
            }
        }
    }

    /// <summary>Guarda en <paramref name="path"/>; el formato se deduce de la extensión.
    /// En CSV solo se guarda la hoja <paramref name="sheetIndex"/>.</summary>
    public void SaveAs(string path, int sheetIndex = 0)
    {
        var kind = KindFromPath(path);
        if (kind == DocumentKind.Csv)
        {
            var fmt = CsvFormat ?? CsvFormat.Default(Workbook.Culture);
            if (Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase)) fmt = fmt with { Delimiter = '\t' };
            var sheet = Workbook.Sheets[Math.Clamp(sheetIndex, 0, Workbook.Sheets.Count - 1)];
            CsvFile.Write(Workbook, sheet, path, fmt);
            CsvFormat = fmt;
        }
        else
        {
            bool formulasChanged = Workbook.Sheets.Any(s => s.DirtyCells.Any(a => Workbook.IsFormula(s.GetRaw(a))));
            if (_xlsx is null)
            {
                _xlsx = XlsxFile.Create(Workbook);
                formulasChanged = true;
            }
            else
            {
                XlsxFile.ApplyChanges(Workbook, _xlsx);
            }
            XlsxFile.Save(_xlsx, path, formulasChanged);
        }
        FilePath = path;
        Kind = kind;
        Workbook.MarkSaved();
    }

    public void Save(int sheetIndex = 0)
    {
        if (FilePath is null) throw new InvalidOperationException("El documento no tiene ruta.");
        SaveAs(FilePath, sheetIndex);
    }
}
