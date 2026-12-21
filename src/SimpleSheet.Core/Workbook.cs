using System.Globalization;
using SimpleSheet.Core.Formulas;

namespace SimpleSheet.Core;

public enum CellAlignment { Left, Center, Right }

public readonly record struct CellDisplay(string Text, CellAlignment Alignment, bool IsError)
{
    public static readonly CellDisplay Empty = new("", CellAlignment.Left, false);
}

/// <summary>Un libro: varias hojas y el motor de cálculo.</summary>
public sealed partial class Workbook
{
    private readonly List<Sheet> _sheets = new();
    private readonly Evaluator _evaluator;

    public Workbook(CultureInfo? culture = null)
    {
        Culture = culture ?? CultureInfo.CurrentCulture;
        _evaluator = new Evaluator(this);
    }

    public CultureInfo Culture { get; }
    public IReadOnlyList<Sheet> Sheets => _sheets;
    public bool IsModified { get; set; }

    /// <summary>Se lanza cuando cambia cualquier contenido.</summary>
    public event EventHandler? Changed;

    public Sheet AddSheet(string name)
    {
        var s = new Sheet(name) { Workbook = this };
        _sheets.Add(s);
        return s;
    }

    public void AddSheet(Sheet sheet)
    {
        sheet.Workbook = this;
        _sheets.Add(sheet);
    }

    public Sheet? FindSheet(string name) =>
        _sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    public static bool IsFormula(string? raw) => raw is { Length: > 1 } && raw[0] == '=';

    public CellValue GetValue(Sheet sheet, int row, int col) => _evaluator.GetValue(sheet, row, col);

    /// <summary>Evalúa una fórmula suelta (sin '=') en el contexto de una hoja.</summary>
    public CellValue Evaluate(Sheet context, string formula) => _evaluator.EvaluateFormula(context, formula);

    public CellDisplay GetDisplay(Sheet sheet, int row, int col)
    {
        var raw = sheet.GetRaw(row, col);
        if (raw is null) return CellDisplay.Empty;
        var v = GetValue(sheet, row, col);
        switch (v.Kind)
        {
            case CellValueKind.Number:
                sheet.NumberFormats.TryGetValue(new CellAddress(row, col), out var fmt);
                return new CellDisplay(NumberFormatter.Format(v.Number, fmt, Culture), CellAlignment.Right, false);
            case CellValueKind.Boolean:
                return new CellDisplay(v.Boolean ? "TRUE" : "FALSE", CellAlignment.Center, false);
            case CellValueKind.Error:
                return new CellDisplay(v.Text ?? "#ERROR!", CellAlignment.Center, true);
            case CellValueKind.Text:
                return new CellDisplay(v.Text ?? "", CellAlignment.Left, false);
            default:
                return CellDisplay.Empty;
        }
    }

    public string GetDisplayText(Sheet sheet, int row, int col) => GetDisplay(sheet, row, col).Text;

    /// <summary>Texto que se muestra al editar la celda.</summary>
    public string GetEditText(Sheet sheet, int row, int col)
    {
        var raw = sheet.GetRaw(row, col);
        if (raw is null) return "";
        if (!IsFormula(raw) &&
            sheet.NumberFormats.TryGetValue(new CellAddress(row, col), out var fmt) &&
            NumberFormatter.IsDateFormat(fmt) &&
            ValueParser.TryParseNumber(raw, Culture, out var n) && n >= 0 && n < 2958466)
        {
            var dt = DateTime.FromOADate(n);
            if (n < 1) return dt.ToString("T", Culture);
            return dt.TimeOfDay == TimeSpan.Zero ? dt.ToString("d", Culture) : dt.ToString("G", Culture);
        }
        return raw;
    }

    /// <summary>Escribe lo que ha introducido el usuario en una celda.</summary>
    public void SetInput(Sheet sheet, int row, int col, string? input)
    {
        ApplyInput(sheet, row, col, input);
        Invalidate();
    }

    /// <summary>Escribe varias celdas con un único recálculo.</summary>
    public void SetInputs(IEnumerable<(Sheet sheet, int row, int col, string? input)> changes)
    {
        foreach (var (s, r, c, v) in changes) ApplyInput(s, r, c, v);
        Invalidate();
    }

    private void ApplyInput(Sheet sheet, int row, int col, string? input)
    {
        var addr = new CellAddress(row, col);
        string? raw = string.IsNullOrEmpty(input) ? null : input;
        if (raw is not null && !IsFormula(raw) && raw[0] != '\'' &&
            !ValueParser.TryParseNumber(raw, Culture, out _) && TryParseDate(raw, out var oa, out var dateFmt))
        {
            raw = oa.ToString("R", Culture);
            if (!sheet.NumberFormats.TryGetValue(addr, out var existing) || !NumberFormatter.IsDateFormat(existing))
                sheet.NumberFormats[addr] = dateFmt;
        }
        if (sheet.GetRaw(row, col) == raw) return;
        sheet.SetRaw(row, col, raw);
        sheet.FileCachedValues.Remove(addr);
        sheet.DirtyCells.Add(addr);
        IsModified = true;
    }

    private bool TryParseDate(string text, out double oaDate, out string format)
    {
        oaDate = 0;
        format = "";
        var t = text.Trim();
        if (t.Length < 3 || !t.Any(char.IsAsciiDigit)) return false;
        var dtf = Culture.DateTimeFormat;
        bool hasDateSep = t.Contains(dtf.DateSeparator) || t.Contains('/') || t.Contains('-');
        bool hasTime = t.Contains(dtf.TimeSeparator) || t.Contains(':');
        if (!hasDateSep && !hasTime) return false;
        if (!DateTime.TryParse(t, Culture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault, out var dt))
            return false;
        if (!hasDateSep)
        {
            oaDate = dt.TimeOfDay.TotalDays;
            format = "hh:mm";
            return true;
        }
        oaDate = dt.ToOADate();
        format = NumberFormatter.ShortDateCode(Culture) + (hasTime ? " hh:mm" : "");
        return true;
    }

    /// <summary>Vacía la caché de cálculo y notifica el cambio.</summary>
    public void Invalidate()
    {
        _evaluator.ClearCache();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public void MarkSaved()
    {
        IsModified = false;
        foreach (var s in _sheets)
        {
            s.DirtyCells.Clear();
            s.ColumnWidthsDirty = false;
            s.AllDirty = false;
        }
    }
}
