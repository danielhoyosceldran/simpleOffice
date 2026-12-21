using System.Globalization;
using System.Text;
using System.Text.Unicode;
using SimpleOffice.Localization;
using SimpleSheet.Core;

namespace SimpleSheet.IO;

/// <summary>Delimitador y codificación de un CSV.</summary>
public sealed record CsvFormat(char Delimiter, Encoding Encoding)
{
    public static CsvFormat Default(CultureInfo culture) =>
        new(culture.TextInfo.ListSeparator is { Length: 1 } s ? s[0] : ',', new UTF8Encoding(true));

    public string DelimiterName => Delimiter switch
    {
        ',' => Loc.T("Sheet.Delim.Comma"),
        ';' => Loc.T("Sheet.Delim.Semicolon"),
        '\t' => Loc.T("Sheet.Delim.Tab"),
        '|' => Loc.T("Sheet.Delim.Pipe"),
        _ => Delimiter.ToString(),
    };
}

/// <summary>Lectura (en streaming) y escritura de ficheros CSV.</summary>
public static class CsvFile
{
    private static readonly char[] Candidates = [',', ';', '\t', '|'];

    static CsvFile() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static Sheet Read(string path, out CsvFormat format)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 16, FileOptions.SequentialScan);
        return Read(fs, Path.GetFileNameWithoutExtension(path), out format, ForcedDelimiter(path));
    }

    private static char? ForcedDelimiter(string path) =>
        Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase) ? '\t' : null;

    public static Sheet Read(Stream stream, string sheetName, out CsvFormat format, char? delimiter = null)
    {
        var encoding = DetectEncoding(stream);
        using var reader = new StreamReader(stream, encoding, detectEncodingFromByteOrderMarks: true, bufferSize: 1 << 16, leaveOpen: true);
        var sample = new char[64 * 1024];
        int n = reader.ReadBlock(sample, 0, sample.Length);
        char delim = delimiter ?? DetectDelimiter(sample.AsSpan(0, n));
        format = new CsvFormat(delim, encoding);

        var sheet = new Sheet(sheetName);
        var parser = new CsvParser(delim, sheet);
        parser.Feed(sample.AsSpan(0, n));
        var buffer = new char[1 << 16];
        int read;
        while ((read = reader.Read(buffer, 0, buffer.Length)) > 0)
            parser.Feed(buffer.AsSpan(0, read));
        parser.Finish();
        return sheet;
    }

    /// <summary>
    /// Los CSV separados por ';' suelen usar coma decimal (es, de, fr...) y los separados
    /// por ',' punto decimal. Ajusta la cultura de números del libro en consecuencia.
    /// </summary>
    public static CultureInfo CultureFor(char delimiter, CultureInfo baseCulture)
    {
        string dec = baseCulture.NumberFormat.NumberDecimalSeparator;
        string? wanted = delimiter switch { ';' => ",", ',' => ".", _ => null };
        if (wanted is null || wanted == dec) return baseCulture;
        var ci = (CultureInfo)baseCulture.Clone();
        ci.NumberFormat.NumberDecimalSeparator = wanted;
        ci.NumberFormat.NumberGroupSeparator = wanted == "," ? "." : ",";
        ci.NumberFormat.CurrencyDecimalSeparator = wanted;
        ci.NumberFormat.PercentDecimalSeparator = wanted;
        return ci;
    }

    /// <summary>Analiza texto delimitado ya en memoria (p. ej. del portapapeles).</summary>
    public static Sheet ParseText(string text, char delimiter)
    {
        var sheet = new Sheet("tmp");
        var parser = new CsvParser(delimiter, sheet);
        parser.Feed(text);
        parser.Finish();
        return sheet;
    }

    /// <summary>Detecta BOM; si no hay, comprueba si es UTF-8 válido; si no, Windows-1252.</summary>
    internal static Encoding DetectEncoding(Stream stream)
    {
        long start = stream.Position;
        var buf = new byte[1 << 20];
        int len = 0, r;
        while (len < buf.Length && (r = stream.Read(buf, len, buf.Length - len)) > 0) len += r;
        bool more = len == buf.Length && stream.Position < stream.Length;
        stream.Position = start;

        if (len >= 3 && buf[0] == 0xEF && buf[1] == 0xBB && buf[2] == 0xBF) return new UTF8Encoding(true);
        if (len >= 2 && buf[0] == 0xFF && buf[1] == 0xFE) return new UnicodeEncoding(false, true);
        if (len >= 2 && buf[0] == 0xFE && buf[1] == 0xFF) return new UnicodeEncoding(true, true);

        int check = len;
        if (more)
        {
            // No cortar una secuencia multibyte a la mitad.
            int back = 0;
            while (check > 0 && back < 4 && (buf[check - 1] & 0xC0) == 0x80) { check--; back++; }
            if (check > 0 && buf[check - 1] >= 0xC0) check--;
        }
        return Utf8.IsValid(buf.AsSpan(0, check)) ? new UTF8Encoding(false) : Encoding.GetEncoding(1252);
    }

    /// <summary>Elige el delimitador más consistente en las primeras líneas.</summary>
    internal static char DetectDelimiter(ReadOnlySpan<char> sample)
    {
        var lines = new List<int[]>();
        var counts = new int[Candidates.Length];
        bool inQuotes = false;
        for (int i = 0; i < sample.Length && lines.Count < 50; i++)
        {
            char ch = sample[i];
            if (ch == '"') { inQuotes = !inQuotes; continue; }
            if (inQuotes) continue;
            if (ch == '\n' || ch == '\r')
            {
                if (counts.Any(x => x > 0) || lines.Count > 0) lines.Add((int[])counts.Clone());
                Array.Clear(counts);
                if (ch == '\r' && i + 1 < sample.Length && sample[i + 1] == '\n') i++;
                continue;
            }
            int idx = Array.IndexOf(Candidates, ch);
            if (idx >= 0) counts[idx]++;
        }
        if (counts.Any(x => x > 0)) lines.Add(counts);
        if (lines.Count == 0) return ',';

        char best = ',';
        double bestScore = 0;
        for (int k = 0; k < Candidates.Length; k++)
        {
            var perLine = lines.Select(l => l[k]).ToArray();
            int mode = perLine.Where(x => x > 0).GroupBy(x => x).OrderByDescending(g => g.Count()).Select(g => g.Key).FirstOrDefault();
            if (mode == 0) continue;
            double consistency = perLine.Count(x => x == mode) / (double)perLine.Length;
            double score = consistency * 1000 + Math.Min(mode, 999);
            if (score > bestScore) { bestScore = score; best = Candidates[k]; }
        }
        return best;
    }

    /// <summary>Escribe una hoja. Las fórmulas se guardan como su valor calculado.</summary>
    public static void Write(Workbook workbook, Sheet sheet, string path, CsvFormat format)
    {
        var temp = path + ".tmp";
        using (var fs = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 16))
        using (var w = new StreamWriter(fs, format.Encoding, 1 << 16))
        {
            w.NewLine = "\r\n";
            int cols = sheet.ColumnCount;
            for (int r = 0; r < sheet.RowCount; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    if (c > 0) w.Write(format.Delimiter);
                    var raw = sheet.GetRaw(r, c);
                    if (raw is null) continue;
                    string text = Workbook.IsFormula(raw) ? workbook.GetDisplayText(sheet, r, c)
                        : raw[0] == '\'' ? raw[1..] : raw;
                    WriteField(w, text, format.Delimiter);
                }
                w.WriteLine();
            }
        }
        File.Move(temp, path, overwrite: true);
    }

    private static void WriteField(TextWriter w, string text, char delimiter)
    {
        bool quote = text.Length > 0 && (text[0] == ' ' || text[^1] == ' ' ||
                     text.AsSpan().IndexOfAny(['"', '\r', '\n', delimiter]) >= 0);
        if (!quote) { w.Write(text); return; }
        w.Write('"');
        w.Write(text.Replace("\"", "\"\""));
        w.Write('"');
    }
}

/// <summary>Analizador RFC 4180 incremental (admite fragmentos de cualquier tamaño).</summary>
internal sealed class CsvParser(char delimiter, Sheet sheet)
{
    private readonly List<string?> _row = new();
    private readonly StringBuilder _field = new();
    private bool _inQuotes, _quoteInQuoted, _skipLf, _fieldQuoted;

    public void Feed(ReadOnlySpan<char> chunk)
    {
        foreach (char ch in chunk)
        {
            if (_skipLf)
            {
                _skipLf = false;
                if (ch == '\n') continue;
            }
            if (_inQuotes)
            {
                if (_quoteInQuoted)
                {
                    _quoteInQuoted = false;
                    if (ch == '"') { _field.Append('"'); continue; }
                    _inQuotes = false; // fin del campo entrecomillado; procesamos ch normalmente
                }
                else
                {
                    if (ch == '"') _quoteInQuoted = true;
                    else _field.Append(ch);
                    continue;
                }
            }

            if (ch == delimiter) EndField();
            else if (ch == '\r') { EndField(); EndRow(); _skipLf = true; }
            else if (ch == '\n') { EndField(); EndRow(); }
            else if (ch == '"' && _field.Length == 0 && !_fieldQuoted) { _inQuotes = true; _fieldQuoted = true; }
            else _field.Append(ch);
        }
    }

    public void Finish()
    {
        if (_field.Length > 0 || _row.Count > 0 || _fieldQuoted)
        {
            EndField();
            EndRow();
        }
    }

    private void EndField()
    {
        _row.Add(_field.Length == 0 ? null : _field.ToString());
        _field.Clear();
        _fieldQuoted = false;
    }

    private void EndRow()
    {
        int len = _row.Count;
        while (len > 0 && _row[len - 1] is null) len--;
        string?[]? cells = null;
        if (len > 0)
        {
            cells = new string?[len];
            _row.CopyTo(0, cells, 0, len);
        }
        sheet.AddRow(cells);
        _row.Clear();
    }
}
