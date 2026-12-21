using System.Globalization;

namespace SimpleSheet.Core;

/// <summary>Convierte el texto introducido por el usuario en un valor.</summary>
public static class ValueParser
{
    public static bool TryParseNumber(string? s, CultureInfo culture, out double value)
    {
        value = 0;
        if (string.IsNullOrWhiteSpace(s)) return false;
        var t = s.AsSpan().Trim();
        bool percent = false;
        if (t.Length > 0 && t[^1] == '%')
        {
            percent = true;
            t = t[..^1].TrimEnd();
        }
        if (t.IsEmpty) return false;
        // Rechazamos "NaN", "Infinity"... que .NET acepta.
        char first = t[0];
        if (!(char.IsAsciiDigit(first) || first is '-' or '+' or '.' or ',')) return false;

        if (!double.TryParse(t, NumberStyles.Float, culture, out value) &&
            !double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            return false;
        if (double.IsNaN(value) || double.IsInfinity(value)) return false;
        if (percent) value /= 100;
        return true;
    }

    public static bool TryParseBool(string? s, out bool value)
    {
        value = false;
        if (s is null) return false;
        var t = s.AsSpan().Trim();
        if (t.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) { value = true; return true; }
        if (t.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) { value = false; return true; }
        return false;
    }

    /// <summary>Interpreta un contenido que no es fórmula.</summary>
    public static CellValue ParseLiteral(string? raw, CultureInfo culture)
    {
        if (string.IsNullOrEmpty(raw)) return CellValue.Blank;
        if (raw[0] == '\'') return CellValue.FromText(raw[1..]);
        if (TryParseNumber(raw, culture, out var n)) return CellValue.FromNumber(n);
        if (TryParseBool(raw, out var b)) return CellValue.FromBool(b);
        return CellValue.FromText(raw);
    }
}
