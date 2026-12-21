using System.Globalization;
using System.Text;

namespace SimpleSheet.Core;

/// <summary>
/// Aplica (de forma aproximada) códigos de formato numérico de Excel
/// traduciéndolos a formatos personalizados de .NET.
/// </summary>
public static class NumberFormatter
{
    public static string General(double v, CultureInfo culture)
    {
        if (v == 0) return "0";
        return v.ToString("G15", culture);
    }

    /// <summary>Códigos de los formatos integrados de Excel más habituales.</summary>
    public static string? BuiltIn(int id, CultureInfo culture) => id switch
    {
        0 => null,
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        14 => ShortDateCode(culture),
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => ShortDateCode(culture) + " h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => null,
    };

    /// <summary>Formato de fecha corta de la cultura, como código de Excel.</summary>
    public static string ShortDateCode(CultureInfo culture) =>
        culture.DateTimeFormat.ShortDatePattern.ToLowerInvariant();

    public static bool IsDateFormat(string? code)
    {
        if (string.IsNullOrEmpty(code)) return false;
        var section = SplitSections(code)[0];
        bool inQuote = false, inBracket = false;
        bool hasDate = false;
        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuote) { if (ch == '"') inQuote = false; continue; }
            if (inBracket)
            {
                if (ch == ']') inBracket = false;
                else if (ch is 'h' or 'H' or 'm' or 'M' or 's' or 'S' && i > 0 && section[i - 1] == '[') hasDate = true;
                continue;
            }
            switch (ch)
            {
                case '"': inQuote = true; break;
                case '[': inBracket = true; break;
                case '\\': i++; break;
                case '0' or '#' or '?': return false;
                default:
                    if ("dDmMyYhHsS".Contains(ch)) hasDate = true;
                    break;
            }
        }
        return hasDate;
    }

    public static string Format(double v, string? code, CultureInfo culture)
    {
        if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase) || code == "@")
            return General(v, culture);
        try
        {
            var sections = SplitSections(code);
            string section = sections[0];
            double value = v;
            if (v < 0 && sections.Count > 1) { section = sections[1]; value = -v; }
            else if (v == 0 && sections.Count > 2) section = sections[2];

            if (IsDateFormat(section))
            {
                if (value < 0 || value > 2958465) return General(v, culture);
                return DateTime.FromOADate(value).ToString(ConvertDate(section), culture);
            }
            var net = ConvertNumber(section);
            if (net.Length == 0) return General(v, culture);
            var result = value.ToString(net, culture);
            // Si la sección negativa no contenía signo, .NET no lo añade (como Excel).
            return result;
        }
        catch (FormatException)
        {
            return General(v, culture);
        }
        catch (ArgumentException)
        {
            return General(v, culture);
        }
    }

    internal static List<string> SplitSections(string code)
    {
        var list = new List<string>();
        var sb = new StringBuilder();
        bool inQuote = false;
        for (int i = 0; i < code.Length; i++)
        {
            char ch = code[i];
            if (ch == '"') inQuote = !inQuote;
            if (ch == '\\' && i + 1 < code.Length) { sb.Append(ch).Append(code[++i]); continue; }
            if (ch == ';' && !inQuote) { list.Add(sb.ToString()); sb.Clear(); continue; }
            sb.Append(ch);
        }
        list.Add(sb.ToString());
        return list;
    }

    private static string ConvertNumber(string section)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            switch (ch)
            {
                case '[':
                {
                    int end = section.IndexOf(']', i);
                    if (end < 0) return "";
                    var inner = section.AsSpan(i + 1, end - i - 1);
                    if (inner.Length > 1 && inner[0] == '$')
                    {
                        var sym = inner[1..];
                        int dash = sym.IndexOf('-');
                        if (dash >= 0) sym = sym[..dash];
                        if (!sym.IsEmpty) sb.Append('"').Append(sym).Append('"');
                    }
                    i = end;
                    break;
                }
                case '"':
                {
                    int end = section.IndexOf('"', i + 1);
                    if (end < 0) end = section.Length - 1;
                    sb.Append(section, i, end - i + 1);
                    i = end;
                    break;
                }
                case '\\':
                    if (i + 1 < section.Length) { sb.Append('\\').Append(section[++i]); }
                    break;
                case '_':
                    i++;
                    sb.Append(' ');
                    break;
                case '*':
                    i++;
                    break;
                case '?':
                    sb.Append('#');
                    break;
                case '@':
                    break;
                default:
                    if (char.IsLetter(ch) && ch is not ('E' or 'e'))
                        sb.Append('\\').Append(ch);
                    else
                        sb.Append(ch);
                    break;
            }
        }
        return sb.ToString();
    }

    private static string ConvertDate(string section)
    {
        // Tokenizamos para decidir si "m" son meses o minutos.
        var tokens = new List<(char kind, int len, string literal)>();
        bool ampm = section.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) ||
                    section.Contains("A/P", StringComparison.OrdinalIgnoreCase);
        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            char lower = char.ToLowerInvariant(ch);
            if (section.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase)) { tokens.Add(('t', 2, "")); i += 4; continue; }
            if (section.AsSpan(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase)) { tokens.Add(('t', 1, "")); i += 2; continue; }
            if (lower is 'y' or 'm' or 'd' or 'h' or 's')
            {
                int j = i;
                while (j < section.Length && char.ToLowerInvariant(section[j]) == lower) j++;
                tokens.Add((lower, j - i, ""));
                i = j - 1;
                continue;
            }
            if (ch == '[' || ch == ']') continue;
            if (ch == '"')
            {
                int end = section.IndexOf('"', i + 1);
                if (end < 0) end = section.Length;
                tokens.Add(('l', 0, section.Substring(i + 1, Math.Max(0, end - i - 1))));
                i = end;
                continue;
            }
            if (ch == '\\' && i + 1 < section.Length) { tokens.Add(('l', 0, section[++i].ToString())); continue; }
            if (ch == '.' && i + 1 < section.Length && section[i + 1] == '0')
            {
                int j = i + 1;
                while (j < section.Length && section[j] == '0') j++;
                tokens.Add(('f', j - i - 1, ""));
                i = j - 1;
                continue;
            }
            tokens.Add(('l', 0, ch.ToString()));
        }

        var sb = new StringBuilder();
        for (int k = 0; k < tokens.Count; k++)
        {
            var (kind, len, literal) = tokens[k];
            switch (kind)
            {
                case 'y': sb.Append(len <= 2 ? "yy" : "yyyy"); break;
                case 'd': sb.Append(len switch { 1 => "%d", 2 => "dd", 3 => "ddd", _ => "dddd" }); break;
                case 'h': sb.Append(ampm ? (len == 1 ? "%h" : "hh") : (len == 1 ? "%H" : "HH")); break;
                case 's': sb.Append(len == 1 ? "%s" : "ss"); break;
                case 'f': sb.Append(new string('f', Math.Min(len, 7))); break;
                case 't': sb.Append("tt"); break;
                case 'm':
                {
                    bool minute = PrevDatePart(tokens, k) == 'h' || NextDatePart(tokens, k) == 's';
                    if (minute) sb.Append(len == 1 ? "%m" : "mm");
                    else sb.Append(len switch { 1 => "%M", 2 => "MM", 3 => "MMM", _ => "MMMM" });
                    break;
                }
                default:
                    foreach (var c in literal)
                    {
                        if (c is '/' or ':' or ' ' or '-' or ',' or '.') sb.Append(c == '/' || c == ':' ? "\\" + c : c.ToString());
                        else sb.Append('\\').Append(c);
                    }
                    break;
            }
        }
        var result = sb.ToString();
        // Un único especificador sin "%" se interpretaría como formato estándar.
        return result;
    }

    private static char PrevDatePart(List<(char kind, int len, string literal)> t, int k)
    {
        for (int i = k - 1; i >= 0; i--) if (t[i].kind is not ('l' or 'f' or 't')) return t[i].kind;
        return '\0';
    }

    private static char NextDatePart(List<(char kind, int len, string literal)> t, int k)
    {
        for (int i = k + 1; i < t.Count; i++) if (t[i].kind is not ('l' or 'f' or 't')) return t[i].kind;
        return '\0';
    }
}
