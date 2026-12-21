using System.Globalization;

namespace SimpleSheet.Core;

/// <summary>Posición de una celda (base 0).</summary>
public readonly record struct CellAddress(int Row, int Col)
{
    public const int MaxColumns = 16384;
    public const int MaxRows = 1048576;

    public override string ToString() => ColumnName(Col) + (Row + 1).ToString(CultureInfo.InvariantCulture);

    public static string ColumnName(int col)
    {
        Span<char> buf = stackalloc char[4];
        int pos = buf.Length;
        int n = col + 1;
        while (n > 0)
        {
            int m = (n - 1) % 26;
            buf[--pos] = (char)('A' + m);
            n = (n - 1) / 26;
        }
        return new string(buf[pos..]);
    }

    public static bool TryParseColumn(ReadOnlySpan<char> s, out int col)
    {
        col = -1;
        if (s.IsEmpty || s.Length > 3) return false;
        int n = 0;
        foreach (var ch in s)
        {
            char u = char.ToUpperInvariant(ch);
            if (u < 'A' || u > 'Z') return false;
            n = n * 26 + (u - 'A' + 1);
        }
        col = n - 1;
        return col < MaxColumns;
    }

    public static bool TryParse(string? text, out CellAddress address)
    {
        address = default;
        if (string.IsNullOrWhiteSpace(text)) return false;
        var s = text.Trim().Replace("$", "").AsSpan();
        int i = 0;
        while (i < s.Length && char.IsAsciiLetter(s[i])) i++;
        if (i == 0 || i == s.Length) return false;
        if (!TryParseColumn(s[..i], out int col)) return false;
        if (!int.TryParse(s[i..], NumberStyles.None, CultureInfo.InvariantCulture, out int row) || row < 1 || row > MaxRows)
            return false;
        address = new CellAddress(row - 1, col);
        return true;
    }
}
