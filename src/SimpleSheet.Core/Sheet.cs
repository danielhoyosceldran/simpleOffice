namespace SimpleSheet.Core;

/// <summary>
/// Una hoja de cálculo. Guarda el contenido "en bruto" (lo que escribe el usuario:
/// un literal o una fórmula que empieza por '=') en filas de arrays dispersos.
/// </summary>
public sealed class Sheet
{
    public const double DefaultColumnWidth = 96;

    private readonly List<string?[]?> _rows = new();

    public Sheet(string name) => Name = name;

    public string Name { get; set; }
    public Workbook? Workbook { get; internal set; }

    /// <summary>Número de filas usadas.</summary>
    public int RowCount => _rows.Count;

    /// <summary>Número de columnas usadas.</summary>
    public int ColumnCount { get; private set; }

    /// <summary>Formatos numéricos (códigos de Excel) por celda.</summary>
    public Dictionary<CellAddress, string> NumberFormats { get; } = new();

    /// <summary>Valores calculados que venían en el fichero (para fórmulas no soportadas).</summary>
    public Dictionary<CellAddress, CellValue> FileCachedValues { get; } = new();

    /// <summary>Anchos de columna personalizados, en píxeles independientes del dispositivo.</summary>
    public Dictionary<int, double> ColumnWidths { get; } = new();

    /// <summary>Celdas modificadas desde la última carga/guardado.</summary>
    public HashSet<CellAddress> DirtyCells { get; } = new();

    public bool ColumnWidthsDirty { get; set; }

    /// <summary>Todo el contenido debe reescribirse al guardar (p. ej. tras ordenar).</summary>
    public bool AllDirty { get; set; }

    public double GetColumnWidth(int col) =>
        ColumnWidths.TryGetValue(col, out var w) ? w : DefaultColumnWidth;

    public void SetColumnWidth(int col, double width)
    {
        ColumnWidths[col] = Math.Clamp(width, 12, 2000);
        ColumnWidthsDirty = true;
    }

    public string? GetRaw(int row, int col)
    {
        if ((uint)row >= (uint)_rows.Count) return null;
        var r = _rows[row];
        if (r is null || (uint)col >= (uint)r.Length) return null;
        return r[col];
    }

    public string? GetRaw(CellAddress a) => GetRaw(a.Row, a.Col);

    /// <summary>Escribe el contenido en bruto sin tocar el estado de cálculo (lo usan los importadores).</summary>
    public void SetRaw(int row, int col, string? value)
    {
        if (row < 0 || col < 0) throw new ArgumentOutOfRangeException(nameof(row));
        if (string.IsNullOrEmpty(value)) value = null;
        if (value is null && GetRaw(row, col) is null) return;

        while (_rows.Count <= row) _rows.Add(null);
        var r = _rows[row];
        if (r is null || r.Length <= col)
        {
            int newLen = r is null ? col + 1 : Math.Max(col + 1, Math.Min(r.Length * 2, CellAddress.MaxColumns));
            var nr = new string?[newLen];
            r?.CopyTo(nr, 0);
            _rows[row] = r = nr;
        }
        r[col] = value;
        if (value is not null && col + 1 > ColumnCount) ColumnCount = col + 1;
    }

    /// <summary>Añade una fila completa al final (importación rápida).</summary>
    public void AddRow(string?[]? cells)
    {
        _rows.Add(cells is { Length: 0 } ? null : cells);
        if (cells is not null && cells.Length > ColumnCount) ColumnCount = cells.Length;
    }

    /// <summary>Recalcula el rango usado tras borrar contenido.</summary>
    public void TrimUsedRange()
    {
        int maxCol = 0;
        for (int i = 0; i < _rows.Count; i++)
        {
            var r = _rows[i];
            if (r is null) continue;
            for (int c = r.Length - 1; c >= 0; c--)
                if (r[c] is not null) { maxCol = Math.Max(maxCol, c + 1); break; }
        }
        ColumnCount = maxCol;
        int last = _rows.Count - 1;
        while (last >= 0 && (_rows[last] is null || Array.TrueForAll(_rows[last]!, x => x is null))) last--;
        if (last + 1 < _rows.Count) _rows.RemoveRange(last + 1, _rows.Count - last - 1);
    }

    /// <summary>Reordena filas completas (para ordenar). <paramref name="order"/>[i] = fila origen de la nueva fila i.</summary>
    internal void ReorderRows(int firstRow, IReadOnlyList<int> order)
    {
        var copy = new string?[]?[order.Count];
        for (int i = 0; i < order.Count; i++) copy[i] = order[i] < _rows.Count ? _rows[order[i]] : null;
        while (_rows.Count < firstRow + order.Count) _rows.Add(null);
        for (int i = 0; i < copy.Length; i++) _rows[firstRow + i] = copy[i];
    }
}
