namespace SimpleSheet.Core;

public sealed partial class Workbook
{
    /// <summary>
    /// Ordena filas completas [firstRow, lastRow] según la columna <paramref name="keyCol"/>.
    /// Las celdas vacías siempre quedan al final. Devuelve el orden aplicado
    /// (fila origen de cada nueva fila) para poder deshacerlo.
    /// </summary>
    public int[] SortRows(Sheet sheet, int firstRow, int lastRow, int keyCol, bool ascending)
    {
        int n = lastRow - firstRow + 1;
        if (n <= 1) return Enumerable.Range(firstRow, Math.Max(n, 0)).ToArray();
        var keys = new CellValue[n];
        for (int i = 0; i < n; i++) keys[i] = GetValue(sheet, firstRow + i, keyCol);

        var order = Enumerable.Range(0, n).ToArray();
        var comparer = Comparer<int>.Create((a, b) =>
        {
            var ka = keys[a];
            var kb = keys[b];
            bool ea = ka.IsBlank || (ka.IsText && ka.Text!.Length == 0);
            bool eb = kb.IsBlank || (kb.IsText && kb.Text!.Length == 0);
            if (ea || eb) return ea == eb ? a.CompareTo(b) : (ea ? 1 : -1);
            int cmp = ka.IsError || kb.IsError
                ? (ka.IsError == kb.IsError ? 0 : (ka.IsError ? 1 : -1))
                : _evaluator.Compare(ka, kb);
            if (!ascending) cmp = -cmp;
            return cmp != 0 ? cmp : a.CompareTo(b); // orden estable
        });
        Array.Sort(order, comparer);
        var sourceRows = order.Select(o => firstRow + o).ToArray();
        ApplyRowOrder(sheet, firstRow, sourceRows);
        return sourceRows;
    }

    /// <summary>Coloca en la fila firstRow+i lo que había en sourceRows[i].</summary>
    public void ApplyRowOrder(Sheet sheet, int firstRow, IReadOnlyList<int> sourceRows)
    {
        int n = sourceRows.Count;
        var newRowOf = new Dictionary<int, int>(n);
        for (int i = 0; i < n; i++) newRowOf[sourceRows[i]] = firstRow + i;

        sheet.ReorderRows(firstRow, sourceRows);
        Remap(sheet.NumberFormats, newRowOf);
        Remap(sheet.FileCachedValues, newRowOf);
        sheet.AllDirty = true;
        IsModified = true;
        Invalidate();
    }

    /// <summary>Calcula el orden inverso (para deshacer una ordenación).</summary>
    public static int[] InverseOrder(int firstRow, IReadOnlyList<int> sourceRows)
    {
        var inv = new int[sourceRows.Count];
        for (int i = 0; i < sourceRows.Count; i++) inv[sourceRows[i] - firstRow] = firstRow + i;
        return inv;
    }

    private static void Remap<T>(Dictionary<CellAddress, T> dict, Dictionary<int, int> newRowOf)
    {
        var moved = dict.Where(kv => newRowOf.ContainsKey(kv.Key.Row)).ToList();
        foreach (var kv in moved) dict.Remove(kv.Key);
        foreach (var kv in moved) dict[new CellAddress(newRowOf[kv.Key.Row], kv.Key.Col)] = kv.Value;
    }
}
