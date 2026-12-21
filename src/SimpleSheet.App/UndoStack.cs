using SimpleSheet.Core;

namespace SimpleSheet.App;

internal interface IUndoAction
{
    Sheet Sheet { get; }
    /// <summary>Zona afectada, para seleccionarla al deshacer/rehacer.</summary>
    (int r1, int c1, int r2, int c2) Area { get; }
    void Undo();
    void Redo();
}

internal sealed class UndoStack
{
    private const int Limit = 500;
    private readonly LinkedList<IUndoAction> _undo = new();
    private readonly Stack<IUndoAction> _redo = new();

    public event EventHandler? Changed;

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    public void Push(IUndoAction action)
    {
        _undo.AddLast(action);
        if (_undo.Count > Limit) _undo.RemoveFirst();
        _redo.Clear();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public IUndoAction? Undo()
    {
        if (_undo.Last is not { } node) return null;
        _undo.RemoveLast();
        node.Value.Undo();
        _redo.Push(node.Value);
        Changed?.Invoke(this, EventArgs.Empty);
        return node.Value;
    }

    public IUndoAction? Redo()
    {
        if (!_redo.TryPop(out var a)) return null;
        a.Redo();
        _undo.AddLast(a);
        Changed?.Invoke(this, EventArgs.Empty);
        return a;
    }

    public void Clear()
    {
        _undo.Clear();
        _redo.Clear();
        Changed?.Invoke(this, EventArgs.Empty);
    }
}

internal readonly record struct CellChange(int Row, int Col, string? Old, string? New);

internal sealed class CellEditAction(Workbook wb, Sheet sheet, CellChange[] changes) : IUndoAction
{
    public Sheet Sheet => sheet;

    public (int r1, int c1, int r2, int c2) Area =>
        (changes.Min(c => c.Row), changes.Min(c => c.Col), changes.Max(c => c.Row), changes.Max(c => c.Col));

    public void Undo() => wb.SetInputs(changes.Select(c => (sheet, c.Row, c.Col, c.Old)));
    public void Redo() => wb.SetInputs(changes.Select(c => (sheet, c.Row, c.Col, c.New)));
}

internal sealed class SortAction(Workbook wb, Sheet sheet, int firstRow, int[] sourceRows, int col) : IUndoAction
{
    public Sheet Sheet => sheet;
    public (int r1, int c1, int r2, int c2) Area => (firstRow, col, firstRow + sourceRows.Length - 1, col);
    public void Undo() => wb.ApplyRowOrder(sheet, firstRow, Workbook.InverseOrder(firstRow, sourceRows));
    public void Redo() => wb.ApplyRowOrder(sheet, firstRow, sourceRows);
}
