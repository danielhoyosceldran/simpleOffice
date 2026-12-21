namespace SimpleSheet.Core.Formulas;

internal readonly record struct RangeRef(Sheet Sheet, int R1, int C1, int R2, int C2)
{
    public int LastRow => Math.Min(R2, Sheet.RowCount - 1);
    public int LastCol => Math.Min(C2, Sheet.ColumnCount - 1);
    public int Height => R2 - R1 + 1;
    public int Width => C2 - C1 + 1;
    public bool IsSingleCell => R1 == R2 && C1 == C2;
}

/// <summary>Resultado intermedio: un valor o una referencia a rango.</summary>
internal readonly struct Operand
{
    public Operand(CellValue value) { Value = value; Range = null; }
    public Operand(RangeRef range) { Value = default; Range = range; }
    public CellValue Value { get; }
    public RangeRef? Range { get; }
}

internal sealed class DepthException : Exception;

internal sealed class Evaluator
{
    private const int MaxDepth = 120;

    private readonly Workbook _wb;
    private readonly Dictionary<(Sheet, int, int), CellValue> _cache = new();
    private readonly HashSet<(Sheet, int, int)> _inProgress = new();
    private readonly Dictionary<string, Node> _parsed = new(StringComparer.Ordinal);
    private int _depth;
    private bool _prewarming;

    public Evaluator(Workbook wb) => _wb = wb;

    public Workbook Workbook => _wb;

    public void ClearCache()
    {
        _cache.Clear();
        if (_parsed.Count > 50_000) _parsed.Clear();
    }

    public CellValue GetValue(Sheet s, int r, int c)
    {
        var raw = s.GetRaw(r, c);
        if (raw is null) return CellValue.Blank;
        if (!Workbook.IsFormula(raw)) return ValueParser.ParseLiteral(raw, _wb.Culture);
        if (_cache.TryGetValue((s, r, c), out var cached)) return cached;
        if (_depth > 0) return Compute(s, r, c, raw);

        try
        {
            return Compute(s, r, c, raw);
        }
        catch (DepthException)
        {
            ResetState();
            if (_prewarming) return CellValue.Error(ErrorCodes.Cycle);
            // Cadena de dependencias muy larga: calculamos de arriba abajo para
            // rellenar la caché y evitar desbordar la pila.
            Prewarm(s, r);
            try
            {
                return Compute(s, r, c, raw);
            }
            catch (DepthException)
            {
                ResetState();
                return CellValue.Error(ErrorCodes.Cycle);
            }
        }
    }

    public CellValue EvaluateFormula(Sheet context, string formula)
    {
        Node node;
        try { node = FormulaParser.Parse(formula); }
        catch (FormulaParseException) { return CellValue.Error(ErrorCodes.Syntax); }
        try
        {
            return Scalar(Eval(node, context));
        }
        catch (DepthException)
        {
            ResetState();
            return CellValue.Error(ErrorCodes.Cycle);
        }
    }

    private void ResetState()
    {
        _inProgress.Clear();
        _depth = 0;
    }

    private void Prewarm(Sheet s, int upToRow)
    {
        _prewarming = true;
        try
        {
            foreach (var sheet in _wb.Sheets)
            {
                int last = sheet == s ? upToRow : sheet.RowCount - 1;
                for (int row = 0; row <= last; row++)
                    for (int col = 0; col < sheet.ColumnCount; col++)
                        if (Workbook.IsFormula(sheet.GetRaw(row, col)))
                            GetValue(sheet, row, col);
            }
        }
        finally
        {
            _prewarming = false;
        }
    }

    private Node Parse(string raw)
    {
        if (_parsed.TryGetValue(raw, out var node)) return node;
        try { node = FormulaParser.Parse(raw[1..]); }
        catch (FormulaParseException) { node = new ErrorNode(ErrorCodes.Syntax); }
        _parsed[raw] = node;
        return node;
    }

    private CellValue Compute(Sheet s, int r, int c, string raw)
    {
        var key = (s, r, c);
        if (!_inProgress.Add(key)) return CellValue.Error(ErrorCodes.Cycle);
        if (++_depth > MaxDepth)
        {
            _depth--;
            _inProgress.Remove(key);
            throw new DepthException();
        }
        try
        {
            var result = Scalar(Eval(Parse(raw), s));
            if (result.IsError && result.Text is ErrorCodes.Name or ErrorCodes.Syntax &&
                s.FileCachedValues.TryGetValue(new CellAddress(r, c), out var fromFile))
                result = fromFile;
            if (result.IsBlank) result = CellValue.FromNumber(0);
            _cache[key] = result;
            return result;
        }
        finally
        {
            _depth--;
            _inProgress.Remove(key);
        }
    }

    // ---------- Evaluación de nodos ----------

    public Operand Eval(Node node, Sheet ctx)
    {
        switch (node)
        {
            case NumberNode n: return new Operand(CellValue.FromNumber(n.Value));
            case StringNode s: return new Operand(CellValue.FromText(s.Value));
            case BoolNode b: return new Operand(CellValue.FromBool(b.Value));
            case ErrorNode e: return new Operand(CellValue.Error(e.Code));
            case EmptyNode: return new Operand(CellValue.Blank);
            case RangeNode rn:
            {
                var sheet = rn.SheetName is null ? ctx : _wb.FindSheet(rn.SheetName);
                if (sheet is null) return new Operand(CellValue.Error(ErrorCodes.Ref));
                return new Operand(new RangeRef(sheet, rn.R1, rn.C1, rn.R2, rn.C2));
            }
            case UnaryNode u:
            {
                var v = Scalar(Eval(u.Operand, ctx));
                if (u.Op == '+') return new Operand(v);
                if (!TryNumber(v, out var d, out var err)) return new Operand(err);
                return new Operand(CellValue.FromNumber(-d));
            }
            case PercentNode p:
            {
                var v = Scalar(Eval(p.Operand, ctx));
                if (!TryNumber(v, out var d, out var err)) return new Operand(err);
                return new Operand(CellValue.FromNumber(d / 100));
            }
            case BinaryNode b: return new Operand(EvalBinary(b, ctx));
            case FuncNode f: return Functions.Invoke(this, f, ctx);
            default: return new Operand(CellValue.Error(ErrorCodes.Value));
        }
    }

    private CellValue EvalBinary(BinaryNode b, Sheet ctx)
    {
        var l = Scalar(Eval(b.Left, ctx));
        if (l.IsError) return l;
        var r = Scalar(Eval(b.Right, ctx));
        if (r.IsError) return r;

        switch (b.Op)
        {
            case "&":
                return CellValue.FromText(ToText(l) + ToText(r));
            case "=": return CellValue.FromBool(Compare(l, r) == 0);
            case "<>": return CellValue.FromBool(Compare(l, r) != 0);
            case "<": return CellValue.FromBool(Compare(l, r) < 0);
            case ">": return CellValue.FromBool(Compare(l, r) > 0);
            case "<=": return CellValue.FromBool(Compare(l, r) <= 0);
            case ">=": return CellValue.FromBool(Compare(l, r) >= 0);
        }

        if (!TryNumber(l, out var a, out var e1)) return e1;
        if (!TryNumber(r, out var c, out var e2)) return e2;
        return b.Op switch
        {
            "+" => CellValue.FromNumber(a + c),
            "-" => CellValue.FromNumber(a - c),
            "*" => CellValue.FromNumber(a * c),
            "/" => c == 0 ? CellValue.Error(ErrorCodes.Div0) : CellValue.FromNumber(a / c),
            "^" => a == 0 && c == 0 ? CellValue.Error(ErrorCodes.Num) : CellValue.FromNumber(Math.Pow(a, c)),
            _ => CellValue.Error(ErrorCodes.Value),
        };
    }

    // ---------- Utilidades para funciones ----------

    public CellValue Scalar(Operand op)
    {
        if (op.Range is not { } range) return op.Value;
        if (range.IsSingleCell) return GetValue(range.Sheet, range.R1, range.C1);
        return CellValue.Error(ErrorCodes.Value);
    }

    public CellValue EvalScalar(Node node, Sheet ctx) => Scalar(Eval(node, ctx));

    public IEnumerable<CellValue> RangeValues(RangeRef range)
    {
        int lastRow = range.LastRow, lastCol = range.LastCol;
        for (int r = range.R1; r <= lastRow; r++)
            for (int c = range.C1; c <= lastCol; c++)
                yield return GetValue(range.Sheet, r, c);
    }

    public bool TryNumber(CellValue v, out double d, out CellValue error)
    {
        error = default;
        switch (v.Kind)
        {
            case CellValueKind.Number:
            case CellValueKind.Boolean:
                d = v.Number;
                return true;
            case CellValueKind.Blank:
                d = 0;
                return true;
            case CellValueKind.Text:
                if (ValueParser.TryParseNumber(v.Text, _wb.Culture, out d)) return true;
                error = CellValue.Error(ErrorCodes.Value);
                return false;
            default:
                d = 0;
                error = v;
                return false;
        }
    }

    public string ToText(CellValue v) => v.Kind switch
    {
        CellValueKind.Number => NumberFormatter.General(v.Number, _wb.Culture),
        CellValueKind.Boolean => v.Boolean ? "TRUE" : "FALSE",
        CellValueKind.Blank => "",
        _ => v.Text ?? "",
    };

    public bool TryBool(CellValue v, out bool b, out CellValue error)
    {
        error = default;
        b = false;
        switch (v.Kind)
        {
            case CellValueKind.Boolean:
            case CellValueKind.Number:
                b = v.Number != 0;
                return true;
            case CellValueKind.Blank:
                return true;
            case CellValueKind.Text:
                if (ValueParser.TryParseBool(v.Text, out b)) return true;
                error = CellValue.Error(ErrorCodes.Value);
                return false;
            default:
                error = v;
                return false;
        }
    }

    /// <summary>Comparación al estilo Excel: números &lt; texto &lt; lógicos; texto sin distinguir mayúsculas.</summary>
    public int Compare(CellValue a, CellValue b)
    {
        if (a.IsBlank && b.IsBlank) return 0;
        if (a.IsBlank) a = BlankAs(b);
        if (b.IsBlank) b = BlankAs(a);
        int ra = Rank(a), rb = Rank(b);
        if (ra != rb) return ra.CompareTo(rb);
        if (a.IsText) return string.Compare(a.Text, b.Text, _wb.Culture, System.Globalization.CompareOptions.IgnoreCase);
        return a.Number.CompareTo(b.Number);
    }

    private static CellValue BlankAs(CellValue other) => other.Kind switch
    {
        CellValueKind.Text => CellValue.FromText(""),
        CellValueKind.Boolean => CellValue.FromBool(false),
        _ => CellValue.FromNumber(0),
    };

    private static int Rank(CellValue v) => v.Kind switch
    {
        CellValueKind.Number => 0,
        CellValueKind.Text => 1,
        CellValueKind.Boolean => 2,
        _ => 3,
    };
}
