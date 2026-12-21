using System.Text;
using System.Text.RegularExpressions;

namespace SimpleSheet.Core.Formulas;

internal delegate Operand FormulaFunction(Evaluator ev, Node[] args, Sheet ctx);

/// <summary>Funciones disponibles en las fórmulas.</summary>
public static class FormulaFunctions
{
    /// <summary>Nombres de las funciones soportadas (para ayuda/autocompletado).</summary>
    public static IReadOnlyCollection<string> Names => Functions.Table.Keys;
}

internal static class Functions
{
    internal static readonly Dictionary<string, FormulaFunction> Table = new(StringComparer.OrdinalIgnoreCase)
    {
        ["SUM"] = (ev, a, c) => Aggregate(ev, a, c, Agg.Sum),
        ["AVERAGE"] = (ev, a, c) => Aggregate(ev, a, c, Agg.Average),
        ["MIN"] = (ev, a, c) => Aggregate(ev, a, c, Agg.Min),
        ["MAX"] = (ev, a, c) => Aggregate(ev, a, c, Agg.Max),
        ["PRODUCT"] = (ev, a, c) => Aggregate(ev, a, c, Agg.Product),
        ["COUNT"] = Count,
        ["COUNTA"] = CountA,
        ["COUNTBLANK"] = CountBlank,
        ["IF"] = If,
        ["IFERROR"] = (ev, a, c) => IfError(ev, a, c, null),
        ["IFNA"] = (ev, a, c) => IfError(ev, a, c, ErrorCodes.NA),
        ["AND"] = (ev, a, c) => Logical(ev, a, c, and: true),
        ["OR"] = (ev, a, c) => Logical(ev, a, c, and: false),
        ["NOT"] = Not,
        ["ROUND"] = (ev, a, c) => Round(ev, a, c, MidpointRounding.AwayFromZero),
        ["ROUNDUP"] = (ev, a, c) => Round(ev, a, c, MidpointRounding.AwayFromZero, up: true),
        ["ROUNDDOWN"] = (ev, a, c) => Round(ev, a, c, MidpointRounding.ToZero),
        ["INT"] = (ev, a, c) => Math1(ev, a, c, Math.Floor),
        ["ABS"] = (ev, a, c) => Math1(ev, a, c, Math.Abs),
        ["SQRT"] = (ev, a, c) => Math1(ev, a, c, x => x < 0 ? double.NaN : Math.Sqrt(x)),
        ["POWER"] = (ev, a, c) => Math2(ev, a, c, Math.Pow),
        ["MOD"] = Mod,
        ["PI"] = (ev, a, c) => a.Length == 0 ? V(CellValue.FromNumber(Math.PI)) : ArgError(),
        ["CONCAT"] = Concat,
        ["CONCATENATE"] = Concat,
        ["LEN"] = (ev, a, c) => Text1(ev, a, c, s => CellValue.FromNumber(s.Length)),
        ["UPPER"] = (ev, a, c) => Text1(ev, a, c, s => CellValue.FromText(s.ToUpper(ev.Workbook.Culture))),
        ["LOWER"] = (ev, a, c) => Text1(ev, a, c, s => CellValue.FromText(s.ToLower(ev.Workbook.Culture))),
        ["TRIM"] = (ev, a, c) => Text1(ev, a, c, s => CellValue.FromText(Regex.Replace(s.Trim(' '), " {2,}", " "))),
        ["LEFT"] = (ev, a, c) => LeftRight(ev, a, c, left: true),
        ["RIGHT"] = (ev, a, c) => LeftRight(ev, a, c, left: false),
        ["MID"] = Mid,
        ["VALUE"] = Value,
        ["SUMIF"] = (ev, a, c) => IfAggregate(ev, a, c, Agg.Sum),
        ["AVERAGEIF"] = (ev, a, c) => IfAggregate(ev, a, c, Agg.Average),
        ["COUNTIF"] = CountIf,
        ["VLOOKUP"] = VLookup,
        ["MATCH"] = Match,
        ["INDEX"] = Index,
    };

    public static Operand Invoke(Evaluator ev, FuncNode f, Sheet ctx) =>
        Table.TryGetValue(f.Name, out var fn) ? fn(ev, f.Args, ctx) : V(CellValue.Error(ErrorCodes.Name));

    private static Operand V(CellValue v) => new(v);
    private static Operand ArgError() => V(CellValue.Error(ErrorCodes.Value));

    // ---------- Agregados ----------

    private enum Agg { Sum, Average, Min, Max, Product }

    /// <summary>
    /// Recorre los números de los argumentos: en rangos se ignoran texto y lógicos;
    /// en argumentos directos se convierten (o dan #VALUE!).
    /// </summary>
    private static bool ForEachNumber(Evaluator ev, Node[] args, Sheet ctx, Action<double> f, out CellValue error)
    {
        error = default;
        foreach (var arg in args)
        {
            var op = ev.Eval(arg, ctx);
            if (op.Range is { } range)
            {
                foreach (var v in ev.RangeValues(range))
                {
                    if (v.IsError) { error = v; return false; }
                    if (v.IsNumber) f(v.Number);
                }
            }
            else
            {
                var v = op.Value;
                if (v.IsBlank) continue;
                if (!ev.TryNumber(v, out var d, out error)) return false;
                f(d);
            }
        }
        return true;
    }

    private static Operand Aggregate(Evaluator ev, Node[] args, Sheet ctx, Agg agg)
    {
        double acc = agg switch { Agg.Min => double.MaxValue, Agg.Max => double.MinValue, Agg.Product => 1, _ => 0 };
        int count = 0;
        if (!ForEachNumber(ev, args, ctx, d =>
            {
                count++;
                acc = agg switch
                {
                    Agg.Min => Math.Min(acc, d),
                    Agg.Max => Math.Max(acc, d),
                    Agg.Product => acc * d,
                    _ => acc + d,
                };
            }, out var err))
            return V(err);

        return agg switch
        {
            Agg.Average => count == 0 ? V(CellValue.Error(ErrorCodes.Div0)) : V(CellValue.FromNumber(acc / count)),
            Agg.Min or Agg.Max when count == 0 => V(CellValue.FromNumber(0)),
            _ => V(CellValue.FromNumber(acc)),
        };
    }

    private static Operand Count(Evaluator ev, Node[] args, Sheet ctx)
    {
        int n = 0;
        foreach (var arg in args)
        {
            var op = ev.Eval(arg, ctx);
            if (op.Range is { } range)
            {
                foreach (var v in ev.RangeValues(range)) if (v.IsNumber) n++;
            }
            else if (op.Value.IsNumber || op.Value.IsBoolean ||
                     (op.Value.IsText && ValueParser.TryParseNumber(op.Value.Text, ev.Workbook.Culture, out _)))
                n++;
        }
        return V(CellValue.FromNumber(n));
    }

    private static Operand CountA(Evaluator ev, Node[] args, Sheet ctx)
    {
        int n = 0;
        foreach (var arg in args)
        {
            var op = ev.Eval(arg, ctx);
            if (op.Range is { } range)
            {
                foreach (var v in ev.RangeValues(range)) if (!v.IsBlank) n++;
            }
            else if (arg is not EmptyNode) n++;
        }
        return V(CellValue.FromNumber(n));
    }

    private static Operand CountBlank(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 1 || ev.Eval(args[0], ctx).Range is not { } range) return ArgError();
        long nonBlank = 0;
        foreach (var v in ev.RangeValues(range))
            if (!v.IsBlank && !(v.IsText && v.Text!.Length == 0)) nonBlank++;
        return V(CellValue.FromNumber((long)range.Height * range.Width - nonBlank));
    }

    // ---------- Lógicas ----------

    private static Operand If(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length is < 2 or > 3) return ArgError();
        var cond = ev.EvalScalar(args[0], ctx);
        if (!ev.TryBool(cond, out var b, out var err)) return V(err);
        if (b) return V(BlankToZero(ev.EvalScalar(args[1], ctx), args[1]));
        if (args.Length == 3) return V(BlankToZero(ev.EvalScalar(args[2], ctx), args[2]));
        return V(CellValue.FromBool(false));
    }

    private static CellValue BlankToZero(CellValue v, Node n) =>
        v.IsBlank && n is EmptyNode ? CellValue.FromNumber(0) : v;

    private static Operand IfError(Evaluator ev, Node[] args, Sheet ctx, string? only)
    {
        if (args.Length != 2) return ArgError();
        var v = ev.EvalScalar(args[0], ctx);
        if (v.IsError && (only is null || v.Text == only)) return V(ev.EvalScalar(args[1], ctx));
        return V(v);
    }

    private static Operand Logical(Evaluator ev, Node[] args, Sheet ctx, bool and)
    {
        if (args.Length == 0) return ArgError();
        bool result = and;
        bool any = false;
        foreach (var arg in args)
        {
            var op = ev.Eval(arg, ctx);
            IEnumerable<CellValue> values = op.Range is { } range ? ev.RangeValues(range) : [op.Value];
            foreach (var v in values)
            {
                if (v.IsError) return V(v);
                bool b;
                if (v.IsNumber || v.IsBoolean) b = v.Number != 0;
                else if (op.Range is null && v.IsText)
                {
                    if (!ValueParser.TryParseBool(v.Text, out b)) return ArgError();
                }
                else continue;
                any = true;
                result = and ? result && b : result || b;
            }
        }
        return any ? V(CellValue.FromBool(result)) : ArgError();
    }

    private static Operand Not(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 1) return ArgError();
        if (!ev.TryBool(ev.EvalScalar(args[0], ctx), out var b, out var err)) return V(err);
        return V(CellValue.FromBool(!b));
    }

    // ---------- Matemáticas ----------

    private static bool Num(Evaluator ev, Node n, Sheet ctx, out double d, out CellValue err) =>
        ev.TryNumber(ev.EvalScalar(n, ctx), out d, out err);

    private static Operand Math1(Evaluator ev, Node[] args, Sheet ctx, Func<double, double> f)
    {
        if (args.Length != 1) return ArgError();
        if (!Num(ev, args[0], ctx, out var x, out var err)) return V(err);
        return V(CellValue.FromNumber(f(x)));
    }

    private static Operand Math2(Evaluator ev, Node[] args, Sheet ctx, Func<double, double, double> f)
    {
        if (args.Length != 2) return ArgError();
        if (!Num(ev, args[0], ctx, out var x, out var e1)) return V(e1);
        if (!Num(ev, args[1], ctx, out var y, out var e2)) return V(e2);
        return V(CellValue.FromNumber(f(x, y)));
    }

    private static Operand Mod(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 2) return ArgError();
        if (!Num(ev, args[0], ctx, out var n, out var e1)) return V(e1);
        if (!Num(ev, args[1], ctx, out var d, out var e2)) return V(e2);
        if (d == 0) return V(CellValue.Error(ErrorCodes.Div0));
        return V(CellValue.FromNumber(n - d * Math.Floor(n / d)));
    }

    private static Operand Round(Evaluator ev, Node[] args, Sheet ctx, MidpointRounding mode, bool up = false)
    {
        if (args.Length is < 1 or > 2) return ArgError();
        if (!Num(ev, args[0], ctx, out var x, out var e1)) return V(e1);
        double digits = 0;
        if (args.Length == 2 && !Num(ev, args[1], ctx, out digits, out var e2)) return V(e2);
        int dg = (int)Math.Truncate(digits);
        double factor = Math.Pow(10, dg);
        double scaled = x * factor;
        // Corrige errores de representación (p. ej. 2.675 * 100 = 267.49999...).
        scaled = Math.Round(scaled, 9);
        double r;
        if (up) r = Math.Sign(scaled) * Math.Ceiling(Math.Abs(scaled));
        else if (mode == MidpointRounding.ToZero) r = Math.Truncate(scaled);
        else r = Math.Round(scaled, MidpointRounding.AwayFromZero);
        return V(CellValue.FromNumber(r / factor));
    }

    // ---------- Texto ----------

    private static Operand Concat(Evaluator ev, Node[] args, Sheet ctx)
    {
        var sb = new StringBuilder();
        foreach (var arg in args)
        {
            var op = ev.Eval(arg, ctx);
            IEnumerable<CellValue> values = op.Range is { } range ? ev.RangeValues(range) : [op.Value];
            foreach (var v in values)
            {
                if (v.IsError) return V(v);
                sb.Append(ev.ToText(v));
            }
        }
        return V(CellValue.FromText(sb.ToString()));
    }

    private static Operand Text1(Evaluator ev, Node[] args, Sheet ctx, Func<string, CellValue> f)
    {
        if (args.Length != 1) return ArgError();
        var v = ev.EvalScalar(args[0], ctx);
        if (v.IsError) return V(v);
        return V(f(ev.ToText(v)));
    }

    private static Operand LeftRight(Evaluator ev, Node[] args, Sheet ctx, bool left)
    {
        if (args.Length is < 1 or > 2) return ArgError();
        var v = ev.EvalScalar(args[0], ctx);
        if (v.IsError) return V(v);
        double n = 1;
        if (args.Length == 2 && !Num(ev, args[1], ctx, out n, out var err)) return V(err);
        if (n < 0) return ArgError();
        var s = ev.ToText(v);
        int k = (int)Math.Min(n, s.Length);
        return V(CellValue.FromText(left ? s[..k] : s[^k..]));
    }

    private static Operand Mid(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 3) return ArgError();
        var v = ev.EvalScalar(args[0], ctx);
        if (v.IsError) return V(v);
        if (!Num(ev, args[1], ctx, out var start, out var e1)) return V(e1);
        if (!Num(ev, args[2], ctx, out var len, out var e2)) return V(e2);
        if (start < 1 || len < 0) return ArgError();
        var s = ev.ToText(v);
        int st = (int)start - 1;
        if (st >= s.Length) return V(CellValue.FromText(""));
        return V(CellValue.FromText(s.Substring(st, (int)Math.Min(len, s.Length - st))));
    }

    private static Operand Value(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 1) return ArgError();
        var v = ev.EvalScalar(args[0], ctx);
        if (v.IsError) return V(v);
        if (v.IsNumber) return V(v);
        return ValueParser.TryParseNumber(ev.ToText(v), ev.Workbook.Culture, out var d)
            ? V(CellValue.FromNumber(d))
            : ArgError();
    }

    // ---------- Condicionales (SUMIF, COUNTIF...) ----------

    private static Func<CellValue, bool> BuildCriteria(Evaluator ev, CellValue criteria)
    {
        if (criteria.IsNumber || criteria.IsBoolean)
        {
            var target = criteria;
            return v => v.Kind == target.Kind && v.Number == target.Number;
        }
        var text = ev.ToText(criteria);
        string op = "=";
        foreach (var candidate in new[] { ">=", "<=", "<>", ">", "<", "=" })
        {
            if (text.StartsWith(candidate, StringComparison.Ordinal))
            {
                op = candidate;
                text = text[candidate.Length..];
                break;
            }
        }

        if (ValueParser.TryParseNumber(text, ev.Workbook.Culture, out var num))
        {
            return op switch
            {
                "=" => v => v.IsNumber && v.Number == num,
                "<>" => v => !(v.IsNumber && v.Number == num),
                ">" => v => v.IsNumber && v.Number > num,
                "<" => v => v.IsNumber && v.Number < num,
                ">=" => v => v.IsNumber && v.Number >= num,
                _ => v => v.IsNumber && v.Number <= num,
            };
        }

        if (op is "=" or "<>")
        {
            bool eq = op == "=";
            if (text.Length == 0) return v => (v.IsBlank || (v.IsText && v.Text!.Length == 0)) == eq;
            var regex = new Regex("^" + Regex.Escape(text).Replace(@"\*", ".*").Replace(@"\?", ".") + "$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return v => (!v.IsBlank && !v.IsError && regex.IsMatch(ev.ToText(v))) == eq;
        }

        var t = CellValue.FromText(text);
        return op switch
        {
            ">" => v => v.IsText && ev.Compare(v, t) > 0,
            "<" => v => v.IsText && ev.Compare(v, t) < 0,
            ">=" => v => v.IsText && ev.Compare(v, t) >= 0,
            _ => v => v.IsText && ev.Compare(v, t) <= 0,
        };
    }

    private static Operand CountIf(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length != 2 || ev.Eval(args[0], ctx).Range is not { } range) return ArgError();
        var crit = ev.EvalScalar(args[1], ctx);
        if (crit.IsError) return V(crit);
        var match = BuildCriteria(ev, crit);
        int n = 0;
        foreach (var v in ev.RangeValues(range)) if (match(v)) n++;
        // Celdas vacías más allá del rango usado (solo importan si el criterio acepta vacías).
        if (match(CellValue.Blank))
        {
            long used = (long)(range.LastRow - range.R1 + 1).Clamp0() * (range.LastCol - range.C1 + 1).Clamp0();
            n += (int)Math.Min(int.MaxValue, (long)range.Height * range.Width - used);
        }
        return V(CellValue.FromNumber(n));
    }

    private static int Clamp0(this int x) => Math.Max(0, x);

    private static Operand IfAggregate(Evaluator ev, Node[] args, Sheet ctx, Agg agg)
    {
        if (args.Length is < 2 or > 3 || ev.Eval(args[0], ctx).Range is not { } range) return ArgError();
        var crit = ev.EvalScalar(args[1], ctx);
        if (crit.IsError) return V(crit);
        var match = BuildCriteria(ev, crit);
        RangeRef target = range;
        if (args.Length == 3)
        {
            if (ev.Eval(args[2], ctx).Range is not { } sr) return ArgError();
            target = new RangeRef(sr.Sheet, sr.R1, sr.C1, sr.R1 + range.Height - 1, sr.C1 + range.Width - 1);
        }
        double sum = 0;
        int count = 0;
        int lastRow = range.LastRow, lastCol = range.LastCol;
        for (int r = range.R1; r <= lastRow; r++)
        {
            for (int c = range.C1; c <= lastCol; c++)
            {
                if (!match(ev.GetValue(range.Sheet, r, c))) continue;
                var v = ev.GetValue(target.Sheet, target.R1 + (r - range.R1), target.C1 + (c - range.C1));
                if (v.IsError) return V(v);
                if (v.IsNumber) { sum += v.Number; count++; }
            }
        }
        if (agg == Agg.Average)
            return count == 0 ? V(CellValue.Error(ErrorCodes.Div0)) : V(CellValue.FromNumber(sum / count));
        return V(CellValue.FromNumber(sum));
    }

    // ---------- Búsqueda ----------

    private static Operand VLookup(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length is < 3 or > 4) return ArgError();
        var key = ev.EvalScalar(args[0], ctx);
        if (key.IsError) return V(key);
        if (ev.Eval(args[1], ctx).Range is not { } table) return ArgError();
        if (!Num(ev, args[2], ctx, out var colD, out var e1)) return V(e1);
        bool approx = true;
        if (args.Length == 4 && args[3] is not EmptyNode)
        {
            if (!ev.TryBool(ev.EvalScalar(args[3], ctx), out approx, out var e2)) return V(e2);
        }
        int col = (int)colD;
        if (col < 1) return ArgError();
        if (col > table.Width) return V(CellValue.Error(ErrorCodes.Ref));

        int found = FindInVector(ev, key, table.Sheet, table.R1, table.LastRow, r => (r, table.C1), approx ? 1 : 0);
        if (found < 0) return V(CellValue.Error(ErrorCodes.NA));
        return V(ev.GetValue(table.Sheet, found, table.C1 + col - 1));
    }

    private static Operand Match(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length is < 2 or > 3) return ArgError();
        var key = ev.EvalScalar(args[0], ctx);
        if (key.IsError) return V(key);
        if (ev.Eval(args[1], ctx).Range is not { } range) return ArgError();
        double type = 1;
        if (args.Length == 3 && !Num(ev, args[2], ctx, out type, out var err)) return V(err);
        bool vertical = range.Width == 1;
        if (!vertical && range.Height != 1) return V(CellValue.Error(ErrorCodes.NA));
        int found = vertical
            ? FindInVector(ev, key, range.Sheet, range.R1, range.LastRow, r => (r, range.C1), Math.Sign(type))
            : FindInVector(ev, key, range.Sheet, range.C1, range.LastCol, c => (range.R1, c), Math.Sign(type));
        if (found < 0) return V(CellValue.Error(ErrorCodes.NA));
        return V(CellValue.FromNumber(found - (vertical ? range.R1 : range.C1) + 1));
    }

    /// <summary>mode 0 = exacta; 1 = mayor valor &lt;= clave (orden ascendente); -1 = menor valor &gt;= clave.</summary>
    private static int FindInVector(Evaluator ev, CellValue key, Sheet sheet, int from, int to,
        Func<int, (int r, int c)> pos, int mode)
    {
        Regex? wildcard = null;
        if (mode == 0 && key.IsText && (key.Text!.Contains('*') || key.Text.Contains('?')))
            wildcard = new Regex("^" + Regex.Escape(key.Text).Replace(@"\*", ".*").Replace(@"\?", ".") + "$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        int best = -1;
        for (int i = from; i <= to; i++)
        {
            var (r, c) = pos(i);
            var v = ev.GetValue(sheet, r, c);
            if (v.IsBlank || v.IsError) continue;
            if (mode == 0)
            {
                if (wildcard is not null ? v.IsText && wildcard.IsMatch(v.Text!) : SameType(v, key) && ev.Compare(v, key) == 0)
                    return i;
                continue;
            }
            if (!SameType(v, key)) continue;
            int cmp = ev.Compare(v, key);
            if (cmp == 0) return i;
            if (mode > 0) { if (cmp < 0) best = i; else break; }
            else { if (cmp > 0) best = i; else break; }
        }
        return best;
    }

    private static bool SameType(CellValue a, CellValue b) =>
        a.Kind == b.Kind || (a.IsNumber && b.IsBoolean) || (a.IsBoolean && b.IsNumber);

    private static Operand Index(Evaluator ev, Node[] args, Sheet ctx)
    {
        if (args.Length is < 2 or > 3 || ev.Eval(args[0], ctx).Range is not { } range) return ArgError();
        if (!Num(ev, args[1], ctx, out var rowD, out var e1)) return V(e1);
        double colD = 1;
        if (args.Length == 3 && !Num(ev, args[2], ctx, out colD, out var e2)) return V(e2);
        int row = (int)rowD, col = (int)colD;
        // INDEX(fila_unica, n) indexa por columna.
        if (args.Length == 2 && range.Height == 1) { col = row; row = 1; }
        if (row < 0 || col < 0 || row > range.Height || col > range.Width) return V(CellValue.Error(ErrorCodes.Ref));
        if (row == 0 || col == 0)
        {
            var sub = new RangeRef(range.Sheet,
                row == 0 ? range.R1 : range.R1 + row - 1, col == 0 ? range.C1 : range.C1 + col - 1,
                row == 0 ? range.R2 : range.R1 + row - 1, col == 0 ? range.C2 : range.C1 + col - 1);
            return new Operand(sub);
        }
        var cell = new RangeRef(range.Sheet, range.R1 + row - 1, range.C1 + col - 1, range.R1 + row - 1, range.C1 + col - 1);
        return new Operand(cell);
    }
}
