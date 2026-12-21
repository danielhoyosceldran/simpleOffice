using System.Globalization;
using System.Text;

namespace SimpleSheet.Core.Formulas;

public sealed class FormulaParseException(string message) : Exception(message);

/// <summary>Analizador descendente recursivo para fórmulas estilo Excel.</summary>
internal sealed class FormulaParser
{
    private enum Kind { End, Number, String, Bool, Error, Ref, Func, Op, LParen, RParen, Sep }

    private readonly record struct Token(Kind Kind, string Text = "", double Number = 0, Node? Node = null);

    private readonly string _s;
    private int _pos;
    private Token _tok;

    private FormulaParser(string s) => _s = s;

    public static Node Parse(string formula)
    {
        var p = new FormulaParser(formula);
        p.Next();
        var node = p.ParseComparison();
        if (p._tok.Kind != Kind.End) throw new FormulaParseException($"Símbolo inesperado en la posición {p._pos}");
        return node;
    }

    // ---------- Gramática ----------

    private Node ParseComparison()
    {
        var left = ParseConcat();
        while (_tok.Kind == Kind.Op && _tok.Text is "=" or "<>" or "<" or ">" or "<=" or ">=")
        {
            var op = _tok.Text;
            Next();
            left = new BinaryNode(op, left, ParseConcat());
        }
        return left;
    }

    private Node ParseConcat()
    {
        var left = ParseAdditive();
        while (IsOp("&"))
        {
            Next();
            left = new BinaryNode("&", left, ParseAdditive());
        }
        return left;
    }

    private Node ParseAdditive()
    {
        var left = ParseMultiplicative();
        while (IsOp("+") || IsOp("-"))
        {
            var op = _tok.Text;
            Next();
            left = new BinaryNode(op, left, ParseMultiplicative());
        }
        return left;
    }

    private Node ParseMultiplicative()
    {
        var left = ParsePower();
        while (IsOp("*") || IsOp("/"))
        {
            var op = _tok.Text;
            Next();
            left = new BinaryNode(op, left, ParsePower());
        }
        return left;
    }

    private Node ParsePower()
    {
        var left = ParseUnary();
        while (IsOp("^"))
        {
            Next();
            left = new BinaryNode("^", left, ParseUnary());
        }
        return left;
    }

    private Node ParseUnary()
    {
        if (IsOp("-") || IsOp("+"))
        {
            char op = _tok.Text[0];
            Next();
            return new UnaryNode(op, ParseUnary());
        }
        return ParsePostfix();
    }

    private Node ParsePostfix()
    {
        var node = ParsePrimary();
        while (IsOp("%"))
        {
            Next();
            node = new PercentNode(node);
        }
        return node;
    }

    private Node ParsePrimary()
    {
        var t = _tok;
        switch (t.Kind)
        {
            case Kind.Number: Next(); return new NumberNode(t.Number);
            case Kind.String: Next(); return new StringNode(t.Text);
            case Kind.Bool: Next(); return new BoolNode(t.Text == "TRUE");
            case Kind.Error: Next(); return new ErrorNode(t.Text);
            case Kind.Ref: Next(); return t.Node!;
            case Kind.LParen:
            {
                Next();
                var inner = ParseComparison();
                Expect(Kind.RParen);
                return inner;
            }
            case Kind.Func:
            {
                Next();
                var args = new List<Node>();
                if (_tok.Kind == Kind.RParen)
                {
                    Next();
                    return new FuncNode(t.Text, []);
                }
                while (true)
                {
                    args.Add(_tok.Kind is Kind.Sep or Kind.RParen ? new EmptyNode() : ParseComparison());
                    if (_tok.Kind == Kind.Sep) { Next(); continue; }
                    if (_tok.Kind == Kind.RParen) { Next(); break; }
                    throw new FormulaParseException("Se esperaba ',' o ')'");
                }
                return new FuncNode(t.Text, args.ToArray());
            }
            default:
                throw new FormulaParseException("Expresión incompleta");
        }
    }

    private bool IsOp(string op) => _tok.Kind == Kind.Op && _tok.Text == op;

    private void Expect(Kind kind)
    {
        if (_tok.Kind != kind) throw new FormulaParseException($"Se esperaba {kind}");
        Next();
    }

    // ---------- Léxico ----------

    private void Next() => _tok = Lex();

    private Token Lex()
    {
        while (_pos < _s.Length && char.IsWhiteSpace(_s[_pos])) _pos++;
        if (_pos >= _s.Length) return new Token(Kind.End);
        char ch = _s[_pos];

        if (char.IsAsciiDigit(ch) || (ch == '.' && _pos + 1 < _s.Length && char.IsAsciiDigit(_s[_pos + 1])))
            return LexNumber();

        switch (ch)
        {
            case '"': return LexString();
            case '#': return LexError();
            case '(': _pos++; return new Token(Kind.LParen);
            case ')': _pos++; return new Token(Kind.RParen);
            case ',' or ';': _pos++; return new Token(Kind.Sep);
            case '<':
                if (Peek(1) == '=') { _pos += 2; return new Token(Kind.Op, "<="); }
                if (Peek(1) == '>') { _pos += 2; return new Token(Kind.Op, "<>"); }
                _pos++; return new Token(Kind.Op, "<");
            case '>':
                if (Peek(1) == '=') { _pos += 2; return new Token(Kind.Op, ">="); }
                _pos++; return new Token(Kind.Op, ">");
            case '+' or '-' or '*' or '/' or '^' or '&' or '=' or '%':
                _pos++;
                return new Token(Kind.Op, ch.ToString());
            case '\'':
                return LexQuotedSheetRef();
        }

        if (char.IsAsciiLetter(ch) || ch == '_' || ch == '$')
            return LexWord();

        throw new FormulaParseException($"Carácter no válido '{ch}'");
    }

    private char Peek(int offset) => _pos + offset < _s.Length ? _s[_pos + offset] : '\0';

    private Token LexNumber()
    {
        int start = _pos;
        while (_pos < _s.Length && char.IsAsciiDigit(_s[_pos])) _pos++;
        if (_pos < _s.Length && _s[_pos] == '.')
        {
            _pos++;
            while (_pos < _s.Length && char.IsAsciiDigit(_s[_pos])) _pos++;
        }
        if (_pos < _s.Length && (_s[_pos] is 'e' or 'E'))
        {
            int save = _pos;
            _pos++;
            if (_pos < _s.Length && (_s[_pos] is '+' or '-')) _pos++;
            if (_pos < _s.Length && char.IsAsciiDigit(_s[_pos]))
                while (_pos < _s.Length && char.IsAsciiDigit(_s[_pos])) _pos++;
            else _pos = save;
        }
        var text = _s.AsSpan(start, _pos - start);
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var n))
            throw new FormulaParseException("Número no válido");
        return new Token(Kind.Number, Number: n);
    }

    private Token LexString()
    {
        var sb = new StringBuilder();
        _pos++;
        while (true)
        {
            if (_pos >= _s.Length) throw new FormulaParseException("Falta cerrar comillas");
            char ch = _s[_pos++];
            if (ch == '"')
            {
                if (_pos < _s.Length && _s[_pos] == '"') { sb.Append('"'); _pos++; continue; }
                break;
            }
            sb.Append(ch);
        }
        return new Token(Kind.String, sb.ToString());
    }

    private Token LexError()
    {
        foreach (var code in ErrorCodes.All)
        {
            if (string.Compare(_s, _pos, code, 0, code.Length, StringComparison.OrdinalIgnoreCase) == 0)
            {
                _pos += code.Length;
                return new Token(Kind.Error, code);
            }
        }
        throw new FormulaParseException("Error desconocido");
    }

    private Token LexQuotedSheetRef()
    {
        var sb = new StringBuilder();
        _pos++;
        while (true)
        {
            if (_pos >= _s.Length) throw new FormulaParseException("Falta cerrar comilla simple");
            char ch = _s[_pos++];
            if (ch == '\'')
            {
                if (_pos < _s.Length && _s[_pos] == '\'') { sb.Append('\''); _pos++; continue; }
                break;
            }
            sb.Append(ch);
        }
        if (Peek(0) != '!') throw new FormulaParseException("Se esperaba '!'");
        _pos++;
        var node = TryReadRef(sb.ToString()) ?? throw new FormulaParseException("Referencia no válida");
        return new Token(Kind.Ref, Node: node);
    }

    private static bool IsIdentChar(char c) => char.IsAsciiLetterOrDigit(c) || c is '_' or '.';

    private Token LexWord()
    {
        int start = _pos;

        // ¿Hoja!Referencia?
        if (_s[_pos] != '$')
        {
            int p = _pos;
            while (p < _s.Length && IsIdentChar(_s[p])) p++;
            if (p < _s.Length && _s[p] == '!')
            {
                var sheet = _s[_pos..p];
                _pos = p + 1;
                var r = TryReadRef(sheet) ?? throw new FormulaParseException("Referencia no válida");
                return new Token(Kind.Ref, Node: r);
            }
        }

        // ¿Referencia A1, A1:B2 o A:B?
        var refNode = TryReadRef(null);
        if (refNode is not null)
        {
            char next = Peek(0);
            if (!IsIdentChar(next) && next != '(') return new Token(Kind.Ref, Node: refNode);
            _pos = start;
        }

        if (_s[_pos] == '$') throw new FormulaParseException("Referencia no válida");
        while (_pos < _s.Length && IsIdentChar(_s[_pos])) _pos++;
        var word = _s[start.._pos].ToUpperInvariant();
        int q = _pos;
        while (q < _s.Length && char.IsWhiteSpace(_s[q])) q++;
        if (q < _s.Length && _s[q] == '(')
        {
            _pos = q + 1;
            return new Token(Kind.Func, word);
        }
        if (word is "TRUE" or "FALSE") return new Token(Kind.Bool, word);
        return new Token(Kind.Error, ErrorCodes.Name);
    }

    /// <summary>Intenta leer A1, $A$1, A1:B2 o A:B. Devuelve null y deja la posición intacta si no puede.</summary>
    private RangeNode? TryReadRef(string? sheet)
    {
        int start = _pos;
        if (!TryReadCellPart(out int r1, out int c1, out bool hasRow1))
        {
            _pos = start;
            return null;
        }
        if (hasRow1)
        {
            if (Peek(0) == ':')
            {
                int save = _pos;
                _pos++;
                if (TryReadCellPart(out int r2, out int c2, out bool hasRow2) && hasRow2)
                    return new RangeNode(sheet, Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2));
                _pos = save;
            }
            return new RangeNode(sheet, r1, c1, r1, c1);
        }
        // Columna completa: A:B
        if (Peek(0) == ':')
        {
            _pos++;
            if (TryReadCellPart(out _, out int c2, out bool hasRow2) && !hasRow2)
                return new RangeNode(sheet, 0, Math.Min(c1, c2), CellAddress.MaxRows - 1, Math.Max(c1, c2));
        }
        _pos = start;
        return null;
    }

    private bool TryReadCellPart(out int row, out int col, out bool hasRow)
    {
        row = 0; col = 0; hasRow = false;
        int p = _pos;
        if (p < _s.Length && _s[p] == '$') p++;
        int ls = p;
        while (p < _s.Length && char.IsAsciiLetter(_s[p])) p++;
        if (p == ls || !CellAddress.TryParseColumn(_s.AsSpan(ls, p - ls), out col)) return false;
        if (p < _s.Length && _s[p] == '$') p++;
        int ds = p;
        while (p < _s.Length && char.IsAsciiDigit(_s[p])) p++;
        if (p > ds)
        {
            if (!int.TryParse(_s.AsSpan(ds, p - ds), NumberStyles.None, CultureInfo.InvariantCulture, out int r) ||
                r < 1 || r > CellAddress.MaxRows) return false;
            row = r - 1;
            hasRow = true;
        }
        else if (_s[p - 1] == '$') return false;
        _pos = p;
        return true;
    }
}
