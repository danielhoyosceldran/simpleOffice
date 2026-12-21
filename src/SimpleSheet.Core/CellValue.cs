using System.Globalization;

namespace SimpleSheet.Core;

public enum CellValueKind : byte { Blank, Number, Text, Boolean, Error }

public static class ErrorCodes
{
    public const string Div0 = "#DIV/0!";
    public const string Value = "#VALUE!";
    public const string Ref = "#REF!";
    public const string Name = "#NAME?";
    public const string NA = "#N/A";
    public const string Num = "#NUM!";
    public const string Null = "#NULL!";
    public const string Cycle = "#CYCLE!";
    public const string Syntax = "#ERROR!";

    public static readonly string[] All = [Div0, Value, Ref, Name, NA, Num, Null, Cycle, Syntax];
}

/// <summary>Valor calculado de una celda.</summary>
public readonly struct CellValue : IEquatable<CellValue>
{
    private CellValue(CellValueKind kind, double number, string? text)
    {
        Kind = kind;
        Number = number;
        Text = text;
    }

    public CellValueKind Kind { get; }
    public double Number { get; }
    /// <summary>Texto, o código de error si <see cref="Kind"/> es Error.</summary>
    public string? Text { get; }

    public static readonly CellValue Blank = default;

    public static CellValue FromNumber(double n) =>
        double.IsNaN(n) || double.IsInfinity(n) ? Error(ErrorCodes.Num) : new(CellValueKind.Number, n, null);

    public static CellValue FromText(string s) => new(CellValueKind.Text, 0, s);
    public static CellValue FromBool(bool b) => new(CellValueKind.Boolean, b ? 1 : 0, null);
    public static CellValue Error(string code) => new(CellValueKind.Error, 0, code);

    public bool IsBlank => Kind == CellValueKind.Blank;
    public bool IsNumber => Kind == CellValueKind.Number;
    public bool IsText => Kind == CellValueKind.Text;
    public bool IsBoolean => Kind == CellValueKind.Boolean;
    public bool IsError => Kind == CellValueKind.Error;
    public bool Boolean => Number != 0;

    public override string ToString() => Kind switch
    {
        CellValueKind.Blank => "",
        CellValueKind.Number => Number.ToString(CultureInfo.InvariantCulture),
        CellValueKind.Boolean => Boolean ? "TRUE" : "FALSE",
        _ => Text ?? "",
    };

    public bool Equals(CellValue other) => Kind == other.Kind && Number.Equals(other.Number) && Text == other.Text;
    public override bool Equals(object? obj) => obj is CellValue v && Equals(v);
    public override int GetHashCode() => HashCode.Combine(Kind, Number, Text);
}
