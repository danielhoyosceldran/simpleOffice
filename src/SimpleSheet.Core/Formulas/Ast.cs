namespace SimpleSheet.Core.Formulas;

internal abstract record Node;
internal sealed record NumberNode(double Value) : Node;
internal sealed record StringNode(string Value) : Node;
internal sealed record BoolNode(bool Value) : Node;
internal sealed record ErrorNode(string Code) : Node;
internal sealed record EmptyNode : Node;
/// <summary>Referencia a rango (una celda es un rango 1x1). R2/C2 inclusivos.</summary>
internal sealed record RangeNode(string? SheetName, int R1, int C1, int R2, int C2) : Node;
internal sealed record UnaryNode(char Op, Node Operand) : Node;
internal sealed record PercentNode(Node Operand) : Node;
internal sealed record BinaryNode(string Op, Node Left, Node Right) : Node;
internal sealed record FuncNode(string Name, Node[] Args) : Node;
