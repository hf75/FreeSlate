namespace FreeSlate.Xlsx.Formulas;

/// <summary>Formulas Excel calculates every time it calculates: what it marks in a file with ca="1".</summary>
static class Volatility
{
    /// <summary>
    /// Whether a formula calls a function Excel calculates every time (TODAY, NOW, RAND, OFFSET, INDIRECT, CELL, INFO
    /// and the like) or one it does not know (_xludf.): Excel marks such a cell in the file to be calculated always
    /// (measured: TODAY()-TODAY(), OFFSET(A1,0,0) and _xludf.SUM(1,2) have ca="1", 1+2 has not); so with RTD, which the
    /// engine calculates where a value came, and with what another program gives. False for a text that is no formula.
    /// </summary>
    /// <param name="book">The workbook the formula stands in, by the numbers of whose links it names what other programs give.</param>
    public static bool Calls(string text, int row, int column, Workbook? book = null)
    {
        Node root;
        try
        {
            root = FormulaParser.Parse(text, row, column).Root;
        }
        catch (FormatException)
        {
            return false;
        }
        var stack = new Stack<Node>();
        stack.Push(root);
        while (stack.TryPop(out var node))
        {
            switch (node)
            {
                case FunctionNode function:
                    if (function.Name.StartsWith("_xludf.", StringComparison.OrdinalIgnoreCase) || function.Name.Equals("RTD", StringComparison.OrdinalIgnoreCase)
                        || Calc.Functions.Find(function.Name) is { } known && (known.Flags & Calc.FunctionFlags.Volatile) != 0)
                        return true;
                    foreach (var argument in function.Arguments)
                        stack.Push(argument);
                    break;
                case NameNode { Sheet.Book: { } link } when book?.Links.Book(link) is { Kind: LinkSourceKind.Dde }:
                    return true;
                case CallNode call:
                    stack.Push(call.Target);
                    foreach (var argument in call.Arguments)
                        stack.Push(argument);
                    break;
                case BinaryNode binary:
                    stack.Push(binary.Left);
                    stack.Push(binary.Right);
                    break;
                case UnaryNode unary:
                    stack.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    stack.Push(postfix.Operand);
                    break;
                case ParenNode paren:
                    stack.Push(paren.Inner);
                    break;
            }
        }
        return false;
    }
}
