using System.Text;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// Writes a formula read into its parts as text again, for the cell that asks: at the cell it was written for it reads
/// as it was written, character by character; at another cell its relative references point elsewhere.
/// </summary>
static class FormulaWriter
{
    public static string Write(ParsedFormula formula, int row, int column)
    {
        var text = new StringBuilder();
        Write(text, formula.Root, row, column);
        return text.Append(formula.Trailing).ToString();
    }

    static void Write(StringBuilder text, Node node, int row, int column)
    {
        text.Append(node.Space);
        switch (node)
        {
            case NumberNode number:
                text.Append(number.Text);
                break;
            case TextNode value:
                text.Append('"').Append(value.Value.Replace("\"", "\"\"")).Append('"');
                break;
            case LogicalNode logical:
                text.Append(logical.Text);
                break;
            case ErrorNode error:
                text.Append(error.Text);
                break;
            case ArrayNode array:
                text.Append('{');
                for (var i = 0; i < array.Texts.Length; i++)
                {
                    if (i > 0)
                        text.Append(i % array.Columns == 0 ? ';' : ',');
                    text.Append(array.Texts[i]);
                }
                text.Append('}');
                break;
            case UnaryNode unary:
                text.Append(unary.Op);
                Write(text, unary.Operand, row, column);
                break;
            case PostfixNode postfix:
                Write(text, postfix.Operand, row, column);
                text.Append(postfix.OpSpace).Append(postfix.Op);
                break;
            case BinaryNode binary:
                // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                var chain = new Stack<BinaryNode>();
                Node first = binary;
                while (first is BinaryNode link)
                {
                    chain.Push(link);
                    first = link.Left;
                }
                Write(text, first, row, column);
                while (chain.TryPop(out var link))
                {
                    text.Append(link.OpSpace).Append(Operator(link.Op));
                    Write(text, link.Right, row, column);
                }
                break;
            case ParenNode paren:
                text.Append('(');
                Write(text, paren.Inner, row, column);
                text.Append(paren.CloseSpace).Append(')');
                break;
            case MissingNode:
                break;
            case FunctionNode function:
                text.Append(function.Name);
                Arguments(text, function.Arguments, function.Gaps, function.CloseSpace, row, column);
                break;
            case CallNode call:
                Write(text, call.Target, row, column);
                Arguments(text, call.Arguments, call.Gaps, call.CloseSpace, row, column);
                break;
            case RefNode reference:
                Reference(text, reference, row, column);
                break;
            case NameNode name:
                if (name.Sheet != null)
                    text.Append(name.Sheet.Text).Append('!');
                text.Append(name.Name);
                break;
            case TableRefNode table:
                text.Append(table.Table).Append(table.Specifier);
                break;
            default:
                throw new InvalidOperationException($"A formula part of an unknown kind: {node.GetType().Name}");
        }
    }

    static void Arguments(StringBuilder text, Node[] arguments, string[]? gaps, string close, int row, int column)
    {
        text.Append('(');
        for (var i = 0; i < arguments.Length; i++)
        {
            if (i > 0)
            {
                if (gaps != null && i - 1 < gaps.Length)
                    text.Append(gaps[i - 1]);
                text.Append(',');
            }
            Write(text, arguments[i], row, column);
        }
        text.Append(close).Append(')');
    }

    static string Operator(BinaryOp op) => op switch
    {
        BinaryOp.Equal => "=",
        BinaryOp.NotEqual => "<>",
        BinaryOp.Less => "<",
        BinaryOp.LessEqual => "<=",
        BinaryOp.Greater => ">",
        BinaryOp.GreaterEqual => ">=",
        BinaryOp.Concat => "&",
        BinaryOp.Add => "+",
        BinaryOp.Subtract => "-",
        BinaryOp.Multiply => "*",
        BinaryOp.Divide => "/",
        BinaryOp.Power => "^",
        BinaryOp.Union => ",",
        BinaryOp.Range => ":",
        _ => "",
    };

    static void Reference(StringBuilder text, RefNode reference, int row, int column)
    {
        if (reference.Sheet != null)
            text.Append(reference.Sheet.Text).Append('!');
        var (r1, r1Absolute) = (RefNode.At(reference.Row1, reference.RowAbsolute1, row, Grid.Rows), reference.RowAbsolute1);
        var (r2, r2Absolute) = (RefNode.At(reference.Row2, reference.RowAbsolute2, row, Grid.Rows), reference.RowAbsolute2);
        var (c1, c1Absolute) = (RefNode.At(reference.Column1, reference.ColumnAbsolute1, column, Grid.Columns), reference.ColumnAbsolute1);
        var (c2, c2Absolute) = (RefNode.At(reference.Column2, reference.ColumnAbsolute2, column, Grid.Columns), reference.ColumnAbsolute2);
        // Moved to another cell the corners may have changed sides: the smaller coordinate is written first, each with its own dollar sign.
        if (r1 > r2)
            (r1, r1Absolute, r2, r2Absolute) = (r2, r2Absolute, r1, r1Absolute);
        if (c1 > c2)
            (c1, c1Absolute, c2, c2Absolute) = (c2, c2Absolute, c1, c1Absolute);
        switch (reference.Kind)
        {
            case RefKind.Cell:
                Column(text, c1, c1Absolute);
                Row(text, r1, r1Absolute);
                break;
            case RefKind.Area:
                Column(text, c1, c1Absolute);
                Row(text, r1, r1Absolute);
                text.Append(':');
                Column(text, c2, c2Absolute);
                Row(text, r2, r2Absolute);
                break;
            case RefKind.Columns:
                Column(text, c1, c1Absolute);
                text.Append(':');
                Column(text, c2, c2Absolute);
                break;
            default:
                Row(text, r1, r1Absolute);
                text.Append(':');
                Row(text, r2, r2Absolute);
                break;
        }
    }

    static void Column(StringBuilder text, int column, bool absolute)
    {
        if (absolute)
            text.Append('$');
        Span<char> letters = stackalloc char[4];
        text.Append(letters[..CellRef.WriteColumn(letters, column)]);
    }

    static void Row(StringBuilder text, int row, bool absolute)
    {
        if (absolute)
            text.Append('$');
        text.Append(row + 1);
    }
}
