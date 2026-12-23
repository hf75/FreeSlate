using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>
/// The single cells a formula takes as values and not as the references they are: beside an operator, as the whole
/// formula, for an argument that is one value (LEN, the condition of IF), whether or not the calculation comes by. Not
/// those behind an at sign nor those a function is given as cells: the arguments of SUM, AND, CHOOSE, INDEX, N. Names
/// come along wherever they stand.
/// </summary>
static class TakenValues
{
    /// <param name="value">Whether the whole formula is taken as a value; a list's is not.</param>
    public static List<Node> Of(ParsedFormula formula, bool value = true)
    {
        var found = new List<Node>();
        Collect(formula.Root, value, found);
        return found;
    }

    static void Collect(Node node, bool value, List<Node> found)
    {
        switch (node)
        {
            case NameNode:
                found.Add(node);
                break;
            case RefNode { Kind: RefKind.Cell } when value:
                found.Add(node);
                break;
            case ParenNode paren:
                Collect(paren.Inner, value, found);
                break;
            case UnaryNode sign:
                Collect(sign.Operand, sign.Op != '@', found);
                break;
            case PostfixNode postfix:
                Collect(postfix.Operand, postfix.Op == '%', found);
                break;
            case BinaryNode:
                // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                var right = new Stack<(Node Part, bool Value)>();
                while (node is BinaryNode two)
                {
                    value = two.Op is not (BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect);
                    right.Push((two.Right, value));
                    node = two.Left;
                }
                Collect(node, value, found);
                while (right.TryPop(out var next))
                    Collect(next.Part, next.Value, found);
                break;
            case FunctionNode call:
                var function = Functions.Find(call.Name);
                for (var i = 0; i < call.Arguments.Length; i++)
                    Collect(call.Arguments[i], function?.Class(i) is 'v' or 'V' or 'T' or 't' or 'w', found);
                break;
        }
    }
}
