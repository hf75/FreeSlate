using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>What the error checks look for in a formula, read once for all the cells that share it.</summary>
sealed class CheckedFormula : NodeRewriter
{
    /// <summary>Functions that take a part of a column without asking for the cells beside it (measured with all functions Excel has).</summary>
    static readonly HashSet<string> Unasked = new(StringComparer.OrdinalIgnoreCase)
    {
        "SUMIF", "LOOKUP", "ROW", "ISBLANK", "DSUM", "OFFSET", "INDIRECT",
    };

    /// <summary>The references to cells, in their order; whether each stands where a range is asked for the cells beside it.</summary>
    public readonly List<(RefNode Cells, bool Asked)> References = [];

    /// <summary>The defined names (and the parameters of LET and LAMBDA, which look the same).</summary>
    public readonly List<NameNode> Names = [];

    /// <summary>The texts written into the formula.</summary>
    public readonly List<string> Texts = [];

    public readonly List<TableRefNode> Tables = [];

    /// <summary>Whether the formula calls the function NA, wherever it does.</summary>
    public bool CallsNA { get; private set; }

    /// <summary>The one reference that is all of the formula, with a sign before it or not; null for a formula that does more.</summary>
    public RefNode? Alone { get; }

    bool passive;

    public CheckedFormula(ParsedFormula formula)
    {
        Visit(formula.Root);
        var root = formula.Root;
        while (root is UnaryNode { Op: '-' or '+' } sign)
            root = sign.Operand;
        Alone = root as RefNode;
    }

    protected override Node? Instead(Node node)
    {
        switch (node)
        {
            case TextNode text:
                Texts.Add(text.Value);
                return null;
            case BinaryNode { Op: BinaryOp.Range } range when !passive:
                // A reference put together by a colon is none of the ranges that are asked.
                passive = true;
                Visit(range.Left);
                Visit(range.Right);
                passive = false;
                return node;
            case FunctionNode function:
                var name = Functions.Plain(function.Name);
                CallsNA |= name.Equals("NA", StringComparison.OrdinalIgnoreCase);
                if (passive || !Unasked.Contains(name))
                    return null;
                passive = true;
                foreach (var argument in function.Arguments)
                    Visit(argument);
                passive = false;
                return node;
            default:
                return null;
        }
    }

    protected override Node Reference(RefNode node)
    {
        References.Add((node, !passive));
        return node;
    }

    protected override Node Named(NameNode node)
    {
        Names.Add(node);
        return node;
    }

    protected override Node Table(TableRefNode table)
    {
        Tables.Add(table);
        return table;
    }
}
