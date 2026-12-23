using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>What the error checks look for in a formula, read once for all the cells that share it.</summary>
sealed class CheckedFormula : NodeRewriter
{
    /// <summary>The references to cells of one sheet, in their order; whether each is one of two that meet in the cells they share (A1:A9 A5:C5).</summary>
    public readonly List<(RefNode Cells, bool Meets)> References = [];

    /// <summary>The references to cells of several sheets (Jan:Dec!B2).</summary>
    public readonly List<RefNode> Spans = [];

    /// <summary>
    /// What names cells otherwise: defined names (and the parameters of LET and LAMBDA, which look the same), parts of
    /// tables, the cells two ranges share.
    /// </summary>
    public readonly List<Node> Others = [];

    bool meets;

    /// <summary>Whether the formula holds an array of constants.</summary>
    public bool HoldsArrays { get; private set; }

    /// <summary>The texts written into the formula.</summary>
    public readonly List<string> Texts = [];

    /// <summary>Whether the formula calls the function NA, wherever it does.</summary>
    public bool CallsNA { get; private set; }

    /// <summary>
    /// Whether the formula calls SUMIF or LOOKUP: such a formula is asked for no cells beside its ranges, whatever else
    /// it does (measured with every function Excel has: =SUM(C2:C8)+SUMIF(D5,1) is not, one with COUNTIF, SUMIFS or
    /// VLOOKUP is).
    /// </summary>
    public bool FitsRanges { get; private set; }

    /// <summary>Whether the formula names cells of a sheet or anything but cells.</summary>
    public bool NamesMore => Others.Count > 0 || Spans.Count > 0 || References.Exists(r => r.Cells.Sheet != null);

    /// <summary>The one reference that is all of the formula, with one sign before it or none (=A1, =-A1; not =--A1, =(A1), =@A1); null for a formula that does more.</summary>
    public RefNode? Alone { get; }

    public CheckedFormula(ParsedFormula formula)
    {
        Visit(formula.Root);
        Alone = (formula.Root is UnaryNode { Op: '-' or '+' } sign ? sign.Operand : formula.Root) as RefNode;
    }

    protected override Node? Instead(Node node)
    {
        switch (node)
        {
            case TextNode text:
                Texts.Add(text.Value);
                return null;
            case ArrayNode:
                HoldsArrays = true;
                return null;
            case BinaryNode { Op: BinaryOp.Intersect } shared when !meets:
                Others.Add(node);
                meets = true;
                Visit(shared.Left);
                Visit(shared.Right);
                meets = false;
                return node;
            case FunctionNode function:
                var name = Functions.Plain(function.Name);
                CallsNA |= name.Equals("NA", StringComparison.OrdinalIgnoreCase);
                FitsRanges |= name.Equals("SUMIF", StringComparison.OrdinalIgnoreCase) || name.Equals("LOOKUP", StringComparison.OrdinalIgnoreCase);
                return null;
            default:
                return null;
        }
    }

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet is { Last: not null })
            Spans.Add(node);
        else
            References.Add((node, meets));
        return node;
    }

    protected override Node Named(NameNode node)
    {
        if (!meets)
            Others.Add(node);
        return node;
    }

    protected override Node Table(TableRefNode table)
    {
        if (!meets)
            Others.Add(table);
        return table;
    }
}
