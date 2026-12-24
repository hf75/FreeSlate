using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Puts names into formulas for the cells they stand for, as Excel's Apply Names does. All rules were asked of Excel (tests/corpus/xlsx/questions/vba/vbacommands/02-apply-names):
/// a reference with a sheet before it stays, and so does one only a name with relative references would fit; of several names for the same cells the last one given counts;
/// a range that has no name has names put in for its corners.
/// </summary>
sealed class NameApplier : NodeRewriter
{
    readonly Worksheet sheet;
    readonly NameUse use;
    readonly Dictionary<RangeRef, string> exact = [];
    readonly List<(RangeRef Range, string Name)> rows = [], columns = [];

    /// <summary>A name that stands alone where that of the column (row) was left out, with what goes there where a range is taken as it is; null where nothing does.</summary>
    readonly Dictionary<Node, Node?> alone = new(ReferenceEqualityComparer.Instance);
    readonly HashSet<Node> undone = new(ReferenceEqualityComparer.Instance);

    /// <summary>Whether two names were put in for a cell.</summary>
    bool crossed;

    /// <summary>The parts of the formula that take one value out of several, as it was; those written anew stand here themselves.</summary>
    HashSet<Node> cut = [];

    int row, column;

    /// <summary>Within a part whose references are joined to a range.</summary>
    bool joined;

    /// <summary>Whether a formula of the older kind is read: only there one of the two names may be left out.</summary>
    bool cuts;

    /// <summary>Whether what is looked at now are the names that were left alone too early.</summary>
    bool second;

    public NameApplier(Worksheet sheet, IEnumerable<DefinedName> names, NameUse use)
    {
        (this.sheet, this.use) = (sheet, use);
        foreach (var name in names)
        {
            if (Cells(name) is not { } range)
                continue;
            exact[range] = name.Name;
            if (range is { Rows: 1, Columns: > 1 })
                rows.Add((range, name.Name));
            else if (range is { Rows: > 1, Columns: 1 })
                columns.Add((range, name.Name));
        }
    }

    /// <summary>The cells of the sheet a name stands for: one range, every part of it absolute.</summary>
    RangeRef? Cells(DefinedName name) =>
        name.Parts?.Root is RefNode { Sheet: { Book: null, First: { } first, Last: null } } cells && ReferenceEquals(sheet.Workbook.Sheet(first), sheet) && Absolute(cells) ? cells.Resolve(0, 0) : null;

    static bool Absolute(RefNode node) =>
        (node.Kind == RefKind.Columns || node.RowAbsolute1 && (node.Kind == RefKind.Cell || node.RowAbsolute2)) && (node.Kind == RefKind.Rows || node.ColumnAbsolute1 && (node.Kind == RefKind.Cell || node.ColumnAbsolute2));

    /// <summary>Puts the names into the formula of a cell.</summary>
    /// <param name="array">Whether an array formula is read.</param>
    /// <param name="entered">The formula as it is to be entered anew where names of rows and columns stand for a cell: Excel makes it one of today's, without an at sign before them, which spills where one of
    /// the two was left out (measured); null where it stays of its kind.</param>
    /// <returns>Null where nothing was replaced.</returns>
    public ParsedFormula? Apply(ParsedFormula formula, int row, int column, bool array, out string? entered)
    {
        (this.row, this.column, cuts, joined, second, entered) = (row, column, !array, false, false, null);
        alone.Clear();
        undone.Clear();
        crossed = false;
        var calculator = sheet.Workbook.Calculator;
        cut = cuts && rows.Count + columns.Count > 0 ? calculator.Cuts(formula, sheet, row, column) : [];
        var root = Visit(formula.Root);
        var made = new ParsedFormula(root, formula.Trailing);
        if (cuts && (alone.Count > 0 || crossed))
        {
            // One name is enough only where the formula takes one value out of the range.
            var now = calculator.Cuts(made, sheet, row, column);
            undone.UnionWith(alone.Keys.Where(n => !now.Contains(n)));
            if (undone.Count > 0)
            {
                second = true;
                root = Visit(root);
                made = new ParsedFormula(root, formula.Trailing);
                now = calculator.Cuts(made, sheet, row, column);
            }
            if (!now.IsSubsetOf(cut))
                entered = FormulaWriter.Show(made, row, column, Culture.EnUS, cut);
        }
        return ReferenceEquals(root, formula.Root) || FormulaWriter.Write(made, 0, 0) == FormulaWriter.Write(formula, 0, 0) ? null : made;
    }

    protected override Node? Instead(Node node)
    {
        if (node is not (BinaryNode { Op: BinaryOp.Range } or PostfixNode { Op: '#' }) || joined)
            return null;
        joined = true;
        try
        {
            return Visit(node);
        }
        finally
        {
            joined = false;
        }
    }

    protected override void Changed(Node was, Node now)
    {
        if (cut.Contains(was))
            cut.Add(now);
    }

    protected override Node Named(NameNode node)
    {
        if (!second || !undone.Contains(node))
            return node;
        return alone[node]!;
    }

    protected override Node Reference(RefNode node)
    {
        if (second || node.Sheet != null)
            return node;
        var range = node.Resolve(row, column);
        if (use.IgnoreRelativeAbsolute || Absolute(node))
        {
            if (exact.TryGetValue(range, out var name))
                return new NameNode(null, name) { Space = node.Space };
            if (range.IsSingleCell)
                return Crossed(node, range.First, joined, node);
        }
        if (range.IsSingleCell)
            return node;

        // The corners each by itself: C3:C4 becomes C3:(West Feb).
        var (first, last) = (Corner(node, false), Corner(node, true));
        Node Of(RefNode corner)
        {
            if (!use.IgnoreRelativeAbsolute && !Absolute(corner))
                return corner;
            var cell = corner.Resolve(row, column);
            return exact.TryGetValue(cell, out var name) ? new NameNode(null, name) : Crossed(corner, cell.First, true, corner);
        }
        var (left, right) = (Of(first), Of(last));
        if (ReferenceEquals(left, first) && ReferenceEquals(right, last))
            return node;
        left.Space = node.Space;
        return new BinaryNode(BinaryOp.Range, left, right, "");
    }

    /// <summary>A corner of a range as a cell of its own: that of whole columns stands in the first or last row, F$1048576.</summary>
    static RefNode Corner(RefNode node, bool last)
    {
        var (r, rows) = node.Kind == RefKind.Columns ? (last ? Grid.Rows - 1 : 0, true) : last ? (node.Row2, node.RowAbsolute2) : (node.Row1, node.RowAbsolute1);
        var (c, columns) = node.Kind == RefKind.Rows ? (last ? Grid.Columns - 1 : 0, true) : last ? (node.Column2, node.ColumnAbsolute2) : (node.Column1, node.ColumnAbsolute1);
        return new RefNode { Kind = RefKind.Cell, Row1 = r, Row2 = r, RowAbsolute1 = rows, RowAbsolute2 = rows, Column1 = c, Column2 = c, ColumnAbsolute1 = columns, ColumnAbsolute2 = columns };
    }

    /// <summary>The name of a cell's row and that of its column, the cells they have in common being the cell; one of them where the other may be left out.</summary>
    /// <param name="whole">Whether a range is taken as it is where the reference stands, so that neither may be left out, and the two are to be held together.</param>
    Node Crossed(RefNode node, CellRef cell, bool whole, Node otherwise)
    {
        if (!use.UseRowAndColumnNames)
            return otherwise;
        var across = rows.FindLast(r => r.Range.Contains(cell.Row, cell.Column)).Name;
        var down = columns.FindLast(c => c.Range.Contains(cell.Row, cell.Column)).Name;
        Node? both = null;
        if (across != null && down != null)
        {
            var (first, then) = use.ColumnFirst ? (down, across) : (across, down);
            both = new BinaryNode(BinaryOp.Intersect, new NameNode(null, first) { Space = whole ? "" : node.Space }, new NameNode(null, then), " ");
            crossed = true;
            if (whole)
                both = new ParenNode(both, "") { Space = node.Space };
        }
        if (!whole && cuts)
        {
            var one = use.OmitColumn && cell.Column == column && across != null ? across : use.OmitRow && cell.Row == row ? down : null;
            if (one != null)
            {
                var name = new NameNode(null, one) { Space = node.Space };
                alone[name] = both ?? otherwise;
                return name;
            }
        }
        return both ?? otherwise;
    }
}
