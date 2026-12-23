using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// A reference whose cells a change takes, all of them or those at an edge: rows and columns taken out, cells written over by
/// others that were moved. A log keeps it beside the change (undo, 18.11.1.25), so that rejecting the change gives the
/// formula its cells again.
/// </summary>
sealed record LostReference
{
    /// <summary>The sheet of the formula and its cell before the change; for a defined name, the sheet the name belongs to.</summary>
    public Worksheet? Sheet { get; init; }
    public CellRef Cell { get; init; }

    /// <summary>The defined name whose formula it is; null for a cell's.</summary>
    public string? Name { get; init; }

    /// <summary>The cells the reference named before the change, and which of its coordinates are written with a dollar sign.</summary>
    public required RangeRef Area { get; init; }
    public required RefNode Written { get; init; }

    /// <summary>Whether the reference names its sheet.</summary>
    public bool Prefixed { get; init; }

    /// <summary>The place of the reference among the tokens of its formula, counted from 0; -1 where it is not known.</summary>
    public int Token { get; init; } = -1;

    /// <summary>Whether the reference stands where a value is wanted, for one beside an operator.</summary>
    public bool Valued { get; init; }

    /// <summary>Its place among the references of its formula, counted from 0, the sheet of its cells and whether all of them were taken: known of a formula that was looked at, not of what a log tells.</summary>
    public int Operand { get; init; } = -1;
    public Worksheet? On { get; init; }
    public bool Whole { get; init; }

    /// <summary>What Excel writes for a place it does not say: it says few (measured: that of a reference that is the first of several operands).</summary>
    const int NoToken = 65535;

    /// <summary>The element of a log, in the order and with the words Excel writes it (measured).</summary>
    public XElement Element(XNamespace main, Func<Worksheet, int> number)
    {
        var bare = new RefNode
        {
            Kind = Written.Kind == RefKind.Cell ? RefKind.Cell : RefKind.Area, RowAbsolute1 = true, RowAbsolute2 = true, ColumnAbsolute1 = true, ColumnAbsolute2 = true,
            Row1 = Area.Row, Row2 = Area.LastRow, Column1 = Area.Column, Column2 = Area.LastColumn,
        };
        var text = Area.IsSingleCell ? Corner(Area.First, Written.ColumnAbsolute1, Written.RowAbsolute1)
            : Corner(Area.First, Written.ColumnAbsolute1, Written.RowAbsolute1) + ":" + Corner(Area.Last, Written.ColumnAbsolute2, Written.RowAbsolute2);
        return new XElement(main + "undo", new XAttribute("index", Token is >= 0 and < NoToken ? Token : NoToken), new XAttribute("exp", bare.Kind == RefKind.Cell ? "ref" : "area"),
            Prefixed ? new XAttribute("ref3D", "1") : null, Valued ? new XAttribute("v", "1") : null, new XAttribute("dr", text), Name != null ? new XAttribute("dn", Name) : null,
            Name == null ? new XAttribute("r", Cell.ToString()) : null, Sheet != null ? new XAttribute("sId", number(Sheet)) : null);
    }

    static string Corner(CellRef cell, bool columnAbsolute, bool rowAbsolute) =>
        (columnAbsolute ? "$" : "") + CellRef.ColumnName(cell.Column) + (rowAbsolute ? "$" : "") + (cell.Row + 1).ToString(CultureInfo.InvariantCulture);

    /// <summary>What an element of a log says; null where it names no reference to cells.</summary>
    public static LostReference? Read(XElement element, IReadOnlyDictionary<int, Worksheet> sheets)
    {
        if ((string?)element.Attribute("exp") is not ("ref" or "area") || (string?)element.Attribute("dr") is not { Length: > 0 and < 64 } text
            || FormulaParser.TryParse(text, 0, 0) is not { Root: RefNode { Sheet: null } node })
            return null;
        var name = (string?)element.Attribute("dn");
        var sheet = sheets.GetValueOrDefault(ChangeLog.Number(element, "sId"));
        if (name == null && (sheet == null || !CellRef.TryParse((string?)element.Attribute("r"), out _)))
            return null;
        _ = CellRef.TryParse((string?)element.Attribute("r"), out var cell);
        // An area of one cell is written as the cell (exp="area" dr="A4" for A4:A4).
        if (node.Kind == RefKind.Cell && (string?)element.Attribute("exp") == "area")
        {
            node = new RefNode
            {
                Kind = RefKind.Area, Row1 = node.Row1, Row2 = node.Row1, Column1 = node.Column1, Column2 = node.Column1, RowAbsolute1 = node.RowAbsolute1, RowAbsolute2 = node.RowAbsolute1,
                ColumnAbsolute1 = node.ColumnAbsolute1, ColumnAbsolute2 = node.ColumnAbsolute1,
            };
        }
        var token = ChangeLog.Number(element, "index");
        return new LostReference
        {
            Sheet = sheet, Cell = cell, Name = name, Area = node.Resolve(0, 0), Written = node, Prefixed = ChangeLog.Flag(element, "ref3D"),
            Token = token == NoToken ? -1 : token, Valued = ChangeLog.Flag(element, "v"),
        };
    }

    /// <summary>The reference to an area, with the dollar signs this one had, for a formula in a cell (the first cell for a name).</summary>
    public RefNode For(RangeRef area, SheetPrefix? prefix, string space, int row, int column)
    {
        var kind = Written.Kind == RefKind.Cell && area.IsSingleCell ? RefKind.Cell : area.IsWholeRows ? RefKind.Rows : area.IsWholeColumns ? RefKind.Columns : RefKind.Area;
        var made = new RefNode
        {
            Space = space, Sheet = prefix, Kind = kind, RowAbsolute1 = Written.RowAbsolute1, RowAbsolute2 = Written.RowAbsolute2, ColumnAbsolute1 = Written.ColumnAbsolute1,
            ColumnAbsolute2 = Written.ColumnAbsolute2,
        };
        if (kind == RefKind.Rows)
            made.ColumnAbsolute1 = made.ColumnAbsolute2 = true;
        if (kind == RefKind.Columns)
            made.RowAbsolute1 = made.RowAbsolute2 = true;
        made.Row1 = made.RowAbsolute1 ? area.Row : area.Row - row;
        made.Row2 = made.RowAbsolute2 ? area.LastRow : area.LastRow - row;
        made.Column1 = made.ColumnAbsolute1 ? area.Column : area.Column - column;
        made.Column2 = made.ColumnAbsolute2 ? area.LastColumn : area.LastColumn - column;
        return made;
    }

    /// <summary>
    /// The references an edit takes cells from, in the order Excel lists them (measured): from the last sheet to the first, on a
    /// sheet from the last cell to the first, in a formula from the last reference to the first; behind them those of the
    /// defined names. An area that only grows smaller inside comes back by itself and is not among them; nor are those of
    /// formulas that go themselves.
    /// </summary>
    public static List<LostReference> Of(Workbook book, CellEdit edit)
    {
        var found = new List<LostReference>();
        for (var s = book.Sheets.Count - 1; s >= 0; s--)
        {
            var sheet = book.Sheets[s];
            sheet.Load();
            if (!sheet.HasCells)
                continue;
            var touched = edit.Touches(sheet);
            for (var r = sheet.Cells.RowCount - 1; r >= 0; r--)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                for (var i = row.Count - 1; i >= 0; i--)
                {
                    int column = row.Cells[i].Column;
                    if (row.Cells[i].Formula is not { } formula || FormulaText.Parts(formula) is not { } parts)
                        continue;
                    var (to, newRow, newColumn) = (sheet, r, column);
                    if (!touched || edit.Place(ref to, ref newRow, ref newColumn))
                        Of(book, edit, parts, sheet, new CellRef(r, column), null, found);
                }
            }
        }
        foreach (var name in book.Names)
        {
            if (name.Parts is { } parts)
                Of(book, edit, parts, name.Sheet, default, name.Name, found);
        }
        return found;
    }

    /// <summary>The references of a formula an edit takes cells from, the last first.</summary>
    /// <param name="cell">The cell it stands in, or that its references count from.</param>
    /// <param name="name">For a defined name's formula its name.</param>
    /// <param name="inside">Whether those are wanted too that only grow smaller inside.</param>
    public static void Of(Workbook book, CellEdit edit, ParsedFormula formula, Worksheet? sheet, CellRef cell, string? name, List<LostReference> found, bool inside = false)
    {
        List<LostReference>? lost = null;
        var operands = FormulaOperands.Of(formula);
        for (var i = 0; i < operands.Count; i++)
        {
            var (node, token, valued) = operands[i];
            if (node is not RefNode reference)
                continue;
            var prefix = reference.Sheet;
            var target = prefix == null ? name == null ? sheet : null : prefix is { Book: null, First: { } first, Last: null } ? book.Sheet(first) : null;
            if (target == null || !edit.Touches(target) || name != null && !(reference.RowAbsolute1 && reference.RowAbsolute2 && reference.ColumnAbsolute1 && reference.ColumnAbsolute2))
                continue;
            var area = reference.Resolve(cell.Row, cell.Column);
            if ((Takes(edit, target, area, reference.Kind == RefKind.Cell) ?? (inside && Shrinks(edit, target, area) ? false : null)) is not { } whole)
                continue;
            (lost ??= []).Add(new LostReference { Sheet = sheet, Cell = cell, Name = name, Area = area, Written = reference, Prefixed = prefix != null, Token = token, Valued = valued, Operand = i, On = target, Whole = whole });
        }
        lost?.Reverse();
        found.AddRange(lost ?? []);
    }

    static bool Shrinks(CellEdit edit, Worksheet sheet, RangeRef area)
    {
        var now = area;
        return edit is LineEdit { Insert: false } && edit.Map(ref sheet, ref now, false) == Fate.Moved && (now.Rows < area.Rows || now.Columns < area.Columns);
    }

    /// <summary>
    /// Whether an edit takes all cells of a reference (true) or changes it so that taking the edit back would not give it its
    /// cells again (false); null where the reference comes back by itself, or is not touched. Measured: rows taken out inside
    /// an area are not among them, those at its edge are; of cells moved onto others, areas are that begin or end with
    /// the cells written over (A5:A9 for A7:B7 moved to A5), or with those that go (A1:B7).
    /// </summary>
    public static bool? Takes(CellEdit edit, Worksheet sheet, RangeRef area, bool single)
    {
        var (to, now) = (sheet, area);
        var fate = edit.Map(ref to, ref now, single);
        if (fate == Fate.Lost)
            return true;
        switch (edit)
        {
            case LineEdit line:
            {
                if (fate == Fate.Kept || line.Insert)
                    return null;
                var (first, last) = line.Rows ? (area.Row, area.LastRow) : (area.Column, area.LastColumn);
                return first >= line.At && first <= line.Last || last >= line.At && last <= line.Last ? false : null;
            }
            case BlockMove move:
            {
                // There and back again.
                var back = new BlockMove(move.Target, move.Destination, move.Sheet, move.Block.First);
                var (home, again) = (to, now);
                return back.Map(ref home, ref again, single) == Fate.Lost || !ReferenceEquals(home, sheet) || again != area ? false : null;
            }
            default:
                return null;
        }
    }
}

/// <summary>
/// The references of a formula in the order they stand, those that lost their cells among them (#REF!), each with its place
/// among the formula's tokens as Excel keeps them: what a value or a reference is stands before the operator or the function
/// that works on it.
/// </summary>
sealed class FormulaOperands
{
    readonly List<(Node Node, int Token, bool Valued)> found = [];
    int next;

    /// <summary>Whether the places are known up to here: what Excel puts between the parts of IF and CHOOSE, before unions and for blanks was not measured.</summary>
    bool known = true;

    public static List<(Node Node, int Token, bool Valued)> Of(ParsedFormula formula)
    {
        var operands = new FormulaOperands();
        operands.Visit(formula.Root, false);
        return operands.found;
    }

    void Visit(Node node, bool valued)
    {
        if (node.Space.Length > 0)
            known = false;
        switch (node)
        {
            case RefNode or ErrorNode { Value: CellError.Reference }:
                found.Add((node, known ? next : -1, valued));
                break;
            case BinaryNode binary:
                Binary(binary);
                return;
            case UnaryNode unary:
                Visit(unary.Operand, true);
                break;
            case PostfixNode postfix:
                Visit(postfix.Operand, true);
                break;
            case ParenNode paren:
                Visit(paren.Inner, valued);
                break;
            case FunctionNode function:
                if (function.Name.ToUpperInvariant() is "IF" or "CHOOSE")
                {
                    for (var i = 0; i < function.Arguments.Length; i++)
                    {
                        Visit(function.Arguments[i], false);
                        known = false;
                    }
                    break;
                }
                foreach (var argument in function.Arguments)
                    Visit(argument, false);
                break;
            case CallNode call:
                known = false;
                Visit(call.Target, false);
                foreach (var argument in call.Arguments)
                    Visit(argument, false);
                break;
        }
        next++;
    }

    /// <summary>Operators down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.</summary>
    void Binary(BinaryNode binary)
    {
        var chain = new Stack<BinaryNode>();
        Node first = binary;
        while (first is BinaryNode link)
        {
            chain.Push(link);
            if (link.Space.Length > 0 || link.OpSpace.Length > 0 || link.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range)
                known = false;
            first = link.Left;
        }
        Visit(first, chain.Peek().Op is not (BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range));
        while (chain.TryPop(out var link))
        {
            Visit(link.Right, link.Op is not (BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range));
            next++;
        }
    }
}

/// <summary>A formula with other operands in place of some.</summary>
sealed class ExchangedOperands(Dictionary<Node, Node> made) : NodeRewriter
{
    public ParsedFormula Of(ParsedFormula formula) => new(Visit(formula.Root), formula.Trailing);
    protected override Node Reference(RefNode node) => made.GetValueOrDefault(node) ?? node;
    protected override Node Error(ErrorNode node) => made.GetValueOrDefault(node) ?? node;
}
