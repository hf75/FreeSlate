using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Where a formula of the older kind takes one value out of several.
//
// A formula written before Excel had dynamic arrays gives one value: where a range, a name or a function that may give
// several values stands in a place that takes one, the cell in the formula's row or column is taken, or an array's
// first value. Excel today shows such a place with an at sign (=@A1:A3+1, =ABS(@Total)), though files do not write
// it. The places are the ones the evaluator cuts, and of those the ones whose part may give several values as it is
// written. Excel decides that from the formula's text alone, by rules of its own for INDEX, OFFSET and their like; all
// of it is measured from the way Excel shows some 750 formulas.
sealed partial class Evaluator
{
    HashSet<Node>? cuts;

    /// <summary>Whether the IF or CHOOSE walked last may give several values out of what it chooses from.</summary>
    bool choosesAmongSeveral;

    /// <summary>The names LET gives values, each with its value's part (null for a parameter of LAMBDA, of which nothing is known) and whether it may be several values.</summary>
    List<(string Name, Node? Value, bool Several)>? given;

    /// <summary>Whether the formula walked works on several values somewhere: a range or an array taken item by item, an operator given several values.</summary>
    bool lifts;

    /// <summary>
    /// The parts of a formula of the older kind that Excel shows with an at sign: where one value is taken out of
    /// what may be several. The evaluator has to be ready for the formula's cell as a plain formula.
    /// </summary>
    public HashSet<Node> Cuts(Node formula) => Cuts(formula, out _);

    /// <summary>
    /// The parts Excel shows with an at sign, and whether the formula works on several values anywhere, item by item
    /// or as its result: what makes Excel keep a typed formula as a dynamic array formula, where the older kind would
    /// work the same (SUMPRODUCT(A1:A3*2), measured).
    /// </summary>
    public HashSet<Node> Cuts(Node formula, out bool several)
    {
        var found = cuts = new HashSet<Node>(ReferenceEqualityComparer.Instance);
        given = null;
        nested = false;
        lifts = false;
        root = formula;
        while (root is ParenNode paren)
            root = paren.Inner;
        // As the formula is calculated: the two sides of a sum by themselves, anything else as one value.
        bool whole;
        if (formula is BinaryNode { Op: BinaryOp.Add or BinaryOp.Subtract } sum)
        {
            var left = Pass(sum.Left, 'v', State.Scalar, false);
            var right = Pass(sum.Right, 'v', State.Scalar, false);
            whole = left || right;
        }
        else
            whole = Pass(formula, 'v', State.Scalar, false);
        several = whole || lifts;
        (cuts, given) = (null, null);
        return found;
    }

    /// <summary>Whether a part of a plain formula may give several values as it is written, wherever it stands.</summary>
    public bool MayBeSeveral(Node part)
    {
        (given, nested, lifts, root) = (null, false, false, null);
        return Probe(part);
    }

    /// <summary>
    /// Walks a part standing where a function takes an argument of a class, and marks it where one value is taken
    /// out of it. Says whether what the function is given may be several values.
    /// </summary>
    bool Pass(Node node, char cls, State state, bool rootSlot, bool oneReference = false)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        if (node is MissingNode)
            return false;
        var written = WrittenAs(node);
        choosesAmongSeveral = false;
        // Inside a function calculated among arrays, as Operand keeps it.
        var child = oneReference ? State.Scalar : Child(cls, state, node, rootSlot);
        var outer = nested;
        nested |= state != State.Scalar || child != State.Scalar || cls is not ('v' or 'x' or 'V' or 'B' or 'G');
        var several = Shape(node, child);
        nested = outer;
        if (!several)
            return false;
        var among = choosesAmongSeveral;
        var act = written switch
        {
            // What a function gives in the place of VLOOKUP's column number is cut as a whole, as an array written
            // there is (Excel writes VLOOKUP(ABS(@{1;2}),A1:B2,@ABS({3;4})) for a formula of the older kind).
            Written.Other when cls == 'w' => ForConstant(cls, state),
            Written.Other => Act.Whole,
            Written.Constant => ForConstant(cls, state),
            // A name is cut where a range would be.
            _ => ForRange(cls, state, node),
        };
        lifts |= act == Act.Lift;
        if (act != Act.Cut)
            return true;
        // Cells here and cells there are never one value, and Excel shows no sign before them.
        if (node is not BinaryNode { Op: BinaryOp.Union })
            cuts!.Add(node);
        // IF and CHOOSE cut to one value choose by the first of several conditions where they choose among ranges:
        // Excel shows =@IF(@{1;0},A1:A3,B1:B3), but =@IF({1,0},1,2).
        if (among && node is FunctionNode { Arguments.Length: > 0 } choice && Bare(choice.Arguments[0]) is ArrayNode conditions)
            cuts!.Add(conditions);
        return false;
    }

    /// <summary>Whether a part may give several values as it is written; the parts inside it are walked.</summary>
    bool Shape(Node node, State state)
    {
        switch (node)
        {
            case ParenNode paren:
                return Shape(paren.Inner, state);
            case RefNode reference:
                // A range, even one written from a cell to itself, and the cells of several sheets.
                return reference.Kind != RefKind.Cell || reference.Sheet?.Last != null;
            case ArrayNode:
                return true;
            case NameNode name:
                return Several(name);
            case TableRefNode table:
                return Several(table);
            case UnaryNode { Op: '@' } single:
                Shape(single.Operand, Child('R', state, Bare(single.Operand), false));
                return false;
            case UnaryNode unary:
                {
                    var several = Pass(unary.Operand, 'v', state, false);
                    lifts |= several;
                    return several;
                }
            case PostfixNode { Op: '#' } spilled:
                Shape(spilled.Operand, state);
                return true;
            case PostfixNode postfix:
                {
                    var several = Pass(postfix.Operand, 'v', state, false);
                    lifts |= several;
                    return several;
                }
            case BinaryNode binary:
                {
                    // Down the left side as it is calculated (see Binary).
                    var (from, outer, cls) = (chain.Count, nested, binary.Joins ? 'F' : 'v');
                    for (var next = binary; next != null; next = Below(next))
                        chain.Add(next);
                    if (chain.Count > from + 1)
                        nested |= binary.Joins || state != State.Scalar;
                    var several = Pass(chain[^1].Left, cls, state, false);
                    for (var i = chain.Count - 1; i >= from; i--)
                    {
                        if (i == from)
                            nested = outer;
                        var right = Pass(chain[i].Right, cls, state, false);
                        // The cells two ranges share are one cell where either is one.
                        several = !binary.Joins ? several || right : chain[i].Op != BinaryOp.Intersect || several && right;
                        lifts |= !binary.Joins && several;
                    }
                    chain.RemoveRange(from, chain.Count - from);
                    return several;
                }
            case FunctionNode function:
                return Shape(function, state);
            case CallNode call:
                Shape(call.Target, state);
                foreach (var argument in call.Arguments)
                    Pass(argument, 'R', state, false);
                return true;
            default:
                return false;
        }
    }

    static Node Bare(Node node)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        return node;
    }

    bool Shape(FunctionNode node, State state)
    {
        var written = node.Arguments;
        if (Bind(node) is not { } function)
        {
            // A name called as a function: what it gives is not known.
            foreach (var argument in written)
                Pass(argument, 'R', state, false);
            return true;
        }
        if (ReferenceEquals(function, let))
            return ShapeOfLet(node, state);
        switch (function.Name)
        {
            case "LAMBDA":
                {
                    // Of a parameter nothing is known: it is cut where a name for a range would be.
                    var before = given?.Count ?? 0;
                    for (var i = 0; i + 1 < written.Length; i++)
                    {
                        if (written[i] is NameNode { Sheet: null } parameter)
                            (given ??= []).Add((Parameter(parameter.Name), null, true));
                    }
                    if (written.Length > 0)
                        Shape(written[^1], State.Scalar);
                    given?.RemoveRange(before, given.Count - before);
                    // The function it makes is one value (Excel keeps =LAMBDA(x,x) typed as a formula of the older kind).
                    return false;
                }
            case "ANCHORARRAY" when written.Length == 1:
                Shape(written[0], state);
                return true;
            case "SINGLE" when written.Length == 1:
                Shape(written[0], Child('R', state, Bare(written[0]), false));
                return false;
        }
        var rootSlot = IsRoot(node);
        Span<bool> passed = written.Length <= 32 ? stackalloc bool[written.Length] : new bool[written.Length];
        // Whether some argument may come as several values, and whether one that is a single value by its nature does:
        // then the function is calculated for each and gives several itself.
        var (any, lifted, chosen) = (false, false, false);
        for (var i = 0; i < written.Length; i++)
        {
            // What SWITCH gives where no value matches is one of its results (Excel writes
            // @SWITCH(@A1:A3,@B1:B3,C1:C3,D1:D3), a value to match with D1:D3 there were E1:E3 after it).
            var cls = function.Name switch
            {
                "SWITCH" when (written.Length & 1) == 0 && i == written.Length - 1 => 'R',
                // As these functions take their arguments where they are calculated.
                "TREND" or "LINEST" or "LOGEST" or "GROWTH" or "FREQUENCY" => Functions.FitClass(function.Class(i), written[i], Mode),
                "AGGREGATE" => Functions.AggregateClass(i, function.Class(i), written[i]),
                _ => function.Class(i),
            };
            // OFFSET given to a function that works on its cells as a whole gives one reference there, wherever that
            // function stands (Excel writes SUM(VSTACK(OFFSET(E1,@{0;3},0,3,1))) and SUM(INDEX(OFFSET(E1,@{0;3},0,3,1),1)*1),
            // but SUM(ROWS(OFFSET(E1,{0;3},0,3,1))), SUM(XMATCH(10,OFFSET(E1,{0;3},0,3,1))) and SUM(@TRIMRANGE(OFFSET(E1,{0;3},0,3,1))*1)).
            var oneReference = cls == 'a' && state != State.Dynamic && Mode != FormulaKind.Array && WholeCells(function.Name)
                && Bare(written[i]) is FunctionNode given && Bind(given)?.Name == "OFFSET";
            var several = passed[i] = Pass(written[i], cls, state, rootSlot, oneReference);
            any |= several;
            // N and its like take an array item by item where they stand inside a function of arrays (see Apply).
            lifted |= several && (cls is 'v' or 'w' or 't' or 'V' or 'T' or 'L'
                                  || cls == 'x' && nested && (function.Is(FunctionFlags.AddIn) || function.Name is "N" or "T"));
            // IF and CHOOSE choose among ranges (Excel writes =@IF(@{1;0},A1:A3,B1:B3), but =@IF({1;2},{2;3},{3;4})).
            chosen |= several && i > 0 && StandsForCells(written[i]);
        }
        choosesAmongSeveral = false;
        lifts |= lifted;
        switch (function.Name)
        {
            case "INDEX":
                return lifted || ShapeOfIndex(written);
            case "OFFSET":
                return lifted || ShapeOfOffset(written);
            case "XLOOKUP":
                return lifted || ShapeOfLookup(written, passed);
            case "CELL":
            case "INDIRECT":
            case "TRIMRANGE":
                return true;
            case Functions.FieldNotation:
                // A field of one cell shows no sign, whatever it holds, but Excel keeps the typed formula as a dynamic one
                // (measured: Range.Formula = "=A1.Population" and "=A1:A4.Population", which becomes =@A1:A4.Population).
                lifts = true;
                return lifted;
            case "IF":
            case "CHOOSE":
                choosesAmongSeveral = chosen;
                return any;
        }
        // The functions that give arrays always may; IFERROR, ROW and their like where what they are given may.
        if (function.Is(FunctionFlags.Array))
            return true;
        if (function.Is(FunctionFlags.Reference | FunctionFlags.Single))
            return any;
        return lifted;
    }

    /// <summary>The functions that work on the cells they are given as a whole, and take one reference only (measured).</summary>
    static bool WholeCells(string name) =>
        name is "INDEX" or "TAKE" or "DROP" or "CHOOSEROWS" or "CHOOSECOLS" or "VSTACK" or "HSTACK" or "TOCOL" or "TOROW" or "FILTER" or "XLOOKUP";

    /// <summary>LET: each name with what its value may be; the calculation at the end decides.</summary>
    bool ShapeOfLet(FunctionNode node, State state)
    {
        var written = node.Arguments;
        var before = given?.Count ?? 0;
        for (var i = 0; i + 1 < written.Length; i += 2)
        {
            var several = Pass(written[i + 1], 'R', state, false);
            if (written[i] is NameNode { Sheet: null } name)
                (given ??= []).Add((Parameter(name.Name), written[i + 1], several));
        }
        var result = (written.Length & 1) != 0 && Shape(written[^1], state);
        given?.RemoveRange(before, given.Count - before);
        return result;
    }

    /// <summary>
    /// INDEX gives one value where it looks in one cell, and where the row and the column, as far as they are
    /// written, are numbers that cannot be 0: a whole number written out, a name for one, or what MATCH finds. Cells
    /// need one of the two only, an array both.
    /// </summary>
    bool ShapeOfIndex(Node[] written)
    {
        if (written.Length < 2)
            return true;
        // Of one value written out there is one value to give (Excel keeps =INDEX(1,1) typed as a formula of the older kind).
        if (Bare(written[0]) is NumberNode or TextNode or LogicalNode or ErrorNode)
            return false;
        var cells = StandsForCells(written[0]);
        if (cells && !Probe(written[0]))
            return false;
        if (!Fixed(written[1]))
            return true;
        return written.Length > 2 ? !Fixed(written[2]) : !cells;
    }

    /// <summary>A row or column for INDEX that is a number from 1 on, as far as the formula's text tells.</summary>
    bool Fixed(Node node)
    {
        switch (Bare(node))
        {
            case NumberNode number:
                return number.Value >= 1 && number.Value == Math.Floor(number.Value);
            case UnaryNode { Op: '+' } plus:
                return Fixed(plus.Operand);
            case NameNode { Sheet: null } name when Given(name.Name) is null:
                return Defined(name)?.Parts?.Root is NumberNode constant && constant.Value >= 1 && constant.Value == Math.Floor(constant.Value);
            case FunctionNode function:
                return Bind(function)?.Name == "MATCH";
            default:
                return false;
        }
    }

    /// <summary>OFFSET gives one cell where its height and width are written as 1, or are not written and it starts from one cell.</summary>
    bool ShapeOfOffset(Node[] written)
    {
        bool? one = null;
        for (var i = 3; i <= 4; i++)
        {
            if (i < written.Length ? Bare(written[i]) is not NumberNode { Value: 1 } : !(one ??= written.Length > 0 && !Probe(written[0])))
                return true;
        }
        return false;
    }

    /// <summary>XLOOKUP gives a row or a column where it looks in rows and columns, or in what is calculated; and what it is to give when it finds nothing may be several values too.</summary>
    bool ShapeOfLookup(Node[] written, ReadOnlySpan<bool> passed)
    {
        if (written.Length > 3 && passed[3])
            return true;
        if (written.Length < 3)
            return false;
        // One value where it looks along cells of a row or a column and gives one cell across of cells, as far as the
        // formula's text tells (measured: =XLOOKUP(3,A1:A5,B1:B5) and =XLOOKUP(2,T1,J1) are kept as typed, Excel writes
        // =@XLOOKUP(3,A1:A5,B1:C5), =@XLOOKUP(3,{1;2;3;4;5},B1:B5), =@XLOOKUP(3,I1:I5*1,J1:J5), =@XLOOKUP(2,T1,J1:J3),
        // and where cells come of a function, =@XLOOKUP(10,OFFSET(E1,@{0;3},0,3,1),OFFSET(E1,@{0;3},0,3,1))).
        if (Cells(written[2]) is not { } given)
            return StandsForCells(written[2]) || passed[2];
        if (Cells(written[1]) is not { } looked)
            return true;
        if (looked.IsSingleCell)
            return !given.IsSingleCell;
        if (looked.Columns == 1)
            return given.Columns > 1;
        if (looked.Rows == 1)
            return given.Rows > 1;
        return true;
    }

    /// <summary>The cells a part names where its text tells them: a reference, or a name that stands for one.</summary>
    RangeRef? Cells(Node node) => Bare(node) switch
    {
        RefNode reference => reference.Resolve(Row, Column),
        NameNode { Sheet: null } name when Given(name.Name) is null && Defined(name)?.Parts?.Root is RefNode named => named.Resolve(Row, Column),
        _ => null,
    };

    /// <summary>Whether a part may give several values, asked without marking anything.</summary>
    bool Probe(Node node)
    {
        var (marks, names, lifting) = (cuts, given, lifts);
        cuts = new HashSet<Node>(ReferenceEqualityComparer.Instance);
        var several = Shape(Bare(node), State.Scalar);
        (cuts, given, lifts) = (marks, names, lifting);
        return several;
    }

    /// <summary>A name LET or LAMBDA gave, where the name is one of theirs.</summary>
    (string Name, Node? Value, bool Several)? Given(string name)
    {
        if (given == null)
            return null;
        name = Parameter(name);
        for (var i = given.Count - 1; i >= 0; i--)
        {
            if (string.Equals(given[i].Name, name, StringComparison.OrdinalIgnoreCase))
                return given[i];
        }
        return null;
    }

    /// <summary>The defined name a part means, as the calculation finds it.</summary>
    DefinedName? Defined(NameNode node)
    {
        var owner = Sheet;
        if (node.Sheet != null)
        {
            if (node.Sheet.Book != null)
                return null;
            owner = node.Sheet.First != null ? Book.Sheet(node.Sheet.First) : null;
            if (owner == null && node.Sheet.First != null)
                return Book.Names.Find(node.Name, null);
        }
        return Book.Names.Find(node.Name, owner);
    }

    /// <summary>A name may be several values unless it is defined as one cell or as a constant.</summary>
    bool Several(NameNode node)
    {
        if (node.Sheet == null && Given(node.Name) is { } local)
            return local.Several;
        if (Defined(node)?.Parts is not { } parts)
            return true;
        return parts.Root switch
        {
            RefNode reference => reference.Kind != RefKind.Cell || reference.Sheet?.Last != null,
            NumberNode or TextNode or LogicalNode or ErrorNode => false,
            UnaryNode { Op: '-' or '+', Operand: NumberNode } => false,
            _ => true,
        };
    }

    /// <summary>A table's cells are one cell where they are one column in the formula's row, in the headers or in the totals.</summary>
    static bool Several(TableRefNode node)
    {
        if (StructuredReference.Parse(node.Table, node.Specifier) is not { } reference)
            return true;
        if (reference.FirstColumn == null || reference.LastColumn != null && !string.Equals(reference.LastColumn, reference.FirstColumn, StringComparison.OrdinalIgnoreCase))
            return true;
        if (reference.ThisRow)
            return false;
        return reference.All || reference.Data || reference.Headers == reference.Totals;
    }

    /// <summary>Whether a table's cells are written as one column's name and nothing else: cut to the formula's row, Excel shows them as Sales[@Amount].</summary>
    internal static bool IsColumn(TableRefNode node) =>
        StructuredReference.Parse(node.Table, node.Specifier) is { FirstColumn: not null, LastColumn: null, All: false, Data: false, Headers: false, Totals: false, ThisRow: false };

    /// <summary>Whether a part is written as cells: a range, a name for cells, a function that gives cells.</summary>
    bool StandsForCells(Node node)
    {
        switch (Bare(node))
        {
            case RefNode or TableRefNode:
            case BinaryNode { Op: BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect }:
            case PostfixNode { Op: '#' }:
                return true;
            case FunctionNode function:
                return Bind(function) is { } known && known.Is(FunctionFlags.Reference);
            case NameNode { Sheet: null } name when Given(name.Name) is { } local:
                return local.Value != null && StandsForCells(local.Value);
            case NameNode name:
                if (Defined(name) is { } defined)
                    return defined.Parts is { } parts && StandsForCells(parts.Root);
                return name.Sheet == null && Book.Tables[name.Name] != null;
            default:
                return false;
        }
    }
}
