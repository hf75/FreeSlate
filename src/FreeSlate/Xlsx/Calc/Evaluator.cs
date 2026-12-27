using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>How a formula was entered, which decides what it does with ranges and arrays where one value is asked for.</summary>
enum FormulaKind : byte
{
    /// <summary>
    /// A formula of the older kind (what a file writes as a plain formula): where a function takes one value and is
    /// given a range, the range is cut to the cell in the formula's own row or column (implicit intersection).
    /// </summary>
    Plain,

    /// <summary>An array formula entered for a range of cells (Ctrl+Shift+Enter): functions work on every value of a range, and the results fill the range.</summary>
    Array,

    /// <summary>A formula of today's Excel: functions work on every value, and a result of several values spills into the cells below and beside.</summary>
    Dynamic,
}

/// <summary>
/// The state a part of a formula is calculated in: what happens where one value is asked for and a range or an array
/// constant is written. Measured from Excel, which shows the state by the at signs it writes into older formulas
/// (SUM(@A1:A3*{1;2;3}): the range is cut to one cell, the constant is not). The state at a place follows from the
/// functions around it: each argument's class says what its own state is (see <see cref="Function.Class"/>).
/// </summary>
enum State : byte
{
    /// <summary>Ranges are cut to one cell and array constants to their first value: where a plain formula begins.</summary>
    Scalar,

    /// <summary>Ranges are cut to one cell, array constants are worked on value by value: inside a function that takes ranges.</summary>
    Mixed,

    /// <summary>Ranges and array constants are worked on value by value: inside a function that takes arrays (SUMPRODUCT), and all through an array formula.</summary>
    Arrays,

    /// <summary>
    /// In an array formula: of several values the one at the place of the cell being calculated is taken (the second
    /// cell of the formula's range takes the second value): what <see cref="Scalar"/> is to a plain formula.
    /// </summary>
    Placed,

    /// <summary>Nothing is cut to one value unless the formula says so with an at sign.</summary>
    Dynamic,
}

/// <summary>
/// Calculates one formula for one cell: walks the formula's parts, gives every function its arguments in the form its
/// classes ask for, and works functions of single values over arrays item by item.
/// One evaluator serves one calculation at a time; a calculation that needs another cell's value first takes another.
/// </summary>
sealed partial class Evaluator
{
    public Evaluator(Calculator calculator)
    {
        Calc = calculator;
        Sheet = null!;
    }

    public readonly Calculator Calc;

    public Workbook Book => Calc.Book;
    public Culture Culture => Calc.Culture;

    /// <summary>The cell the formula is calculated for: relative references count from it, a range is cut to its row or column.</summary>
    public Worksheet Sheet;

    public int Row, Column;

    /// <summary>How the formula was entered.</summary>
    public FormulaKind Mode;

    /// <summary>For an array formula, the range it was entered for; for other formulas the cell itself.</summary>
    public RangeRef Range;

    /// <summary>For an array formula, the place of the cell being calculated within the formula's range.</summary>
    public int PlaceRow, PlaceColumn;

    /// <summary>A value was taken from several by the place of the cell: other cells of the array formula's range take others, so each is calculated on its own.</summary>
    public bool Placed;

    /// <summary>The formula needs something the engine cannot calculate (a function not yet built, a link to data it does not have): the cell keeps the value it has.</summary>
    public bool Unavailable;

    bool nested;

    /// <summary>
    /// Whether the formula calls a function nobody knows: neither Excel's, nor a name's, nor the host's. It is #NAME? there
    /// and the formula goes on, as in Excel (measured: IFERROR(XYZ(1),"caught") is "caught"). Where the cell has a value
    /// from the file it keeps it (the function may be a macro's or an add-in's); a cell without one shows what comes out.
    /// </summary>
    public bool Unknown;

    /// <summary>What was missing, for reports.</summary>
    public string? Missing;

    /// <summary>The formula's first part, which decides a few things for what stands directly in it.</summary>
    Node? root;

    /// <summary>The names LET and LAMBDA gave values, innermost first.</summary>
    Scope? scope;

    /// <summary>The state the function being calculated stands in: what a function that calls a LAMBDA calculates it in.</summary>
    public State Here;

    /// <summary>Whether the function being called is calculated for one item of the arrays among its arguments (set just before the call: a function reads it first).</summary>
    public bool Lifting;

    /// <summary>
    /// How many of those calls have used up what they were given: SORT, SORTBY and UNIQUE leave the calls after the first
    /// that got as far as their array nothing but an empty value in its place (see <see cref="Functions.Left"/>).
    /// </summary>
    public int Spent;

    /// <summary>The class of the argument the part being calculated is written as (0 for the formula itself): a function asks it before it calculates its own arguments.</summary>
    char slot;

    /// <summary>The functions an array formula is made of with nothing but operators around them: ROWS(x)+1 counts as ROWS(x) alone does.</summary>
    readonly List<Node> outermost = [];

    /// <summary>
    /// Whether a function is the whole of an array formula, or an operand of the operators that are: what stands
    /// directly in it takes values by the cell's place.
    /// </summary>
    public bool IsRoot(Node node)
    {
        if (Mode != FormulaKind.Array)
            return false;
        if (ReferenceEquals(node, root))
            return true;
        foreach (var other in outermost)
        {
            if (ReferenceEquals(other, node))
                return true;
        }
        return false;
    }

    void Outermost(Node node)
    {
        while (node is BinaryNode { Joins: false } operation)
        {
            Outermost(operation.Right);
            node = operation.Left;
        }
        switch (node)
        {
            case ParenNode paren:
                Outermost(paren.Inner);
                break;
            case UnaryNode unary:
                Outermost(unary.Operand);
                break;
            case PostfixNode { Op: '%' } postfix:
                Outermost(postfix.Operand);
                break;
            case FunctionNode:
                outermost.Add(node);
                break;
        }
    }

    int lambdaDepth, nameDepth;

    /// <summary>The operators under way, down the left sides of the formula's parts: a sum of a thousand terms is a thousand operators deep.</summary>
    readonly List<BinaryNode> chain = [];

    /// <summary>Makes the evaluator ready for a formula of a cell.</summary>
    public void Begin(Worksheet sheet, int row, int column, FormulaKind kind, RangeRef? range = null)
    {
        (Sheet, Row, Column, Mode) = (sheet, row, column, kind);
        Range = range ?? new RangeRef(row, column, row, column);
        (PlaceRow, PlaceColumn, Placed, Unavailable, Unknown, Missing, nested) = (0, 0, false, false, false, null, false);
        (scope, lambdaDepth, nameDepth, root, slot) = (null, 0, 0, null, '\0');
        outermost.Clear();
        chain.Clear();
        Trace?.Clear();
        (Lotus, cellsCount, itemsCount, CallsMacro, AsksOutside) = (sheet.LotusEvaluation, false, false, false, false);
    }

    /// <summary>Whether the formula has called a function of a macro's (<see cref="Calculator.Restless"/>).</summary>
    public bool CallsMacro;

    /// <summary>Whether the formula has asked for a value from outside the workbook (<see cref="OutsideValues"/>).</summary>
    public bool AsksOutside;

    /// <summary>Notes that the formula cannot be calculated; the value given back in its place does not matter.</summary>
    public Value NotAvailable(string what)
    {
        Unavailable = true;
        Missing ??= what;
        return Value.BadName;
    }

    /// <summary>The cells the formula run last named as its result, where it named cells.</summary>
    public Reference? ResultCells;

    /// <summary>Whether the cells a formula gives are wanted as such, not their values.</summary>
    public bool WantsCells;

    /// <summary>
    /// The formula's result: one value for a plain formula; for an array formula and a dynamic one a value or an
    /// array of values (references among them already read).
    /// </summary>
    public Value Run(Node formula)
    {
        var top = formula;
        while (top is ParenNode paren)
            top = paren.Inner;
        root = top;
        outermost.Clear();
        if (Mode == FormulaKind.Array && top is not FunctionNode)
            Outermost(top);
        switch (Mode)
        {
            case FormulaKind.Plain:
                {
                    // The formula's result is one value: what is written as the whole formula is treated as a function's single value is.
                    var value = formula is BinaryNode { Op: BinaryOp.Add or BinaryOp.Subtract } sum
                        ? Binary(sum, State.Scalar, last: true)
                        : Operand(formula, 'v', State.Scalar);
                    if (value.IsArray)
                        value = value.Array.First;
                    return Finish(value);
                }
            default:
                {
                    var state = Mode == FormulaKind.Array ? State.Arrays : State.Dynamic;
                    var value = formula is BinaryNode { Op: BinaryOp.Add or BinaryOp.Subtract } sum
                        ? Binary(sum, state, last: true)
                        : Eval(top, state);
                    if (value.IsReference)
                    {
                        var reference = ResultCells = value.Reference;
                        if (WantsCells)
                            return value;
                        value = reference.IsSingleCell ? Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : ToArray(reference);
                        if (Trace != null)
                            Note(top, value, reference);
                    }
                    if (!value.IsArray)
                        return WantsCells && value.Kind == Kind.Lambda ? value : Finish(value);
                    var array = value.Array;
                    // One value in an array is one value.
                    return array.Count == 1 ? Finish(array.First) : value;
                }
        }
    }

    /// <summary>A value as a cell shows it: nothing is 0, what a cell cannot hold is an error.</summary>
    public static Value Finish(in Value value) => value.Kind switch
    {
        Kind.Empty or Kind.Missing => Value.Zero,
        Kind.Lambda => Value.BadCalculation,
        Kind.Reference or Kind.Array => Value.BadValue,
        Kind.Text when value.Text.Length > Operators.LongestText => Value.BadValue,
        _ => value,
    };

    // ----------------------------------------------------------------------------------------------------------
    // The parts of a formula

    /// <summary>
    /// A part's value as it is: a reference stays a reference, an array an array. The state says how the part's own
    /// operands are treated; <paramref name="single"/> that the result will be cut to one value, which IF and CHOOSE
    /// want to know before they choose.
    /// </summary>
    public Value Eval(Node node, State state, bool single = false) => Trace == null ? Part(node, state, single) : Traced(node, state, single);

    Value Part(Node node, State state, bool single)
    {
        switch (node)
        {
            case NumberNode number:
                return Value.Raw(number.Value);
            case TextNode text:
                return Value.Of(text.Value);
            case LogicalNode logical:
                return Value.Of(logical.Value);
            case ErrorNode error:
                return Value.Fail(error.Value);
            case RefNode reference:
                return Refer(reference);
            case FunctionNode function:
                return Function(function, state, single);
            case BinaryNode binary:
                return Binary(binary, state, last: false);
            case ParenNode paren:
                return Eval(paren.Inner, state, single);
            case UnaryNode unary:
                return Unary(unary, state);
            case PostfixNode postfix:
                return Postfix(postfix, state);
            case ArrayNode array:
                return Value.Of(Constant(array));
            case NameNode name:
                return Name(name, state);
            case TableRefNode table:
                return Table(table);
            case MissingNode:
                return Value.Missing;
            case CallNode call:
                return Call(call, state);
            default:
                return Value.BadValue;
        }
    }

    static ArrayValue Constant(ArrayNode node)
    {
        if (node.Bound is ArrayValue made)
            return made;
        var array = new ArrayValue(node.Rows, node.Columns);
        var held = array.Held;
        for (var i = 0; i < held.Length; i++)
            held[i] = Value.From(node.Items[i]);
        node.Bound = array;
        return array;
    }

    /// <summary>What a part is written as, which decides how it is cut to one value.</summary>
    enum Written : byte
    {
        /// <summary>A value or a calculation: several values that come of it at run time are never cut.</summary>
        Other,
        /// <summary>A reference, or a function that may give one.</summary>
        Range,
        /// <summary>An array constant, or a function that gives several values.</summary>
        Constant,
        /// <summary>A name or a call whose kind shows only in its value.</summary>
        Unknown,
    }

    /// <summary>Whether a part names the cells a formula fills: A1# as users write it, ANCHORARRAY(A1) as files do.</summary>
    internal static bool IsSpill(Node node) =>
        node is PostfixNode { Op: '#' }
        || node is FunctionNode { Arguments.Length: 1 } function && Functions.Plain(function.Name).Equals("ANCHORARRAY", StringComparison.OrdinalIgnoreCase);

    Written WrittenAs(Node node) => node switch
    {
        RefNode or TableRefNode => Written.Range,
        BinaryNode { Op: BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect } => Written.Range,
        PostfixNode { Op: '#' } => Written.Range,
        ArrayNode => Written.Constant,
        NameNode or CallNode => Written.Unknown,
        FunctionNode function => Bind(function) is { } known
            ? known.Is(FunctionFlags.Reference | FunctionFlags.Single) ? Written.Range : known.Is(FunctionFlags.Array) ? Written.Constant
            : ReferenceEquals(known, let) ? Written.Unknown : Written.Other
            : Written.Unknown,
        _ => Written.Other,
    };

    static readonly Function? let = Functions.Find("LET");

    /// <summary>Whether a part standing where a reference is taken is calculated in the state of the function around it.</summary>
    bool IsTransparent(Node node) => node switch
    {
        BinaryNode { Op: BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect } => true,
        FunctionNode function => Bind(function) is { } known && known.Is(FunctionFlags.Transparent),
        _ => false,
    };

    /// <summary>The state an argument's own parts are calculated in, from the argument's class and the state of its function.</summary>
    State Child(char cls, State state, Node node, bool rootSlot)
    {
        if (state == State.Dynamic)
            return State.Dynamic;
        var array = Mode == FormulaKind.Array;
        switch (cls)
        {
            case 'v':
            case 'x':
            case 'c':
                return state;
            case 'A':
                return State.Arrays;
            case 'a':
                // INDEX takes arrays as SUMPRODUCT does, but a function giving a reference is calculated there the way
                // INDEX itself is: Excel writes SUM(INDEX(OFFSET(A1, @{0;1}, 0, 2, 1), 1)).
                return IsTransparent(node) ? array && rootSlot ? State.Placed : state : State.Arrays;
            case 'V':
            case 'B':
            case 'G':
                // What ROW, COLUMN and CELL are given is calculated as one value, even inside a function of arrays:
                // SUMPRODUCT(ROW(OFFSET(A1, A1:A3, 0))) takes one row of A1:A3 (Excel writes OFFSET(A1, @A1:A3, 0)).
                return array ? State.Placed : State.Scalar;
            case 'L':
                return State.Arrays;
            case 'T':
            case 't':
            case 'w':
                return array ? State.Arrays : State.Mixed;
            default:
                if (IsTransparent(node))
                    return array && rootSlot ? State.Placed : state;
                if (array)
                    return State.Arrays;
                // A function is calculated as one that stands among ranges, even inside a function of arrays; an operator stays with the arrays.
                return node is FunctionNode or CallNode || state != State.Arrays ? State.Mixed : State.Arrays;
        }
    }

    /// <summary>What becomes of several values where an argument is written.</summary>
    enum Act : byte
    {
        /// <summary>They stay as they are.</summary>
        Whole,
        /// <summary>A range is cut to the cell in the formula's row or column, an array to its first value.</summary>
        Cut,
        /// <summary>The value at the place of the cell within the array formula's range is taken.</summary>
        Place,
        /// <summary>A range becomes the array of its values: the function is calculated for each.</summary>
        Lift,
        /// <summary>A range of several cells stays a reference, a single cell is read.</summary>
        Refer,
    }

    /// <summary>What an argument's class makes of a range written in its place.</summary>
    Act ForRange(char cls, State state, Node node)
    {
        switch (cls)
        {
            case 'x':
            case 'c':
                // ROW, COLUMN, IFERROR and their like give one value here too.
                if (IsSingle(node))
                    return state switch { State.Scalar or State.Mixed => Act.Cut, State.Placed => Act.Place, _ => Act.Whole };
                return cls == 'x' ? Act.Refer : Act.Whole;
            case 'L':
                return Act.Lift;
            case 'v':
            case 'w':
                // The cells a formula fills (A1#) are cut where the formula's own value is asked for and nowhere
                // else: Excel writes MAX(@A1:A3*2) and ABS(@D1#), but MAX(D1#*2), which works on all of them.
                if (state == State.Mixed && IsSpill(node))
                    return Act.Lift;
                return state switch { State.Scalar or State.Mixed => Act.Cut, State.Placed => Act.Place, _ => Act.Lift };
            case 't':
                // What TYPE is asked about: a range is one cell, the cells a formula fills stay all (TYPE(D1#) is 64).
                if (IsSpill(node))
                    return state == State.Placed ? Act.Place : Act.Lift;
                return state switch { State.Scalar or State.Mixed => Act.Cut, State.Placed => Act.Place, _ => Act.Lift };
            case 'V':
                return state == State.Dynamic ? Act.Lift : Mode == FormulaKind.Array ? Act.Place : Act.Cut;
            case 'T':
                // The condition of IF and the number CHOOSE takes: in an array formula each of its values, wherever
                // the function stands; and each of the cells a formula fills (Excel writes IF(@A1:A3,1,2), but @IF(D1#,1,2)).
                return state == State.Dynamic || Mode == FormulaKind.Array || IsSpill(node) ? Act.Lift : Act.Cut;
            case 'R':
                // ROW, COLUMN, IFERROR and their like give one value even to a function that takes ranges, unless arrays are worked on.
                if (IsSingle(node))
                    return state switch { State.Scalar or State.Mixed => Act.Cut, State.Placed => Act.Place, _ => Act.Whole };
                return Act.Whole;
            default:
                return Act.Whole;
        }
    }

    bool IsSingle(Node node) => node is FunctionNode function && Bind(function) is { } known && known.Is(FunctionFlags.Single);

    /// <summary>What an argument's class makes of an array constant written in its place.</summary>
    Act ForConstant(char cls, State state)
    {
        switch (cls)
        {
            case 'v':
            case 'x':
            case 'c':
                return state switch { State.Scalar => Act.Cut, State.Placed => Act.Place, _ => Act.Whole };
            case 'w':
                return state switch { State.Scalar or State.Mixed => Act.Cut, State.Placed => Act.Place, _ => Act.Whole };
            case 'V':
            case 'B':
                return state == State.Dynamic ? Act.Whole : Mode == FormulaKind.Array ? Act.Place : Act.Cut;
            default:
                return Act.Whole;
        }
    }

    /// <summary>
    /// What an argument's class makes of a range that IFS or SWITCH gives. Unlike IF, these two are functions of
    /// several values to Excel, so their range is cut only where an array constant would be: SUM(IFS(A1, B1:B3)+0)
    /// adds all of B1:B3 in a formula of the older kind, SUM(IF(A1, B1:B3)+0) the one cell in the formula's row.
    /// </summary>
    Act ForGiven(char cls, State state)
    {
        var act = ForConstant(cls, state);
        if (act != Act.Whole)
            return act;
        return cls switch { 'v' or 'w' or 't' or 'V' or 'T' or 'L' => Act.Lift, 'x' => Act.Refer, _ => Act.Whole };
    }

    /// <summary>
    /// An argument's value in the form its class asks for: one value where the class and the state cut ranges and
    /// arrays to one, an array where the function is to be calculated value by value, a reference where the function
    /// takes references. Beside the classes of <see cref="Function.Class"/> there is L, whose ranges are worked on item by
    /// item, and c, which is x but leaves a cell the cell (see <see cref="FunctionFlags.TakesCells"/>).
    /// <paramref name="rootSlot"/> says that the function is the whole of an array formula.
    /// </summary>
    public Value Operand(Node node, char cls, State state, bool rootSlot = false)
    {
        // nested: whether what is calculated stands inside a function calculated among arrays, however deep. There
        // an argument that is one value by its class is calculated like the formula's own result, and still an array
        // that comes to N or its like is taken item by item (SUM(INDEX(A1:A3,N(IF(1,{1;2})))) adds two cells).
        while (node is ParenNode paren)
            node = paren.Inner;
        if (node is MissingNode)
            return Value.Missing;
        var written = WrittenAs(node);
        var child = Child(cls, state, node, rootSlot);
        // IF and CHOOSE choose by the first of several conditions where their result is cut to one value anyway.
        var single = written == Written.Range && node is FunctionNode && ForRange(cls, state, node) == Act.Cut;
        slot = cls;
        var outer = nested;
        nested |= state != State.Scalar || child != State.Scalar || cls is not ('v' or 'x' or 'c' or 'V' or 'B' or 'G');
        var value = Eval(node, child, single);
        nested = outer;
        if (value.Kind is not (Kind.Reference or Kind.Array))
            return value;
        var taken = Taken(node, cls, state, written, value);
        if (Trace != null)
            Note(node, taken, value.IsReference && !taken.IsReference ? value.Reference : null);
        return taken;
    }

    /// <summary>What an argument's class takes of the cells or the several values its part came to.</summary>
    Value Taken(Node node, char cls, State state, Written written, in Value value)
    {
        switch (value.Kind)
        {
            case Kind.Reference:
                {
                    var reference = value.Reference;
                    switch (written == Written.Constant ? ForGiven(cls, state) : ForRange(cls, state, node))
                    {
                        // What class w asks for is one value too, but the function is told that it comes from a cell.
                        case Act.Cut:
                            return cls == 'w' ? Crossing(reference) : Intersect(reference);
                        case Act.Place:
                            return cls == 'w' ? CellAtPlace(reference) : AtPlace(reference);
                        case Act.Lift:
                            return !reference.IsSingleCell ? ToArray(reference) : cls == 'w' ? value : Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
                        case Act.Refer:
                            return reference.IsSingleCell ? Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : value;
                        default:
                            return value;
                    }
                }
            case Kind.Array:
                {
                    if (value.Array.IsBeyond)
                        return Value.BadNumber;
                    if (written == Written.Other)
                        return value;
                    // What a name stands for is cut where a range would be: Excel shows the sign there (=SUM(@Twice+1)).
                    var act = written == Written.Constant ? ForConstant(cls, state) : ForRange(cls, state, node);
                    var array = value.Array;
                    switch (act)
                    {
                        case Act.Cut:
                            return Item(array.First);
                        case Act.Place:
                            if (array.Count > 1)
                                Placed = true;
                            return Item(array.Spread(PlaceRow, PlaceColumn));
                        default:
                            return value;
                    }
                }
            default:
                return value;
        }
    }

    /// <summary>An item taken out of an array as one value: an item that is a reference is read where it is one cell.</summary>
    Value Item(in Value item)
    {
        if (!item.IsReference)
            return item;
        var reference = item.Reference;
        return reference.IsSingleCell ? Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : Intersect(reference);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Operators

    Value Binary(BinaryNode node, State state, bool last)
    {
        var cls = node.Joins ? 'F' : 'v';
        if (Below(node) is not { } below)
            return Work(node, Operand(node.Left, cls, state), Operand(node.Right, cls, state), last);
        // Down the left side without calling itself, from the first operator at its end: each is calculated as the left
        // operand of the next (see Operand), which hands its own state on.
        var (from, outer) = (chain.Count, nested);
        for (var next = below; next != null; next = Below(next))
            chain.Add(next);
        nested |= node.Joins || state != State.Scalar;
        var value = Operand(chain[^1].Left, cls, state);
        for (var i = chain.Count - 1; i >= from; i--)
        {
            below = chain[i];
            value = Work(below, value, Operand(below.Right, cls, state), false);
            if (Trace == null)
                continue;
            Note(below, value);
            if (value.Kind is Kind.Reference or Kind.Array)
                Note(below, value);
        }
        chain.RemoveRange(from, chain.Count - from);
        nested = outer;
        return Work(node, value, Operand(node.Right, cls, state), last);
    }

    /// <summary>The operator that gives another its left operand, where both work out values or both join references.</summary>
    static BinaryNode? Below(BinaryNode node) => Bare(node.Left) is BinaryNode left && left.Joins == node.Joins ? left : null;

    Value Work(BinaryNode node, in Value left, in Value right, bool last) =>
        node.Joins ? Join(node.Op, left, right)
        : !left.IsArray && !right.IsArray ? Apply(node.Op, left, right, last)
        : Lift(node.Op, left, right, last);

    /// <summary>An operator worked over arrays item by item; a single value serves every item.</summary>
    Value Lift(BinaryOp op, in Value left, in Value right, bool last)
    {
        var (a, b) = (left.IsArray ? left.Array : null, right.IsArray ? right.Array : null);
        var rows = Math.Max(a?.Rows ?? 1, b?.Rows ?? 1);
        var columns = Math.Max(a?.Columns ?? 1, b?.Columns ?? 1);
        // Arrays of one shape keep what they do not hold item by item as one value.
        var alike = (a == null || a.Rows == rows && a.Columns == columns) && (b == null || b.Rows == rows && b.Columns == columns);
        var heldRows = alike ? Math.Max(a?.HeldRows ?? 0, b?.HeldRows ?? 0) : rows;
        var heldColumns = alike ? Math.Max(a?.HeldColumns ?? 0, b?.HeldColumns ?? 0) : columns;
        if ((long)heldRows * heldColumns > ArrayValue.Largest)
            return ArrayValue.Beyond(rows, columns);
        var rest = heldRows < rows || heldColumns < columns
            ? Apply(op, a != null ? Plain(a.Rest) : left, b != null ? Plain(b.Rest) : right, last)
            : default;
        var result = new ArrayValue(rows, columns, heldRows, heldColumns, rest);
        var held = result.Held;
        var at = 0;
        for (var r = 0; r < result.HeldRows; r++)
        {
            for (var c = 0; c < result.HeldColumns; c++)
            {
                var x = a != null ? Plain(a.Spread(r, c)) : left;
                var y = b != null ? Plain(b.Spread(r, c)) : right;
                held[at++] = Apply(op, x, y, last);
            }
        }
        return Value.Of(result);
    }

    /// <summary>An array's item as an operator takes it: an item that is a reference is no value.</summary>
    static Value Plain(in Value item) => item.Kind is Kind.Reference or Kind.Array or Kind.Lambda ? Value.BadValue : item;

    Value Unary(UnaryNode node, State state)
    {
        if (node.Op == '@')
            return Single(node.Operand, state);
        var operand = Operand(node.Operand, 'v', state);
        if (node.Op == '+')
            return operand;
        if (!operand.IsArray)
            return Negate(operand);
        return Map(operand.Array, static (e, in v) => e.Negate(Plain(v)));
    }

    /// <summary>The minus sign before a value. A number that counts as nothing has no sign to turn, and stays as it is.</summary>
    Value Negate(in Value value) => ToNumber(value, out var number, out var failure)
        ? Value.Raw(Arithmetic.IsNothing(number) ? number : -number) : failure;

    Value Percent(in Value value) => ToNumber(value, out var number, out var failure) ? Value.Of(Arithmetic.Divide(number, 100)) : failure;

    Value Postfix(PostfixNode node, State state)
    {
        if (node.Op == '#')
            return Spilled(node.Operand, state);
        var operand = Operand(node.Operand, 'v', state);
        if (!operand.IsArray)
            return Percent(operand);
        return Map(operand.Array, static (e, in v) => e.Percent(Plain(v)));
    }

    delegate Value Mapper(Evaluator evaluator, in Value item);

    /// <summary>An array of the same shape with every item changed.</summary>
    Value Map(ArrayValue array, Mapper change)
    {
        var result = new ArrayValue(array.Rows, array.Columns, array.HeldRows, array.HeldColumns, array.IsDense ? default : change(this, array.Rest));
        var from = array.Held;
        var to = result.Held;
        for (var i = 0; i < from.Length; i++)
            to[i] = change(this, from[i]);
        return Value.Of(result);
    }

    /// <summary>
    /// The at sign: what follows it as one value. A range is cut to the cell in the formula's row or column, which stays a
    /// cell (measured: ROW(@A1:A5) is the formula's row, ISREF(@A1:A5) TRUE, and SUM(@A1:A5) passes over a text there), an
    /// array to its first value.
    /// </summary>
    public Value Single(Node operand, State state)
    {
        while (operand is ParenNode paren)
            operand = paren.Inner;
        // What follows the sign is calculated as an argument that takes anything would be: in a formula of the older
        // kind a function there cuts its ranges (Excel writes @LEN(@A1:A3)), a calculation among arrays stays one of
        // arrays and gives its first value.
        if (Mode == FormulaKind.Plain)
            state = Child('R', state, operand, false);
        else if (Mode == FormulaKind.Array && operand is BinaryNode { Joins: false } binary)
        {
            // In an array formula Excel keeps the sign with the first part of a calculation: {=SUM(@(B1:B3+A1:A3))}
            // adds the one cell of B1:B3 to each of A1:A3 (measured with formulas entered through Excel, which shows
            // them as @B1:B3+A1:A3; what it makes of such a formula read from a file is not known).
            var from = chain.Count;
            for (var next = binary; next != null; next = Below(next))
                chain.Add(next);
            var first = Spreadable(Single(chain[^1].Left, state));
            for (var i = chain.Count - 1; i >= from; i--)
                first = Work(chain[i], first, Operand(chain[i].Right, 'v', state), false);
            chain.RemoveRange(from, chain.Count - from);
            return first;
        }
        var value = Eval(operand, state, single: Mode == FormulaKind.Plain);
        if (value.IsReference)
            return Crossing(value.Reference);
        return value.IsArray ? Item(value.Array.First) : value;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Functions

    /// <summary>The function a part names, where it is one of Excel's; found once and kept with the part.</summary>
    Function? Bind(FunctionNode node)
    {
        if (node.Bound is Function known)
            return known;
        if (node.Bound != null)
            return null;
        var found = Functions.Find(node.Name);
        // A newer function written without the prefix files give it is none Excel knows: it looks for a function of
        // that name elsewhere (a macro's), as for any name it does not know (CONCAT( in a file shows #NAME?, measured
        // with a workbook another program wrote; _xlfn.CONCAT( is the function).
        if (found != null && ReferenceEquals(Functions.Plain(node.Name), node.Name) && TypedFormula.Stored(found.Name).StartsWith("_xlfn.", StringComparison.Ordinal))
            found = null;
        // A name of the sheet's or of LET's may stand in a function's place; that it is none of Excel's is kept too.
        node.Bound = (object?)found ?? NoFunction;
        return found;
    }

    static readonly object NoFunction = new();

    Value Function(FunctionNode node, State state, bool single)
    {
        if (Bind(node) is not { } function)
            return CallNamed(node, state);
        // Nobody can type a call with fewer arguments than the function takes, but a file may hold one.
        if (node.Arguments.Length < function.Least)
            return Value.BadValue;
        if (function.Form != null)
            return function.Form(this, node, state, single);
        if (function.Call == null)
            return NotAvailable(function.Name);
        return Apply(function, node, state);
    }

    /// <summary>A function of values: its arguments are brought into the form their classes ask for; where an argument that is one value comes as an array, the function is calculated item by item.</summary>
    Value Apply(Function function, FunctionNode node, State state)
    {
        var written = node.Arguments;
        var mark = Mark();
        var arguments = Rent(written.Length);
        var lift = false;
        var rootSlot = IsRoot(node);
        // In an array formula for several cells, an argument that is one value by its nature (what VLOOKUP looks up, the
        // row INDEX takes) is worked on item by item like any other; but by the cell's place where the function is
        // calculated by place already, where the formula has one cell only, and where a function that gives cells
        // stands for a reference (SUM(INDEX(B1:B3, A1:A3)) is the one cell of each row).
        var lifting = Mode == FormulaKind.Array && state != State.Placed && !Range.IsSingleCell
                      && !(function.Is(FunctionFlags.Placing) && slot is 'R' or 'x' or 'c' or 'F' or 'G');
        for (var i = 0; i < written.Length; i++)
        {
            var cls = function.Class(i);
            var value = function.Is(FunctionFlags.Cube) && written[i] is NameNode { Sheet: null } name && Calc.Cubes.Choice(name.Name) is { } choice ? Value.Of(choice)
                : Operand(written[i], lifting && cls == 'V' ? 'L' : cls == 'x' && function.Is(FunctionFlags.TakesCells) ? 'c' : cls, cls == 'a' ? Referred(function, state) : state, rootSlot);
            // N, T and the former add-in functions take a value as it comes, and where a formula of the older kind
            // comes to its own one value, an array that comes is no value to them: #VALUE!, before any other
            // argument's error (measured: N(Items) where Items is a name for {1,2,3}, EDATE(Items,1/0)).
            if (cls == 'x' && state == State.Scalar && !nested && value.IsArray && (function.Is(FunctionFlags.AddIn) || function.Name is "N" or "T"))
                value = Value.BadValue;
            // Nothing is no array: an argument left empty where a function takes one, or an empty value (measured over
            // every function: ROWS(+Z99), HSTACK(1,+Z99), INDEX(,1), XMATCH(2,), MAP(,…) are #VALUE!, ROWS(Z99) is 1).
            if (cls is 'A' or 'a' && value.Kind is Kind.Missing or Kind.Empty && !function.Is(FunctionFlags.TakesNothing))
                value = Value.BadValue;
            if (Lifted(function, i, value))
                lift = true;
            arguments[i] = value;
        }
        Here = state;
        Lifting = false;
        var result = lift ? Lift(function, arguments) : Invoke(function, arguments);
        Release(mark);
        return result;
    }

    /// <summary>
    /// The state a function that gives several values or cells calculates the reference it works on in (class a):
    /// one value, as where a plain formula begins, and in an array formula the one at the cell's place, wherever the
    /// function stands (measured: Excel writes SUM(VSTACK(OFFSET(E1,@{0;3},0,3,1))) and
    /// SUMPRODUCT(TAKE(OFFSET(E1,@{0;3},0,3,1),1)), but SUM(ROWS(OFFSET(E1,{0;3},0,3,1))) is 2; entered for two cells,
    /// SUM(VSTACK(OFFSET(E1,{0;3},0,3,1))) adds E1:E3 in one and E4:E6 in the other).
    /// </summary>
    State Referred(Function function, State state) =>
        state == State.Dynamic || !function.Is(FunctionFlags.Array | FunctionFlags.Reference) ? state
        : Mode == FormulaKind.Array ? State.Placed : State.Scalar;

    /// <summary>What is made of the items at one place of several arrays.</summary>
    public delegate Value Combiner<T>(Evaluator evaluator, ref T state, ReadOnlySpan<Value> items);

    /// <summary>
    /// Works on several operands place by place: where some are arrays, the result is an array with, at each place,
    /// what the combiner makes of the items there (a single value serves every place, an array too small leaves
    /// #N/A); where none is, the result is what the combiner makes of the operands themselves.
    /// </summary>
    public Value Broadcast<T>(ReadOnlySpan<Value> operands, ref T state, Combiner<T> combine)
    {
        var (rows, columns, alike, arrays) = (1, 1, true, 0);
        var (heldRows, heldColumns) = (0, 0);
        foreach (ref readonly var operand in operands)
        {
            if (!operand.IsArray)
                continue;
            var array = operand.Array;
            if (arrays++ > 0 && (array.Rows != rows || array.Columns != columns))
                alike = false;
            rows = Math.Max(rows, array.Rows);
            columns = Math.Max(columns, array.Columns);
            heldRows = Math.Max(heldRows, array.HeldRows);
            heldColumns = Math.Max(heldColumns, array.HeldColumns);
        }
        if (arrays == 0)
            return combine(this, ref state, operands);
        if (!alike)
            (heldRows, heldColumns) = (rows, columns);
        if ((long)heldRows * heldColumns > ArrayValue.Largest)
            return ArrayValue.Beyond(rows, columns);
        var mark = Mark();
        var items = Rent(operands.Length);
        Value rest = default;
        if (heldRows < rows || heldColumns < columns)
        {
            for (var i = 0; i < operands.Length; i++)
                items[i] = operands[i].IsArray ? operands[i].Array.Rest : operands[i];
            rest = combine(this, ref state, items);
        }
        var result = new ArrayValue(rows, columns, heldRows, heldColumns, rest);
        var held = result.Held;
        var at = 0;
        for (var r = 0; r < result.HeldRows; r++)
        {
            for (var c = 0; c < result.HeldColumns; c++)
            {
                for (var i = 0; i < operands.Length; i++)
                    items[i] = operands[i].IsArray ? operands[i].Array.Spread(r, c) : operands[i];
                var item = combine(this, ref state, items);
                if (item.IsArray)
                    item = item.Array.First;
                if (item.IsReference)
                    result.HasReferences = true;
                held[at++] = item.IsMissing ? Value.Empty : item;
            }
        }
        Release(mark);
        return Value.Of(result);
    }

    /// <summary>A value for working place by place: a range of several cells becomes the array of its values, a single cell its value.</summary>
    public Value Spreadable(in Value value)
    {
        if (!value.IsReference)
            return value;
        var reference = value.Reference;
        return reference.IsSingleCell ? Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : ToArray(reference);
    }

    /// <summary>Calls a function with arguments that are in the form it takes.</summary>
    public Value Invoke(Function function, ReadOnlySpan<Value> arguments)
    {
        if (RichValue.Met && !Calc.Plainly && !function.Is(FunctionFlags.TakesRich))
            return InvokePlainly(function, arguments);
        if (function.Is(FunctionFlags.AddIn))
            return InvokeAddIn(function, arguments);
        // The first argument that is no good as it stands: an error among the single values.
        var first = -1;
        Value bad = default;
        if (!function.Is(FunctionFlags.TakesErrors))
        {
            for (var i = 0; i < arguments.Length; i++)
            {
                ref readonly var argument = ref arguments[i];
                if (argument.Kind == Kind.Error && function.Class(i) is not ('R' or 'A' or 'a' or 'B' or 'F' or 'G'))
                {
                    (first, bad) = (i, argument);
                    break;
                }
            }
            if (first == 0)
                return bad;
        }
        if (first > 0)
        {
            // Excel reads the arguments in their order and the first that is no good decides: a text where a number is
            // asked for comes before an error value written after it (ROUND("a", 1/0) is #VALUE!, ROUND(1/0, "a") #DIV/0!).
            // The function is asked what it makes of the arguments before the bad one; that one and the errors after it are left out.
            var mark = Mark();
            var before = Rent(arguments.Length);
            for (var i = 0; i < arguments.Length; i++)
                before[i] = i == first || i > first && arguments[i].Kind == Kind.Error ? Value.Empty : arguments[i];
            var probe = new Args(this, before);
            var spent = Spent;
            Calculated(function, ref probe);
            Spent = spent;
            var failure = probe.Failed && probe.FailedAt < first ? probe.Failure : bad;
            Release(mark);
            return failure;
        }
        var args = new Args(this, arguments);
        var result = Calculated(function, ref args);
        return args.Failed ? args.Failure : result;
    }

    /// <summary>
    /// Calls a function that was an add-in once: what it does not take counts where the function reads it, the bad
    /// argument it reads first deciding, and one it never comes to still makes the result that error.
    /// </summary>
    Value InvokeAddIn(Function function, ReadOnlySpan<Value> arguments)
    {
        var args = new Args(this, arguments, function);
        var result = Calculated(function, ref args);
        if (args.Failed)
            return args.Failure;
        if (result.Kind == Kind.Error)
            return result;
        var errors = !function.Is(FunctionFlags.TakesErrors);
        for (var i = 0; i < arguments.Length; i++)
        {
            ref readonly var argument = ref arguments[i];
            if (args.WasRead(i))
                continue;
            var cls = function.Class(i);
            if (argument.Kind == Kind.Error)
            {
                if (errors && cls is not ('R' or 'A' or 'a' or 'B' or 'F' or 'G'))
                    return argument;
            }
            else if (cls == 'x' && NotTaken(argument, i < function.Least, out var bad))
                return bad;
        }
        return result;
    }

    /// <summary>
    /// What a function that was an add-in once does not take as an argument, with the error it answers: an argument
    /// it needs left empty (#N/A), a logical value, written or in a cell (#VALUE!), a range of several cells (#VALUE!).
    /// </summary>
    public bool NotTaken(in Value argument, bool needed, out Value failure)
    {
        failure = Value.BadValue;
        switch (argument.Kind)
        {
            case Kind.Missing:
                failure = Value.NA;
                return needed;
            case Kind.Logical:
                return true;
            case Kind.Reference:
                var reference = argument.Reference;
                if (!reference.IsSingleCell)
                    return true;
                var cell = Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
                if (cell.Kind == Kind.Error)
                    failure = cell;
                return cell.Kind is Kind.Logical or Kind.Error;
            default:
                return false;
        }
    }

    /// <summary>A function of single values calculated for every item of the arrays among its arguments; a single value serves every item, an array too small leaves #N/A.</summary>
    Value Lift(Function function, ReadOnlySpan<Value> arguments)
    {
        var (rows, columns, alike, arrays) = (1, 1, true, 0);
        var (heldRows, heldColumns) = (0, 0);
        for (var i = 0; i < arguments.Length; i++)
        {
            if (!Lifted(function, i, arguments[i]))
                continue;
            var array = arguments[i].Array;
            if (arrays++ > 0 && (array.Rows != rows || array.Columns != columns))
                alike = false;
            rows = Math.Max(rows, array.Rows);
            columns = Math.Max(columns, array.Columns);
            heldRows = Math.Max(heldRows, array.HeldRows);
            heldColumns = Math.Max(heldColumns, array.HeldColumns);
        }
        if (!alike)
            (heldRows, heldColumns) = (rows, columns);
        else if (heldRows == 0 || heldColumns == 0)
            // The first call is made for an item of its own also where all of them are alike (see Spent).
            (heldRows, heldColumns) = (1, 1);
        if ((long)heldRows * heldColumns > ArrayValue.Largest)
            return ArrayValue.Beyond(rows, columns);
        var mark = Mark();
        var singles = Rent(arguments.Length);
        var keeps = function.Is(FunctionFlags.KeepsReferences);
        Value rest = default;
        if (heldRows < rows || heldColumns < columns)
        {
            for (var i = 0; i < arguments.Length; i++)
                singles[i] = Lifted(function, i, arguments[i]) ? arguments[i].Array.Rest
                    : function.Class(i) == 'w' && arguments[i].IsArray ? arguments[i].Array.First : arguments[i];
            (Lifting, Spent) = (true, int.MaxValue);
            rest = Element(Invoke(function, singles), keeps, out _);
        }
        Spent = 0;
        var result = new ArrayValue(rows, columns, heldRows, heldColumns, rest);
        var held = result.Held;
        var at = 0;
        for (var r = 0; r < result.HeldRows; r++)
        {
            for (var c = 0; c < result.HeldColumns; c++)
            {
                for (var i = 0; i < arguments.Length; i++)
                {
                    var cls = function.Class(i);
                    if (!Lifted(function, i, arguments[i]))
                    {
                        // The columns VLOOKUP gives at once are for one value looked up: with several, the first column of them.
                        singles[i] = cls == 'w' && arguments[i].IsArray ? arguments[i].Array.First : arguments[i];
                        continue;
                    }
                    var item = arguments[i].Array.Spread(r, c);
                    // An item that is a reference is one only to the functions that take references.
                    singles[i] = item.IsReference && cls is not ('x' or 'F' or 'G') ? Value.BadValue : item;
                }
                Lifting = true;
                held[at++] = Element(Invoke(function, singles), keeps, out var reference);
                if (reference)
                    result.HasReferences = true;
            }
        }
        Release(mark);
        return Value.Of(result);
    }

    /// <summary>
    /// Whether a function is calculated item by item over an argument: an array where one value is taken, and an
    /// array where a range is taken. Of an array of ranges (what OFFSET gives for several rows at once) COUNTIF counts
    /// in each; an item that is no range is none to the function, so ROW of a name for {1,2,3} is #VALUE! three times.
    /// </summary>
    static bool Lifted(Function function, int index, in Value argument) =>
        argument.IsArray && function.Class(index) is 'v' or 'x' or 'V' or 'F' or 'G';

    /// <summary>A function's result as an item of an array: of several values the first; a reference is read unless the function's references are kept.</summary>
    Value Element(in Value value, bool keep, out bool reference)
    {
        reference = false;
        switch (value.Kind)
        {
            case Kind.Array:
                return Element(value.Array.First, keep, out reference);
            case Kind.Reference:
                if (keep)
                {
                    reference = true;
                    return value;
                }
                var cells = value.Reference;
                return Calc.Read(cells.Sheet, cells.Range.Row, cells.Range.Column);
            case Kind.Lambda:
                return Value.BadCalculation;
            case Kind.Missing:
                return Value.Empty;
            default:
                return value;
        }
    }

    /// <summary>What stands in a function's place and is none of Excel's functions: a name LET or LAMBDA gave a function, a defined name that holds one, a function of the host's.</summary>
    Value CallNamed(FunctionNode node, State state)
    {
        var name = node.Name;
        Value target;
        if (Scope.Find(scope, name) is { } local)
            target = local.Value;
        else if (Book.Names.Find(name, Sheet) is { IsMacro: false } defined)
            target = Named(defined, state);
        else if ((Calc.Host(Hosted(name)) ?? Calc.Macros?.Find(Hosted(name))) is { } host)
            return CallHost(host, node, state);
        else if (Calc.Macros is { KnowsAll: true } && Sheet.Kind != SheetKind.Macro)
            return Value.BadName;
        else
        {
            Unknown = true;
            Missing ??= name;
            return Value.BadName;
        }
        if (target.IsError)
            return target;
        // A name of cells calls none (measured: =Total(1) with Total for =Data!$A$1:$A$5 is #REF!), unless a macro begins there.
        if (target.IsReference)
            return target.Reference.Sheet.Kind == SheetKind.Macro && Calc.Macros?.Find(Hosted(name)) is { } macro ? CallHost(macro, node, state) : Value.BadReference;
        if (!target.IsLambda)
            return Value.BadValue;
        return CallLambda(target.Lambda, node.Arguments, state);
    }

    /// <summary>The name of a host's function as files write it: a function with the name of one of Excel's newer ones marked as _xludf.CONCAT.</summary>
    internal static string Hosted(string name) => name.StartsWith("_xludf.", StringComparison.OrdinalIgnoreCase) ? name[7..] : Functions.Plain(name);

    /// <summary>The items of an array as values, the cells of items that are references read.</summary>
    internal ArrayValue Read(ArrayValue array)
    {
        if (!array.HasReferences)
            return array;
        var read = new ArrayValue(array.Rows, array.Columns, array.HeldRows, array.HeldColumns, Item(array.Rest));
        for (var r = 0; r < array.HeldRows; r++)
        {
            for (var c = 0; c < array.HeldColumns; c++)
                read[r, c] = Item(array[r, c]);
        }
        return read;
    }

    Value CallHost(Call host, FunctionNode node, State state)
    {
        var mark = Mark();
        var arguments = Rent(node.Arguments.Length);
        for (var i = 0; i < arguments.Length; i++)
            arguments[i] = Operand(node.Arguments[i], 'R', state);
        var args = new Args(this, arguments);
        var result = host(ref args);
        Release(mark);
        return args.Failed ? args.Failure : result;
    }

    /// <summary>A value called with arguments: LAMBDA(x, x + 1)(5). Cells are none to call (measured: =A1(1), =(A1)(1) and =30:30(1) are #REF!).</summary>
    Value Call(CallNode node, State state)
    {
        var target = Eval(node.Target, state);
        if (target.IsError)
            return target;
        if (target.IsReference)
            return Value.BadReference;
        if (!target.IsLambda)
            return Value.BadValue;
        return CallLambda(target.Lambda, node.Arguments, state);
    }

    Value CallLambda(Lambda lambda, Node[] written, State state)
    {
        var mark = Mark();
        var arguments = Rent(written.Length);
        for (var i = 0; i < written.Length; i++)
            arguments[i] = Operand(written[i], 'R', state);
        var result = Invoke(lambda, arguments, state);
        Release(mark);
        return result;
    }

    /// <summary>How deep functions made by LAMBDA may call each other and themselves.</summary>
    const int DeepestLambda = 200;

    /// <summary>
    /// Calls a function made by LAMBDA with values for its parameters. Too many values are #VALUE!, and so are too few
    /// for the parameters that have to be given; a parameter that may be left out and is, or whose value is left
    /// empty between the commas, is without a value (ISOMITTED says so).
    /// </summary>
    public Value Invoke(Lambda lambda, ReadOnlySpan<Value> arguments, State state)
    {
        // A function named alone takes as many values as it is given: SUM(x) where GROUPBY gives one, PERCENTOF(x, y) where it gives two.
        if (lambda.Named != null)
            lambda = Functions.Named(lambda.Named, arguments.Length);
        if (arguments.Length > lambda.Parameters.Length || arguments.Length < lambda.Required)
            return Functions.Miscalled(1);
        if (lambdaDepth >= DeepestLambda || !Calc.EnoughStack())
            return Value.BadNumber;
        var bound = lambda.Scope;
        for (var i = 0; i < lambda.Parameters.Length; i++)
            bound = new Scope(lambda.Parameters[i], i < arguments.Length ? arguments[i] : Value.Missing, bound);
        var saved = scope;
        scope = bound;
        lambdaDepth++;
        var result = Eval(lambda.Body, state);
        lambdaDepth--;
        scope = saved;
        return result;
    }

    /// <summary>The names in reach: what LAMBDA keeps with the function it makes.</summary>
    public Scope? Names => scope;

    /// <summary>Calculates a part with one more name in reach (LET).</summary>
    public void Push(string name, in Value value) => scope = new Scope(name, value, scope);

    public void Pop(Scope? to) => scope = to;

    /// <summary>A parameter's name without the prefix files write before it (_xlpm.).</summary>
    public static string Parameter(string name) => name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ? name[6..] : name;

    /// <summary>
    /// What a name LET or LAMBDA gives is looked up by: the name as it is written. Files write a prefix before it where it
    /// is given and where it is used (another where a parameter may be left out, only where it is given), and without the
    /// prefix it is another name (measured with files written so: LET(_xlpm.x,1,x+1) is #NAME?, and so is LET(_xlpm.f,…,f(2));
    /// a file that gives one without the prefix Excel does not open at all).
    /// </summary>
    public static string Key(string name) => name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) ? "_xlpm." + name[6..] : name;

    // ----------------------------------------------------------------------------------------------------------
    // Names

    Value Name(NameNode node, State state)
    {
        if (node.Sheet == null && scope != null && Scope.Find(scope, node.Name) is { } local)
            return local.Value;
        Worksheet? owner = Sheet;
        if (node.Sheet != null)
        {
            if (node.Sheet.Book != null)
                return Calc.External(this, node.Sheet, node.Name);
            // A sheet before a name means the name of that sheet; a workbook's own file name means the workbook's.
            owner = node.Sheet.First != null ? Book.Sheet(node.Sheet.First) : null;
            if (owner == null && node.Sheet.First != null && Book.Names.Find(node.Name, null) is { } global)
                return Named(global, state);
        }
        if (Book.Names.Find(node.Name, owner) is { } defined)
            return Named(defined, state);
        // A table's name alone, which users write for its rows of data, is Sales[] in files, and Sales there a name nobody
        // has defined (measured with a file written so: SUM(Sales) is #NAME?, ISREF(Sales) FALSE).
        // A function's name alone is the function as a value (GROUPBY(A2:A9, B2:B9, SUM)). Files write _xleta.SUM; without the
        // prefix it is a name like any other (measured with a file written so: TYPE(SUM) is 16, ERROR.TYPE(SUM) 5).
        if (node.Sheet == null && node.Name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase) && Functions.Named(node.Name) is { } function)
            return Value.Of(function);
        return Value.BadName;
    }

    /// <summary>How deep names may refer to names.</summary>
    const int DeepestName = 64;

    /// <summary>
    /// A defined name's value: what its formula gives for the cell being calculated (a relative reference in a name
    /// counts from the cell that uses the name). Names are calculated as arrays are: a name for a range times two is
    /// every value of the range times two.
    /// </summary>
    Value Named(DefinedName name, State state)
    {
        if (name.Parts is not { } parts)
            return name.Text.Length == 0 ? Value.BadName : NotAvailable("name " + name.Name);
        if (nameDepth >= DeepestName || !Calc.EnoughStack())
            return Value.BadReference;
        var saved = scope;
        scope = null;
        nameDepth++;
        var value = Eval(parts.Root, state == State.Dynamic ? State.Dynamic : State.Arrays);
        nameDepth--;
        scope = saved;
        return value;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Values read as what a function needs

    /// <summary>A value as a number: a text that reads as one is one, a logical value is 1 or 0, nothing is 0; a single cell is read.</summary>
    public bool ToNumber(in Value value, out double number, out Value failure)
    {
        if (Lotus)
            return LotusNumber(value.Kind <= Kind.Missing ? value : One(value), out number, out failure);
        if (value.Kind <= Kind.Missing)
            return Operators.ToNumber(value, Calc, out number, out failure);
        return Operators.ToNumber(One(value), Calc, out number, out failure);
    }

    /// <summary>A value as a text: a number as it is written in general, a logical value as its word.</summary>
    public bool ToText(in Value value, out string text, out Value failure)
    {
        if (Lotus)
            return LotusText(value.Kind <= Kind.Missing ? value : One(value), out text, out failure);
        if (value.Kind <= Kind.Missing)
            return Operators.ToText(value, Culture, out text, out failure);
        return Operators.ToText(One(value), Culture, out text, out failure);
    }

    /// <summary>A value as a logical value: a number other than zero is TRUE, a text only where it is the word for TRUE or FALSE.</summary>
    public bool ToLogical(in Value value, out bool logical, out Value failure)
    {
        var one = value.Kind <= Kind.Missing ? value : One(value);
        failure = default;
        switch (one.Kind)
        {
            case Kind.Logical:
            case Kind.Number:
                logical = !Arithmetic.IsNothing(one.Number);
                return true;
            case Kind.Empty:
            case Kind.Missing:
                logical = false;
                return true;
            case Kind.Text:
                if (!Lotus && Culture.IsTrue(one.Text))
                    return logical = true;
                logical = false;
                if (Lotus || Culture.IsFalse(one.Text))
                    return true;
                failure = Value.BadValue;
                return false;
            case Kind.Error:
                logical = false;
                failure = one;
                return false;
            default:
                logical = false;
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>What stands for one value where a function asks for one and was given more: a single cell is read, an array gives its first item; a range of several cells is no value.</summary>
    public Value One(in Value value)
    {
        switch (value.Kind)
        {
            case Kind.Reference:
                var reference = value.Reference;
                return reference.IsSingleCell ? Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : Value.BadValue;
            case Kind.Array:
                return Item(value.Array.First);
            case Kind.Lambda:
                return Value.BadCalculation;
            default:
                return value;
        }
    }

    /// <summary>A number as a whole number: what is behind the decimal point is cut off; numbers beyond what counts are the largest that does.</summary>
    public static int Whole(double number) =>
        number >= int.MaxValue ? int.MaxValue : number <= int.MinValue ? int.MinValue : double.IsNaN(number) ? 0 : (int)number;

    // ----------------------------------------------------------------------------------------------------------
    // Room for arguments: taken and given back in the order of the calls, so calculating allocates nothing for them

    const int ChunkSize = 1024;
    Value[][] chunks = [new Value[ChunkSize]];
    int chunk, used;

    (int Chunk, int Used) Mark() => (chunk, used);

    Span<Value> Rent(int count)
    {
        if (count == 0)
            return default;
        if (used + count > ChunkSize)
        {
            if (++chunk == chunks.Length)
                System.Array.Resize(ref chunks, chunks.Length * 2);
            chunks[chunk] ??= new Value[Math.Max(ChunkSize, count)];
            if (chunks[chunk].Length < count)
                chunks[chunk] = new Value[count];
            used = 0;
        }
        var span = chunks[chunk].AsSpan(used, count);
        used += count;
        return span;
    }

    void Release((int Chunk, int Used) mark)
    {
        // What was held is let go of, so the values do not outlive the calculation.
        while (chunk > mark.Chunk)
        {
            chunks[chunk].AsSpan(0, used).Clear();
            chunk--;
            used = ChunkSize;
        }
        if (used > mark.Used)
            chunks[chunk].AsSpan(mark.Used, Math.Min(used, chunks[chunk].Length) - mark.Used).Clear();
        used = mark.Used;
    }
}
