using FreeSlate.Vba;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Runs macros of Excel 4: formulas one below the other on a macro sheet, each of which is worked out and leaves its value in its cell, until one of them says RETURN or HALT. What is said of how a macro goes on
/// was measured (questions vba/macrorest/05): a cell that is not reached keeps the value it had, the names a macro sets belong to its sheet, and an error value ends nothing.
/// </summary>
/// <param name="excel">The application the macro works in.</param>
/// <param name="token">Ends it.</param>
sealed partial class MacroSheetRun(ExcelApplication excel, CancellationToken token)
{
    /// <summary>How many macros may call each other. Excel's own limit is told nowhere; formulas would run out of stack.</summary>
    const int Deepest = 64;

    /// <summary>A loop that goes on: its first cell, and how it takes its next turn.</summary>
    sealed class Loop(int row, string kind)
    {
        public int Row => row;
        public string Kind => kind;
        public string Name = "";
        public double Next, Last, Step;
        public IEnumerator<RangeObject>? Cells;
    }

    /// <summary>A macro that runs.</summary>
    sealed class Frame(Worksheet sheet, CellRef start, VbaValue[] arguments)
    {
        public Worksheet Sheet = sheet;
        public int Row = start.Row, Column = start.Column;

        /// <summary>The cell that is worked out.</summary>
        public int At = start.Row;
        public VbaValue[] Arguments => arguments;
        public int Taken;
        public int? ResultType;
        public readonly Stack<Loop> Loops = [];
        public bool IsOver;
        public VbaValue Result = VbaValue.Error(2042);

        /// <summary>Whether it is a formula a macro in VBA gave ExecuteExcel4Macro: its texts name cells in English letters, "R1C1", those of macro sheets in the user's (measured).</summary>
        public bool IsAsked { get; init; }
    }

    readonly Stack<Frame> frames = [];

    /// <summary>What names mean that the macros have set.</summary>
    readonly Dictionary<(Worksheet Sheet, string Name), VbaValue> names = new(new NameComparer());

    /// <summary>Formulas read, by the text of their cells.</summary>
    readonly Dictionary<Formula, ParsedFormula?> read = [];

    long steps;

    /// <summary>Whether a macro said HALT: none goes on.</summary>
    public bool IsHalted { get; private set; }

    /// <summary>Whether errors of commands are told: ERROR(FALSE) has the macro go on with the next cell.</summary>
    bool tells = true;

    (Worksheet Sheet, CellRef Cell)? onError;

    sealed class NameComparer : IEqualityComparer<(Worksheet Sheet, string Name)>
    {
        public bool Equals((Worksheet Sheet, string Name) a, (Worksheet Sheet, string Name) b) => a.Sheet == b.Sheet && string.Equals(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);

        public int GetHashCode((Worksheet Sheet, string Name) key) => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Name);
    }

    Frame Now => frames.Peek();

    void Count()
    {
        token.ThrowIfCancellationRequested();
        if (excel.MacroSheetStepLimit > 0 && ++steps > excel.MacroSheetStepLimit)
            throw new OperationCanceledException($"The macro took more than {excel.MacroSheetStepLimit} steps.");
    }

    /// <summary>Runs the macro that begins at a cell and gives what it returns.</summary>
    public async ValueTask<VbaValue> CallAsync(Worksheet sheet, CellRef start, VbaValue[] arguments)
    {
        if (frames.Count >= Deepest)
            throw ExcelErrors.Failed("Too many macros call each other.");
        var frame = new Frame(sheet, start, arguments);
        frames.Push(frame);
        try
        {
            while (!frame.IsOver && !IsHalted)
            {
                Count();
                // Below the last cell there is nothing that could say RETURN.
                if (frame.Row >= frame.Sheet.Cells.RowCount)
                    break;
                frame.At = frame.Row++;
                if (FormulaAt(frame.Sheet, frame.At, frame.Column) is not { } formula)
                    continue;
                try
                {
                    await StepAsync(frame, formula.Root);
                }
                catch (Exception e) when ((e as VbaException ?? Execution.Translated(e)) != null)
                {
                    await FailedAsync(frame, e as VbaException ?? Execution.Translated(e)!);
                }
            }
            // Cells are what they are worth, where RESULT says nothing else (measured).
            return frame.ResultType is { } type ? Typed(frame.Result, type) : Plain(frame.Result);
        }
        finally
        {
            frames.Pop();
        }
    }

    /// <summary>A command could not do what it was told: the macro goes on, or another looks at it, or all ends with the error.</summary>
    async ValueTask FailedAsync(Frame frame, VbaException error)
    {
        Store(frame.Sheet, frame.At, frame.Column, VbaValue.Error(2015));
        if (!tells)
            return;
        if (onError is { } other)
        {
            await CallAsync(other.Sheet, other.Cell, []);
            return;
        }
        throw new VbaException(error.Number, $"{error.Message} ({frame.Sheet.Name}!{new CellRef(frame.At, frame.Column)})");
    }

    ParsedFormula? FormulaAt(Worksheet sheet, int row, int column)
    {
        if (!sheet.Cells.TryGet(row, column, out var cell) || cell.Formula is not { } formula)
            return null;
        if (!read.TryGetValue(formula, out var parsed))
            read[formula] = parsed = FormulaParser.TryParse(formula.Text, formula.Row, formula.Column);
        return parsed;
    }

    static Node Bare(Node node)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        return node;
    }

    /// <summary>What a cell says: the name of its function with how many arguments it is given; "" for other formulas.</summary>
    (string Name, Node[] Arguments) Says(Worksheet sheet, int row, int column) =>
        FormulaAt(sheet, row, column) is { } formula && Bare(formula.Root) is FunctionNode function ? (function.Name.ToUpperInvariant(), function.Arguments) : ("", []);

    static int Given(Node[] arguments) => arguments is [MissingNode] ? 0 : arguments.Length;

    /// <summary>Works out one cell.</summary>
    async ValueTask StepAsync(Frame frame, Node root)
    {
        root = Bare(root);
        VbaValue value = true;
        // GOTO goes to another cell, and the value of the cell with GOTO stays where that stands.
        var (sheet, at, column) = (frame.Sheet, frame.At, frame.Column);
        if (root is FunctionNode function)
        {
            var (name, a) = (function.Name.ToUpperInvariant(), function.Arguments);
            switch (name)
            {
                case "IF" when a.Length == 1:
                    if (!await TruthAsync(a[0]))
                        await OtherwiseAsync(frame);
                    break;
                case "ELSE" or "ELSE.IF":
                    // What comes before it was done: the macro goes on behind END.IF.
                    frame.Row = Behind(frame, frame.At, "IF", "END.IF");
                    break;
                case "END.IF":
                    break;
                case "FOR":
                    {
                        var loop = new Loop(frame.At, name)
                        {
                            Name = (await ValueAsync(a[0])).ToText(), Next = (await ValueAsync(a[1])).ToDouble(), Last = (await ValueAsync(a[2])).ToDouble(), Step = a.Length > 3 ? (await ValueAsync(a[3])).ToDouble() : 1,
                        };
                        frame.Loops.Push(loop);
                        Turn(frame, loop);
                        break;
                    }
                case "FOR.CELL":
                    {
                        var loop = new Loop(frame.At, name) { Name = (await ValueAsync(a[0])).ToText(), Cells = Each(a.Length > 1 && a[1] is not MissingNode ? await CellsAsync(a[1]) : Selection(), a.Length > 2 && await TruthAsync(a[2])).GetEnumerator() };
                        frame.Loops.Push(loop);
                        Turn(frame, loop);
                        break;
                    }
                case "WHILE":
                    if (frame.Loops.Count == 0 || frame.Loops.Peek().Row != frame.At)
                        frame.Loops.Push(new Loop(frame.At, name));
                    if (!await TruthAsync(a[0]))
                        Leave(frame, frame.At);
                    break;
                case "NEXT":
                    if (!frame.Loops.TryPeek(out var last))
                        throw ExcelErrors.Failed("NEXT stands behind no loop.");
                    if (last.Kind == "WHILE")
                        frame.Row = last.Row;
                    else
                    {
                        frame.Row = last.Row + 1;
                        Turn(frame, last);
                    }
                    break;
                case "BREAK":
                    if (frame.Loops.Count == 0)
                        throw ExcelErrors.Failed("BREAK stands in no loop.");
                    Leave(frame, frame.At);
                    break;
                default:
                    value = await ValueAsync(root);
                    break;
            }
        }
        // width=5 gives a name a value, as SET.NAME does.
        else if (root is BinaryNode { Op: BinaryOp.Equal, Left: NameNode { Sheet: null } named } set)
            SetName(frame.Sheet, named.Name, await ValueAsync(set.Right));
        else
            value = await ValueAsync(root);
        Store(sheet, at, column, value);
    }

    /// <summary>Works out one formula that stands in no cell, as if it stood in the first of a sheet.</summary>
    public async ValueTask<VbaValue> ExecuteAsync(Worksheet sheet, ParsedFormula formula)
    {
        frames.Push(new Frame(sheet, default, []) { IsAsked = true });
        try
        {
            Count();
            // Of several values the first (measured).
            var value = Plain(await ValueAsync(formula.Root));
            return value.AsArray is { Length: > 0 } values ? values.ElementAt(0) : value;
        }
        catch (Exception e) when ((e as VbaException ?? Execution.Translated(e)) is { Number: not (445 or 70 or 18) })
        {
            // A command that fails is a value there, no error (measured). What is not done here, or not allowed, is said.
            return VbaValue.Error(2015);
        }
        finally
        {
            frames.Pop();
        }
    }

    /// <summary>The next turn of a loop, or what comes behind it.</summary>
    void Turn(Frame frame, Loop loop)
    {
        if (loop.Kind == "FOR")
        {
            if (loop.Step >= 0 ? loop.Next > loop.Last : loop.Next < loop.Last)
            {
                // The name keeps the first value that is too much (measured: 13 after a loop from 1 to 10 by 3).
                SetName(frame.Sheet, loop.Name, VbaValue.Double(loop.Next));
                Leave(frame, loop.Row);
                return;
            }
            SetName(frame.Sheet, loop.Name, VbaValue.Double(loop.Next));
            loop.Next += loop.Step;
            return;
        }
        if (loop.Cells?.MoveNext() != true)
        {
            Leave(frame, loop.Row);
            return;
        }
        SetName(frame.Sheet, loop.Name, loop.Cells.Current);
    }

    static IEnumerable<RangeObject> Each(RangeObject cells, bool skipsBlanks)
    {
        foreach (var area in cells.Areas)
        {
            var used = cells.Sheet.UsedRange is { } u && (area.Rows == Grid.Rows || area.Columns == Grid.Columns || skipsBlanks) ? area.Intersect(u) : area;
            if (used is not { } part)
                continue;
            for (var r = part.Row; r <= part.LastRow; r++)
            {
                for (var c = part.Column; c <= part.LastColumn; c++)
                {
                    if (!skipsBlanks || cells.Sheet.Cells.TryGet(r, c, out var cell) && (cell.HasFormula || cell.Kind != ValueKind.Empty))
                        yield return new RangeObject(cells.Sheet, new RangeRef(r, c, r, c));
                }
            }
        }
    }

    /// <summary>Leaves the innermost loop: the macro goes on behind its NEXT.</summary>
    /// <param name="from">A cell in the loop from which its end is looked for.</param>
    void Leave(Frame frame, int from)
    {
        frame.Loops.Pop();
        frame.Row = Behind(frame, from, "FOR", "NEXT");
    }

    /// <summary>The cell behind the one that ends what a cell stands in or begins.</summary>
    /// <param name="begins">"IF" or "FOR": others of the kind between have ends of their own.</param>
    int Behind(Frame frame, int from, string begins, string ends)
    {
        var depth = 0;
        for (var row = from + 1; row < frame.Sheet.Cells.RowCount; row++)
        {
            Count();
            var (name, a) = Says(frame.Sheet, row, frame.Column);
            if (name == ends)
            {
                if (depth-- == 0)
                    return row + 1;
            }
            else if (begins == "IF" ? name == "IF" && a.Length == 1 : name is "FOR" or "FOR.CELL" or "WHILE")
                depth++;
        }
        throw ExcelErrors.Failed($"{ends} is missing.");
    }

    /// <summary>The condition of a block is not met: the macro goes on at the ELSE.IF whose condition is, at ELSE, or behind END.IF.</summary>
    async ValueTask OtherwiseAsync(Frame frame)
    {
        var depth = 0;
        for (var row = frame.At + 1; row < frame.Sheet.Cells.RowCount; row++)
        {
            Count();
            var (name, a) = Says(frame.Sheet, row, frame.Column);
            switch (name)
            {
                case "IF" when a.Length == 1:
                    depth++;
                    break;
                case "END.IF" when depth-- == 0:
                    frame.Row = row + 1;
                    return;
                case "ELSE" or "ELSE.IF" when depth == 0:
                    var before = frame.At;
                    frame.At = row;
                    var goes = name == "ELSE" || await TruthAsync(a[0]);
                    frame.At = before;
                    Store(frame.Sheet, row, frame.Column, goes);
                    if (!goes)
                        break;
                    frame.Row = row + 1;
                    return;
            }
        }
        throw ExcelErrors.Failed("END.IF is missing.");
    }

    // ---- Values

    async ValueTask<bool> TruthAsync(Node node)
    {
        var value = Plain(await ValueAsync(node));
        return value.IsEmpty ? false : value.IsText ? throw ExcelErrors.Mismatch() : value.ToBoolean();
    }

    /// <summary>What a value is worth where cells are none: the value of the first.</summary>
    static VbaValue Plain(VbaValue value) => value.AsObject is RangeObject cells ? new RangeObject(cells.Sheet, new RangeRef(cells.Area.First)).GetDefault() : value;

    async ValueTask<RangeObject> CellsAsync(Node node) => Cells(await ValueAsync(node));

    /// <summary>The cells a value names: cells, or a text as "R2C3", which counts from the active cell.</summary>
    RangeObject Cells(VbaValue value) => value.AsObject as RangeObject ?? (value.IsText ? CellsIn(value.ToText()) : null) ?? throw ExcelErrors.Mismatch();

    /// <summary>The language of texts that name cells.</summary>
    Culture Letters => frames.Count > 0 && Now.IsAsked ? Culture.EnUS : excel.Culture;

    /// <summary>The cells a text names; null for others.</summary>
    RangeObject? CellsIn(string text, RangeObject? from = null) => excel.MacroSheetCells(text, from, Letters);

    RangeObject Selection() => excel.ActiveSheet is { HasCells: true } sheet ? new RangeObject(sheet, sheet.Selection) : throw ExcelErrors.Failed("No cells are selected.");

    /// <summary>
    /// What a part of a formula is worth: cells stay cells. What only macro sheets have is worked out here, one after the other; for the rest the workbook's calculation is asked, with the values in their places.
    /// </summary>
    async ValueTask<VbaValue> ValueAsync(Node node)
    {
        node = Bare(node);
        switch (node)
        {
            case MissingNode:
                return VbaValue.Missing;
            case NameNode { Sheet: null } named when names.TryGetValue((Now.Sheet, named.Name), out var set):
                return set;
            case RefNode { Sheet.IsActive: true } there:
                return new RangeObject(excel.ActiveSheet is { HasCells: true } front ? front : throw ExcelErrors.Failed(), there.Resolve(Now.At, Now.Column));
            case FunctionNode function when IsOwn(function):
                return await FunctionAsync(function);
            case FunctionNode { Arguments: [var condition, var then, .. var other] } function when function.Name.Equals("IF", StringComparison.OrdinalIgnoreCase) && HasOwn(function):
                return await TruthAsync(condition) ? await ValueAsync(then) : other is [var otherwise, ..] ? await ValueAsync(otherwise) : false;
            case FunctionNode { Arguments: [var place, ..] choices } function when function.Name.Equals("CHOOSE", StringComparison.OrdinalIgnoreCase) && HasOwn(function):
                return Plain(await ValueAsync(place)).ToInt32() is >= 1 and var chosen && chosen < choices.Length ? await ValueAsync(choices[chosen]) : VbaValue.Error(2015);
            case CallNode call:
                return await CalledAsync(await CellsAsync(call.Target), call.Arguments);
        }
        var parts = new Dictionary<Node, Node>(ReferenceEqualityComparer.Instance);
        await CollectAsync(node, parts);
        return Calculated(parts.Count == 0 ? node : new Filler(parts).Fill(node));
    }

    /// <summary>Works out the parts of a formula only macro sheets have, in their order.</summary>
    async ValueTask CollectAsync(Node node, Dictionary<Node, Node> parts)
    {
        switch (node)
        {
            case NameNode { Sheet: null } named when names.TryGetValue((Now.Sheet, named.Name), out var set):
                parts[node] = NodeOf(set);
                break;
            case RefNode { Sheet.IsActive: true }:
                parts[node] = NodeOf(await ValueAsync(node));
                break;
            case FunctionNode function when IsOwn(function) || function.Name.ToUpperInvariant() is "IF" or "CHOOSE" && HasOwn(function):
            case CallNode:
                parts[node] = NodeOf(await ValueAsync(node));
                break;
            case FunctionNode function:
                foreach (var argument in function.Arguments)
                    await CollectAsync(argument, parts);
                break;
            case UnaryNode unary:
                await CollectAsync(unary.Operand, parts);
                break;
            case PostfixNode postfix:
                await CollectAsync(postfix.Operand, parts);
                break;
            case ParenNode paren:
                await CollectAsync(paren.Inner, parts);
                break;
            case BinaryNode binary:
                await CollectAsync(binary.Left, parts);
                await CollectAsync(binary.Right, parts);
                break;
        }
    }

    sealed class Filler(Dictionary<Node, Node> parts) : NodeRewriter
    {
        protected override Node Reference(RefNode node) => node;

        protected override Node? Instead(Node node) => parts.GetValueOrDefault(node);

        public Node Fill(Node node) => Visit(node);
    }

    bool HasOwn(Node node) => node switch
    {
        RefNode { Sheet.IsActive: true } => true,
        FunctionNode function => IsOwn(function) || Array.Exists(function.Arguments, HasOwn),
        CallNode => true,
        UnaryNode unary => HasOwn(unary.Operand),
        PostfixNode postfix => HasOwn(postfix.Operand),
        ParenNode paren => HasOwn(paren.Inner),
        BinaryNode binary => HasOwn(binary.Left) || HasOwn(binary.Right),
        _ => false,
    };

    /// <summary>Whether a function is one of macro sheets, or a macro: the calculation of the workbook knows neither.</summary>
    /// <remarks>FILTER and SORT are commands there, not today's functions (measured).</remarks>
    static bool IsOwn(FunctionNode function) => Functions.Find(function.Name) == null || TypedRules.IsOlder(function.Name);

    /// <summary>A value as a part of a formula.</summary>
    Node NodeOf(VbaValue value)
    {
        if (value.AsObject is RangeObject cells)
        {
            if (cells.Sheet.Workbook == Now.Sheet.Workbook)
            {
                Node? all = null;
                foreach (var area in cells.Areas)
                {
                    var one = new RefNode
                    {
                        Sheet = new SheetPrefix(Culture.EnUS.SheetName(cells.Sheet.Name), null, cells.Sheet.Name, null), Kind = area.IsSingleCell ? RefKind.Cell : RefKind.Area, Row1 = area.Row, Column1 = area.Column,
                        Row2 = area.LastRow, Column2 = area.LastColumn, RowAbsolute1 = true, RowAbsolute2 = true, ColumnAbsolute1 = true, ColumnAbsolute2 = true,
                    };
                    all = all == null ? one : new BinaryNode(BinaryOp.Union, all, one, "");
                }
                return all is BinaryNode ? new ParenNode(all, "") : all!;
            }
            value = cells.Area.IsSingleCell ? cells.GetDefault() : cells.Call("Value");
        }
        if (value.AsArray is { Rank: 1 or 2 } array)
        {
            var wide = array.Rank == 1;
            var (rows, columns) = wide ? (1, array.Length) : (array.Upper(0) - array.Lower(0) + 1, array.Upper(1) - array.Lower(1) + 1);
            var items = new CellValue[rows * columns];
            for (var i = 0; i < items.Length; i++)
                items[i] = CellValues.From(wide ? array.ElementAt(i) : array[array.Lower(0) + i / columns, array.Lower(1) + i % columns]);
            return new ArrayNode(rows, columns, items, new string[items.Length]);
        }
        if (value.IsMissing)
            return new MissingNode();
        var cell = CellValues.From(value);
        return cell.Kind switch
        {
            ValueKind.Number => new NumberNode(cell.Number, cell.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture)),
            ValueKind.Text => new TextNode(cell.Text),
            ValueKind.Logical => new LogicalNode(cell.Logical, cell.Logical ? "TRUE" : "FALSE"),
            ValueKind.Error => new ErrorNode(cell.Error, "#N/A"),
            _ => new TextNode(""),
        };
    }

    VbaValue Calculated(Node root)
    {
        var (sheet, row, column) = (Now.Sheet, Now.At, Now.Column);
        if (excel.Refer(new ParsedFormula(root, ""), new CellRef(row, column), sheet) is not { } value)
            return VbaValue.Error(2029);
        if (value.IsReference)
            return ExcelApplication.CellsOf(value.Reference) is { } cells ? cells : VbaValue.Error(2023);
        if (!value.IsArray)
            return CellValues.Of(value.ToCell());
        var array = value.Array;
        var values = new CellValue[array.Rows, array.Columns];
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
                values[r, c] = array[r, c].ToCell();
        }
        return CellValues.Of(values);
    }

    /// <summary>Leaves a value in a cell of a macro sheet, whose formula stays.</summary>
    static void Store(Worksheet sheet, int row, int column, VbaValue value) => sheet.Workbook.Calculator.Leave(sheet, row, column, CellValues.From(value.AsArray is { Length: > 0 } many ? many.ElementAt(0) : Plain(value)));

    // ---- Names and macros

    static readonly System.Buffers.SearchValues<char> notInNames = System.Buffers.SearchValues.Create(" !\"'()+-*/&,;:=<>[]{}#%^@");

    void SetName(Worksheet sheet, string name, VbaValue value)
    {
        // What reads as cells by numbers is no name (measured with r).
        if (name.Length is 0 or > 255 || char.IsAsciiDigit(name[0]) || name.AsSpan().ContainsAny(notInNames) || name is "r" or "R" or "c" or "C" || CellRef.TryParse(name, out _))
            throw ExcelErrors.Failed($"{name} is no name.");
        names[(sheet, name)] = value.IsMissing ? VbaValue.Error(2042) : value;
    }

    void ForgetName(Worksheet sheet, string name)
    {
        names.Remove((sheet, name));
        sheet.Workbook.Names.Remove(name, sheet);
        forgotten.Add((sheet, name));
    }

    readonly List<(Worksheet Sheet, string Name)> forgotten = [];

    /// <summary>Gives the sheets the names their macros have set, as Excel leaves them (measured: a name of the sheet, =13).</summary>
    public void Finish()
    {
        foreach (var ((sheet, name), value) in names)
        {
            if (sheet.Workbook.Sheets.Contains(sheet) && TextOf(value) is { } text)
                sheet.Workbook.Names.Put(name, text, sheet);
        }
        names.Clear();
    }

    /// <summary>A value as the formula of a name; null for one no name can have.</summary>
    static string? TextOf(VbaValue value)
    {
        if (value.AsObject is RangeObject cells)
            return cells.Sheet.Workbook.Application == null ? null : string.Join(',', cells.Areas.Select(a => $"{Culture.EnUS.SheetName(cells.Sheet.Name)}!{cells.Sheet.Address(a)}"));
        if (value.AsArray != null)
            return null;
        var cell = CellValues.From(value);
        return cell.Kind switch
        {
            ValueKind.Number => cell.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            ValueKind.Text => "\"" + cell.Text.Replace("\"", "\"\"") + "\"",
            ValueKind.Logical => cell.Logical ? "TRUE" : "FALSE",
            ValueKind.Error => "#N/A",
            _ => "\"\"",
        };
    }

    /// <summary>Calls the macro that begins at some cells with what a formula gives it.</summary>
    async ValueTask<VbaValue> CalledAsync(RangeObject start, Node[] arguments)
    {
        if (start.Sheet.Kind != SheetKind.Macro)
            throw ExcelErrors.Failed("There is no macro.");
        var given = new VbaValue[Given(arguments)];
        for (var i = 0; i < given.Length; i++)
            given[i] = await ValueAsync(arguments[i]);
        return await CallAsync(start.Sheet, start.Area.First, given);
    }

    /// <summary>A value as RESULT or ARGUMENT wants it: 1 a number, 2 a text, 4 a truth value, 8 cells, 16 an error, 64 an array, or several of them.</summary>
    static VbaValue Typed(VbaValue value, int type)
    {
        if (value.IsMissing)
            return VbaValue.Error(2042);
        if (value.AsObject is RangeObject && (type & 8) != 0)
            return value;
        if (value.AsObject is RangeObject cells)
            value = cells.Area.IsSingleCell || (type & 64) == 0 ? Plain(value) : cells.Call("Value");
        if (value.AsArray != null)
            return (type & 64) != 0 ? value : VbaValue.Error(2015);
        var cell = CellValues.From(value);
        var fits = cell.Kind switch { ValueKind.Number => 1, ValueKind.Text => 2, ValueKind.Logical => 4, ValueKind.Error => 16, _ => 0 };
        if ((type & fits) != 0)
            return value;
        // An error comes through whatever is wanted (measured).
        if (fits == 16)
            return value;
        if ((type & 1) != 0)
            return fits is 0 or 4 ? VbaValue.Double(cell.Kind == ValueKind.Logical && cell.Logical ? 1 : 0) : double.TryParse(cell.Text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number) ? VbaValue.Double(number) : VbaValue.Error(2015);
        if ((type & 2) != 0)
            return fits == 0 ? "" : cell.Kind == ValueKind.Logical ? cell.Logical ? "TRUE" : "FALSE" : value.ToText();
        return (type & 4) != 0 ? fits == 1 ? cell.Number != 0 : fits == 0 ? false : VbaValue.Error(2015) : VbaValue.Error(2015);
    }
}
