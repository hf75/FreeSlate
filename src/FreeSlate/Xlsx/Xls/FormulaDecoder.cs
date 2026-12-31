using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

/// <summary>Where a formula of a BIFF file stands: that says how its references are stored and which cell they count from.</summary>
enum FormulaPlace : byte
{
    /// <summary>A cell's own formula: references by their coordinates.</summary>
    Cell,

    /// <summary>A shared formula: relative references as distances from the cell that uses it (PtgRefN, PtgAreaN).</summary>
    Shared,

    /// <summary>A defined name: references of other sheets as distances from the cell the name is used in, which a package writes from A1.</summary>
    Name,

    /// <summary>A rule of a conditional format or a validation: distances from the range's first cell.</summary>
    Range,
}

/// <summary>
/// Reads the tokens of a BIFF8 formula ([MS-XLS] 2.5.198, a formula in reverse Polish notation) into the parts of a
/// formula and writes them as the text a package holds: references in A1 notation with the sheets they name, the
/// names of functions as files write them (newer ones with their prefix), names, constants, arrays of constants and
/// the blanks and line breaks written between parts. The tokens of the versions before it are the same with other
/// operands: what is read of them differs, not what is made of it (see FormulaDecoder.Older.cs).
/// </summary>
sealed partial class FormulaDecoder(XlsBook book, Func<int, int> externalNumber)
{
    readonly XlsBook book = book;

    /// <summary>The number of an external workbook among the package's external links (from one), by its SUPBOOK record's place.</summary>
    readonly Func<int, int> externalNumber = externalNumber;

    /// <summary>How deep the parts may nest: what is read is written by code that calls itself (as the formula parser allows).</summary>
    const int Deepest = 256;

    /// <summary>The rows and columns of a sheet of the file's version, and of a sheet of today.</summary>
    readonly int rows = book.Version < 0x0600 ? 16384 : 65536;
    const int Columns = 256, LargerRows = 1048576, LargerColumns = 16384;

    /// <summary>Whether the formula read last calls a function that only macro sheets have (GET.WORKSPACE).</summary>
    public bool CallsMacro { get; private set; }

    /// <summary>
    /// The formula as text for the cell it is evaluated in (row and column from zero; A1 for a name); null where its
    /// tokens are none the reader knows, or are damaged.
    /// </summary>
    /// <param name="local">
    /// Whether references of the formula's own sheet go without its name: Excel reads those of a conditional format
    /// so (measured).
    /// </param>
    public string? Text(XlsFormula formula, FormulaPlace place, int sheet, int row, int column, bool local = false)
    {
        try
        {
            var root = Parse(formula, place, sheet, row, column, local);
            return root == null ? null : FormulaWriter.Write(new ParsedFormula(root, ""), row, column);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>The same for a formula behind whose constants other things stand: how many of the bytes behind its tokens are its own.</summary>
    /// <exception cref="FormatException">The tokens are damaged or of a kind the reader does not take, so that what follows them cannot be found.</exception>
    public string? Text(XlsFormula formula, FormulaPlace place, int sheet, int row, int column, out int extra)
    {
        var state = new State(this, formula, place, sheet, row, column);
        var root = state.Run();
        extra = state.ExtraRead;
        return root == null ? null : FormulaWriter.Write(new ParsedFormula(root, ""), row, column);
    }

    /// <summary>The formula of a calculated field or item of a pivot table, which names what stands in a list of its own (PtgSxName, [MS-XLS] 2.5.198.91).</summary>
    /// <param name="formula">The formula.</param>
    /// <param name="names">What the formula says for a place in the list.</param>
    public string? Text(XlsFormula formula, Func<uint, string> names)
    {
        try
        {
            return new State(this, formula, FormulaPlace.Cell, 0, 0, 0) { Names = names }.Run() is { } root ? FormulaWriter.Write(new ParsedFormula(root, ""), 0, 0) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>The parts of a formula; null for one that is nothing but a reference to the formula of another cell (PtgExp, PtgTbl).</summary>
    /// <exception cref="FormatException">The tokens are damaged or of a kind the reader does not take.</exception>
    public Node? Parse(XlsFormula formula, FormulaPlace place, int sheet, int row, int column, bool local = false)
    {
        var state = new State(this, formula, place, sheet, row, column) { Local = local };
        CallsMacro = false;
        return state.Run();
    }

    static FormatException Damaged(string what) => new($"A formula of the file cannot be read: {what}.");

    /// <summary>The reading of one formula: its tokens, the place in them, the parts read so far.</summary>
    sealed partial class State(FormulaDecoder owner, XlsFormula formula, FormulaPlace place, int sheet, int row, int column)
    {
        /// <summary>Whether references of the formula's own sheet go without its name.</summary>
        public bool Local;

        /// <summary>What the formula of a pivot table names, by its place in the table's list.</summary>
        public Func<uint, string>? Names;

        readonly byte[] tokens = formula.Tokens;
        readonly byte[] extra = formula.Extra;

        /// <summary>The version of the file's records; whether it is older than BIFF8.</summary>
        readonly int version = owner.book.Version;
        bool Older => version < 0x0600;

        readonly Stack<(Node Node, int Depth)> stack = new();
        int at;
        int extraAt;

        /// <summary>How many of the bytes behind the tokens were read.</summary>
        public int ExtraRead => extraAt;

        /// <summary>Blanks or line breaks a PtgAttrSpace gave for what follows.</summary>
        /// <summary>The blanks and line breaks of the PtgAttrSpace tokens not yet given to a part: their type and text.</summary>
        readonly List<(int Type, string Text)> spaces = [];

        public Node? Run()
        {
            if (tokens.Length == 0)
                throw Damaged("it is empty");
            if (tokens[0] is 0x01 or 0x02)
                return null;
            BeginSheet();
            while (at < tokens.Length)
                Token();
            if (stack.Count != 1)
                throw Damaged($"{stack.Count} values are left");
            var (node, _) = stack.Pop();
            return node;
        }

        byte U8()
        {
            if (at >= tokens.Length)
                throw Damaged("a token is cut short");
            return tokens[at++];
        }

        ushort U16()
        {
            if (at + 2 > tokens.Length)
                throw Damaged("a token is cut short");
            var value = BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(at));
            at += 2;
            return value;
        }

        uint U32()
        {
            if (at + 4 > tokens.Length)
                throw Damaged("a token is cut short");
            var value = BinaryPrimitives.ReadUInt32LittleEndian(tokens.AsSpan(at));
            at += 4;
            return value;
        }

        void Skip(int count)
        {
            if (at + count > tokens.Length)
                throw Damaged("a token is cut short");
            at += count;
        }

        void Push(Node node, int depth)
        {
            if (depth > Deepest)
                throw Damaged("its parts nest too deeply");
            node.Space = TakeSpace() + node.Space;
            stack.Push((node, depth));
        }

        (Node Node, int Depth) Pop()
        {
            if (stack.Count == 0)
                throw Damaged("an operator lacks a value");
            return stack.Pop();
        }

        /// <summary>The calls of functions by name (newer ones, add-ins') whose token is of the reference class.</summary>
        readonly HashSet<Node> referenceCalls = new(ReferenceEqualityComparer.Instance);

        void Classed(int ptg)
        {
            if ((ptg & 0x60) == 0x20 && stack.Count > 0)
                referenceCalls.Add(stack.Peek().Node);
        }

        /// <summary>The blanks before what comes next (types 0 to 3 and 6): before an expression or its opening parenthesis.</summary>
        string TakeSpace() => Take(false);

        /// <summary>The blanks before a closing parenthesis (types 4, 5): of a parenthesis or a function's call.</summary>
        string TakeClose() => Take(true);

        string Take(bool close)
        {
            if (spaces.Count == 0)
                return "";
            var taken = new StringBuilder();
            for (var i = 0; i < spaces.Count;)
            {
                if ((spaces[i].Type is 4 or 5) == close)
                {
                    taken.Append(spaces[i].Text);
                    spaces.RemoveAt(i);
                }
                else
                    i++;
            }
            return taken.ToString();
        }

        void Token()
        {
            var ptg = U8();
            switch (ptg)
            {
                case 0x01 or 0x02:
                    throw Damaged("a reference to another cell's formula stands inside a formula");
                case >= 0x03 and <= 0x11:
                    Binary(ptg);
                    return;
                case 0x12 or 0x13:
                    {
                        var (operand, depth) = Pop();
                        Push(new UnaryNode(ptg == 0x12 ? '+' : '-', operand), depth + 1);
                        return;
                    }
                case 0x14:
                    {
                        var (operand, depth) = Pop();
                        var opSpace = TakeSpace();
                        stack.Push((new PostfixNode(operand, '%', opSpace), depth + 1));
                        return;
                    }
                case 0x15:
                    {
                        var (inner, depth) = Pop();
                        // Blanks before the opening parenthesis (types 2, 3) and before the closing one (4, 5).
                        var close = TakeClose();
                        var open = TakeSpace();
                        var paren = new ParenNode(inner, close) { Space = open };
                        if (depth + 1 > Deepest)
                            throw Damaged("its parts nest too deeply");
                        stack.Push((paren, depth + 1));
                        return;
                    }
                case 0x16:
                    Push(new MissingNode(), 1);
                    return;
                case 0x17:
                    Push(new TextNode(ShortString()), 1);
                    return;
                case 0x18:
                    if (Names == null || U8() != 0x1D)
                        throw Damaged("it holds a label of the natural language formulas");
                    Push(new NameNode(null, Names(U32())), 1);
                    return;
                case 0x19:
                    Attribute();
                    return;
                case 0x1A or 0x1B when version < 0x0500:
                    OuterSheet(ptg);
                    return;
                case 0x1C:
                    {
                        var code = U8();
                        var error = (CellError)code;
                        Push(new ErrorNode(error, error.Text()), 1);
                        return;
                    }
                case 0x1D:
                    {
                        var value = U8() != 0;
                        Push(new LogicalNode(value, value ? "TRUE" : "FALSE"), 1);
                        return;
                    }
                case 0x1E:
                    {
                        var value = U16();
                        Push(new NumberNode(value, value.ToString(CultureInfo.InvariantCulture)), 1);
                        return;
                    }
                case 0x1F:
                    {
                        if (at + 8 > tokens.Length)
                            throw Damaged("a number is cut short");
                        var value = BinaryPrimitives.ReadDoubleLittleEndian(tokens.AsSpan(at));
                        at += 8;
                        if (!double.IsFinite(value))
                            throw Damaged("a number is no number");
                        Push(new NumberNode(value, Culture.EnUS.General(value, 21)), 1);
                        return;
                    }
            }
            // The operands and functions: a class (reference, value, array) in bits 5 and 6, the kind below.
            switch (ptg & 0x9F | 0x20)
            {
                case 0x20:
                    Skip(version < 0x0300 ? 6 : 7);
                    Push(Array(), 1);
                    return;
                case 0x21:
                    {
                        var number = version < 0x0400 ? U8() : U16();
                        var function = FunctionTable.Of(number) ?? throw Damaged($"it calls function {number}, which is none");
                        Numbered(function.Name, function.Least == function.Most ? function.Most : function.Least);
                        return;
                    }
                case 0x22:
                    {
                        var count = U8() & 0x7F;
                        var tab = version < 0x0400 ? U8() : U16();
                        if ((tab & 0x8000) != 0)
                            throw Damaged("it calls a command of the macro language");
                        if (tab == 0xFF)
                        {
                            UserFunction(count);
                            Classed(ptg);
                        }
                        else
                        {
                            var function = FunctionTable.Of(tab) ?? throw Damaged($"it calls function {tab}, which is none");
                            Numbered(function.Name, count);
                        }
                        return;
                    }
                case 0x23 when Older:
                    Push(OlderName(), 1);
                    return;
                case 0x23:
                    {
                        var index = U32();
                        Push(LocalName((int)index), 1);
                        return;
                    }
                case 0x24:
                    {
                        var (r, c) = CellOperand();
                        // In a rule for a range what moves with the cell is told by its distance, also where the token is
                        // the one for addresses (measured with a file another program wrote).
                        Push(Reference(r, c, offsets: place == FormulaPlace.Range, outer), 1);
                        return;
                    }
                case 0x25:
                    {
                        var (r1, r2, c1, c2) = AreaOperand();
                        Push(Area(r1, r2, c1, c2, offsets: place == FormulaPlace.Range, outer), 1);
                        return;
                    }
                case 0x26:
                    // The area a calculation went through, then the expression that gives it: the expression stands for itself.
                    Skip(version < 0x0300 ? 3 : 4);
                    SizeOperand();
                    MemoryExtra();
                    return;
                case 0x27 or 0x28:
                    Skip(version < 0x0300 ? 3 : 4);
                    SizeOperand();
                    return;
                case 0x29:
                    SizeOperand();
                    return;
                case 0x2E or 0x2F when Older:
                    // Parts of a name's formula that stand for areas gone through: passed over as those before.
                    SizeOperand();
                    return;
                case 0x2A:
                    CellOperand();
                    Push(Lost(0, outer), 1);
                    return;
                case 0x2B:
                    AreaOperand();
                    Push(Lost(0, outer), 1);
                    return;
                case 0x2C or 0x2D when place == FormulaPlace.Name && version >= 0x0500:
                    // Excel takes no name that counts from the cell without a sheet: it is #N/A (measured). In a file of
                    // Excel 4 and older, which is one sheet, it is that one's (two names of such files, a print area among them).
                    throw Damaged("a name refers to cells of no sheet");
                case 0x2C:
                    {
                        var (r, c) = CellOperand();
                        Push(Reference(r, c, offsets: true, outer), 1);
                        return;
                    }
                case 0x2D:
                    {
                        var (r1, r2, c1, c2) = AreaOperand();
                        Push(Area(r1, r2, c1, c2, offsets: true, outer), 1);
                        return;
                    }
                case 0x39 or 0x3A or 0x3B or 0x3C or 0x3D when Older:
                    OtherSheet(ptg & 0x9F | 0x20);
                    return;
                case 0x39:
                    {
                        var ixti = U16();
                        var index = U32();
                        Push(ExternalName(ixti, (int)index), 1);
                        return;
                    }
                case 0x3A:
                    {
                        var ixti = U16();
                        var (r, c) = CellOperand();
                        var prefix = Sheets(ixti);
                        Push(prefix == null ? Lost(ixti) : Reference(r, c, place == FormulaPlace.Name, Own(ixti) ? null : prefix), 1);
                        return;
                    }
                case 0x3B:
                    {
                        var ixti = U16();
                        var (r1, r2, c1, c2) = AreaOperand();
                        var prefix = Sheets(ixti);
                        Push(prefix == null ? Lost(ixti) : Area(r1, r2, c1, c2, place == FormulaPlace.Name, Own(ixti) ? null : prefix), 1);
                        return;
                    }
                case 0x3C:
                    {
                        var ixti = U16();
                        Skip(4);
                        Push(Lost(ixti, Own(ixti) ? null : Sheets(ixti)), 1);
                        return;
                    }
                case 0x3D:
                    {
                        var ixti = U16();
                        Skip(8);
                        Push(Lost(ixti, Own(ixti) ? null : Sheets(ixti)), 1);
                        return;
                    }
            }
            throw Damaged($"token 0x{ptg:X2} is none the format has");
        }

        void Binary(byte ptg)
        {
            var (right, rightDepth) = Pop();
            var (left, leftDepth) = Pop();
            var op = ptg switch
            {
                0x03 => BinaryOp.Add,
                0x04 => BinaryOp.Subtract,
                0x05 => BinaryOp.Multiply,
                0x06 => BinaryOp.Divide,
                0x07 => BinaryOp.Power,
                0x08 => BinaryOp.Concat,
                0x09 => BinaryOp.Less,
                0x0A => BinaryOp.LessEqual,
                0x0B => BinaryOp.Equal,
                0x0C => BinaryOp.GreaterEqual,
                0x0D => BinaryOp.Greater,
                0x0E => BinaryOp.NotEqual,
                0x0F => BinaryOp.Intersect,
                0x10 => BinaryOp.Union,
                _ => BinaryOp.Range,
            };
            // The blanks before the operator; for the intersection the blank is the operator.
            var opSpace = TakeSpace();
            if (op == BinaryOp.Intersect)
                opSpace = opSpace.Length > 0 ? opSpace : " ";
            // The writer walks down the left side of a chain of operators without calling itself.
            var depth = Math.Max(left is BinaryNode ? leftDepth : leftDepth + 1, rightDepth + 1);
            if (depth > Deepest)
                throw Damaged("its parts nest too deeply");
            stack.Push((new BinaryNode(op, left, right, opSpace), depth));
        }

        /// <summary>A function by its number: one of a worksheet, or one of the macro language.</summary>
        void Numbered(string name, int count)
        {
            if (name != "RTD" && Calc.Functions.Find(name) == null)
                owner.CallsMacro = true;
            Function(name, count);
        }

        void Function(string name, int count)
        {
            if (count > stack.Count)
                throw Damaged($"{name} lacks arguments");
            var arguments = new Node[count];
            var depth = 0;
            for (var i = count - 1; i >= 0; i--)
            {
                var (argument, argumentDepth) = Pop();
                arguments[i] = argument;
                depth = Math.Max(depth, argumentDepth);
            }
            Push(new FunctionNode(TypedFormula.Stored(name), arguments, TakeClose()), depth + 1);
        }

        /// <summary>A function called by its name (number 255): the name first, an add-in's, a macro's or one newer than the format.</summary>
        void UserFunction(int count)
        {
            if (count < 1 || count > stack.Count)
                throw Damaged("a function called by name lacks its name");
            var arguments = new Node[count - 1];
            var depth = 0;
            for (var i = count - 2; i >= 0; i--)
            {
                var (argument, argumentDepth) = Pop();
                arguments[i] = argument;
                depth = Math.Max(depth, argumentDepth);
            }
            var (target, _) = Pop();
            string name;
            switch (target)
            {
                case NameNode { Sheet: null } named:
                    name = named.Name;
                    // One the format has a number for is another's when it is called by its name.
                    if (FunctionTable.Number(name) >= 0)
                    {
                        name = Openable.Mark + name;
                        break;
                    }
                    // A newer function: the file names it with the prefix (_xlfn.IFERROR); a package writes it as its own.
                    var plain = Calc.Functions.Plain(name);
                    if (!ReferenceEquals(plain, name) && Calc.Functions.Find(plain) is { } known)
                        name = TypedFormula.Stored(known.Name);
                    else if (Calc.Functions.Find(name) is { } addIn && !addIn.Is(Calc.FunctionFlags.Foreign))
                        name = TypedFormula.Stored(addIn.Name);
                    // An add-in's function as a German Excel names it (KALENDERWOCHE): Excel takes it as its own (measured).
                    else if (Culture.DeDE.EnglishFunction(name) is var english && !english.Equals(name, StringComparison.OrdinalIgnoreCase)
                             && Calc.Functions.Find(english) is { } translated && !translated.Is(Calc.FunctionFlags.Foreign))
                        name = TypedFormula.Stored(translated.Name);
                    break;
                case NameNode named:
                    name = named.Sheet.Text + "!" + Openable.Called(named.Name);
                    break;
                case ErrorNode error:
                    name = error.Text;
                    break;
                default:
                    throw Damaged("a function is called by something other than a name");
            }
            // Blanks before the name's token stand before the first argument, as Excel reads them (measured).
            var close = TakeClose();
            var lead = TakeSpace();
            if (target.Space.Length > 0)
            {
                if (arguments.Length > 0)
                    arguments[0].Space = target.Space + arguments[0].Space;
                else
                    close = target.Space + close;
            }
            // The implicit intersection (_xlfn.SINGLE, the @ of newer Excel) that Excel puts around a call of a newer
            // function (of the reference class) when it saves a formula as .xls: read again, Excel leaves it out; around
            // anything else it stays (measured).
            if (name == "_xlfn.SINGLE" && arguments.Length == 1 && referenceCalls.Contains(arguments[0]))
            {
                var inner = arguments[0];
                inner.Space = lead + inner.Space;
                stack.Push((inner, depth));
                return;
            }
            var call = new FunctionNode(name, arguments, close) { Space = lead };
            if (depth + 1 > Deepest)
                throw Damaged("its parts nest too deeply");
            stack.Push((call, depth + 1));
        }

        void Attribute()
        {
            var kind = U8();
            switch (kind)
            {
                case 0x01 or 0x02 or 0x08 or 0x20 or 0x21:
                    SizeOperand();
                    return;
                case 0x04:
                    {
                        // The jumps of CHOOSE: how many, then each and one more, of the size the count has.
                        var count = SizeOperand();
                        Skip((count + 1) * (version < 0x0300 ? 1 : 2));
                        return;
                    }
                case 0x10:
                    SizeOperand();
                    Function("SUM", 1);
                    return;
                case 0x40 or 0x41:
                    {
                        var type = U8();
                        var count = U8();
                        var character = type is 1 or 3 or 5 ? '\n' : ' ';
                        if (spaces.Count < 256)
                            spaces.Add((type, new string(character, count)));
                        return;
                    }
                case 0x00:
                    // No attribute at all: some writers leave such a token.
                    SizeOperand();
                    return;
            }
            throw Damaged($"attribute 0x{kind:X2} is none the format has");
        }

        string ShortString()
        {
            var count = U8();
            if (Older)
            {
                var start = at;
                Skip(count);
                return Characters(tokens, start, count);
            }
            var flags = U8();
            var wide = (flags & 1) != 0;
            var length = wide ? count * 2 : count;
            if (at + length > tokens.Length)
                throw Damaged("a text is cut short");
            var text = wide ? Encoding.Unicode.GetString(tokens, at, length) : Encoding.Latin1.GetString(tokens, at, length);
            at += length;
            return text;
        }

        // ------------------------------------------------------------------------------------------------------------
        // References

        /// <summary>A reference to a cell: its coordinates, or where the formula keeps distances, the distances from its cell.</summary>
        Node Reference(int r, int c, bool offsets, SheetPrefix? prefix)
        {
            var (row1, rowAbsolute) = Coordinate(r, (c & 0x8000) == 0, offsets, row, owner.rows, LargerRows);
            var (column1, columnAbsolute) = Coordinate(c & 0x3FFF, (c & 0x4000) == 0, offsets, column, Columns, LargerColumns);
            return new RefNode
            {
                Sheet = prefix,
                Kind = RefKind.Cell,
                Row1 = row1,
                Column1 = column1,
                Row2 = row1,
                Column2 = column1,
                RowAbsolute1 = rowAbsolute,
                ColumnAbsolute1 = columnAbsolute,
                RowAbsolute2 = rowAbsolute,
                ColumnAbsolute2 = columnAbsolute,
            };
        }

        /// <summary>
        /// A reference to an area; one down all rows of the format is whole columns, one across all its columns whole
        /// rows, one of all cells all rows of today's sheets: $A$1:$IV$65536 becomes $1:$1048576 (measured).
        /// </summary>
        Node Area(int r1, int r2, int c1, int c2, bool offsets, SheetPrefix? prefix)
        {
            var (row1, rowAbsolute1) = Coordinate(r1, (c1 & 0x8000) == 0, offsets, row, owner.rows, LargerRows);
            var (row2, rowAbsolute2) = Coordinate(r2, (c2 & 0x8000) == 0, offsets, row, owner.rows, LargerRows);
            var (column1, columnAbsolute1) = Coordinate(c1 & 0x3FFF, (c1 & 0x4000) == 0, offsets, column, Columns, LargerColumns);
            var (column2, columnAbsolute2) = Coordinate(c2 & 0x3FFF, (c2 & 0x4000) == 0, offsets, column, Columns, LargerColumns);
            var node = new RefNode
            {
                Sheet = prefix,
                Kind = RefKind.Area,
                Row1 = row1,
                Column1 = column1,
                Row2 = row2,
                Column2 = column2,
                RowAbsolute1 = rowAbsolute1,
                ColumnAbsolute1 = columnAbsolute1,
                RowAbsolute2 = rowAbsolute2,
                ColumnAbsolute2 = columnAbsolute2,
            };
            var (top, bottom) = (Absolute(row1, rowAbsolute1, row), Absolute(row2, rowAbsolute2, row));
            var (left, right) = (Absolute(column1, columnAbsolute1, column), Absolute(column2, columnAbsolute2, column));
            var (columns, rows) = (Math.Min(top, bottom) == 0 && Math.Max(top, bottom) == owner.rows - 1, Math.Min(left, right) == 0 && Math.Max(left, right) == Columns - 1);
            if (columns && rows)
            {
                node.Kind = RefKind.Rows;
                if (top < bottom)
                    node.Row2 += LargerRows - owner.rows;
                else
                    node.Row1 += LargerRows - owner.rows;
            }
            else if (columns)
                node.Kind = RefKind.Columns;
            else if (rows)
                node.Kind = RefKind.Rows;
            return node;
        }

        static int Absolute(int value, bool absolute, int origin) => absolute ? value : origin + value;

        /// <summary>
        /// A coordinate as the reference keeps it: itself where it is absolute, else the distance from the formula's
        /// cell to the coordinate. A distance read from the file goes up or left where it is more than half of the
        /// format's rows or columns; what then lies beyond the sheet's edge counts on from the other edge of today's
        /// sheets (measured: one row above row 1 is row 1,048,576).
        /// </summary>
        static (int Value, bool Absolute) Coordinate(int stored, bool absolute, bool offsets, int origin, int size, int larger)
        {
            if (absolute)
                return (Math.Min(stored, size - 1), true);
            if (!offsets)
                return (Math.Min(stored, size - 1) - origin, false);
            stored %= size;
            if (stored < size / 2)
                return ((origin + stored) % size - origin, false);
            var target = origin + stored - size;
            return ((target < 0 ? target + larger : target) - origin, false);
        }

        /// <summary>Whether an entry of the EXTERNSHEET list names the formula's own sheet alone where those go without their name.</summary>
        bool Own(int ixti)
        {
            if (!Local || (uint)ixti >= (uint)owner.book.ExternSheets.Count)
                return false;
            var (supBookIndex, first, last) = owner.book.ExternSheets[ixti];
            return (uint)supBookIndex < (uint)owner.book.SupBooks.Count && owner.book.SupBooks[supBookIndex].Kind == 1 && first == sheet && last == sheet;
        }

        /// <summary>The sheets an entry of the EXTERNSHEET list names; null where the sheets are gone (a reference that reads #REF!).</summary>
        SheetPrefix? Sheets(int ixti)
        {
            if ((uint)ixti >= (uint)owner.book.ExternSheets.Count)
                throw Damaged($"it names sheet list entry {ixti}, which is none");
            var (supBookIndex, first, last) = owner.book.ExternSheets[ixti];
            if ((uint)supBookIndex >= (uint)owner.book.SupBooks.Count)
                throw Damaged($"sheet list entry {ixti} names a workbook that is none");
            var supBook = owner.book.SupBooks[supBookIndex];
            if (supBook.Kind == 1)
            {
                var sheets = owner.book.Sheets;
                if (first < 0 || last < 0 || first >= sheets.Count || last >= sheets.Count)
                    return null;
                return Prefix(null, sheets[first].Name, first == last ? null : sheets[last].Name);
            }
            if (supBook.Kind == 0)
            {
                var number = owner.externalNumber(supBookIndex).ToString(CultureInfo.InvariantCulture);
                if (first < 0 || first >= supBook.Sheets.Count)
                    return first == -2 ? new SheetPrefix("[" + number + "]", number, null, null) : null;
                var lastName = last >= 0 && last < supBook.Sheets.Count && last != first ? supBook.Sheets[last] : null;
                return Prefix(number, supBook.Sheets[first], lastName);
            }
            return supBook.Kind == 3 ? new SheetPrefix("", null, null, null) : null;
        }

        static SheetPrefix Prefix(string? book, string first, string? last)
        {
            var bracket = book == null ? "" : "[" + book + "]";
            var text = last == null ? bracket + first : bracket + first + ":" + last;
            // One name of the two in quotes quotes both: 'Sheet 1:Sheet3'.
            var quoted = Culture.EnUS.SheetName(bracket + first) != bracket + first
                         || last != null && Culture.EnUS.SheetName(last) != last;
            if (quoted)
                text = "'" + text.Replace("'", "''") + "'";
            return new SheetPrefix(text, book, first, last ?? first);
        }

        /// <summary>A reference to sheets that are gone or a cell that is: #REF! with the sheet where one is left.</summary>
        static Node Lost(int ixti, SheetPrefix? prefix = null) =>
            prefix == null ? new ErrorNode(CellError.Reference, "#REF!") : new ErrorNode(CellError.Reference, prefix.Text + "!#REF!");

        // ------------------------------------------------------------------------------------------------------------
        // Names

        /// <summary>A defined name of the workbook by its number from one: the workbook's, or one of the formula's sheet.</summary>
        Node LocalName(int index)
        {
            var names = owner.book.Names;
            index += formula.FirstName;
            if (index < 1 || index > names.Count)
                throw Damaged($"it names name {index}, which is none");
            var name = names[index - 1];
            if (name.Sheet != 0 && name.Sheet - 1 != sheet && name.Sheet - 1 < owner.book.Sheets.Count)
                return new NameNode(Prefix(null, owner.book.Sheets[name.Sheet - 1].Name, null), FormulaParser.Filed(name.Name));
            return new NameNode(null, FormulaParser.Filed(name.Name));
        }

        /// <summary>A name of another workbook, of an add-in or of this workbook by the EXTERNSHEET entry that says whose.</summary>
        Node ExternalName(int ixti, int index)
        {
            if ((uint)ixti >= (uint)owner.book.ExternSheets.Count)
                throw Damaged($"it names sheet list entry {ixti}, which is none");
            var (supBookIndex, first, _) = owner.book.ExternSheets[ixti];
            if ((uint)supBookIndex >= (uint)owner.book.SupBooks.Count)
                throw Damaged($"sheet list entry {ixti} names a workbook that is none");
            var supBook = owner.book.SupBooks[supBookIndex];
            if (supBook.Kind is 1 or 3)
            {
                var names = owner.book.Names;
                if (index < 1 || index > names.Count)
                    throw Damaged($"it names name {index}, which is none");
                var name = names[index - 1];
                if (name.Sheet != 0 && name.Sheet - 1 < owner.book.Sheets.Count)
                    return new NameNode(Prefix(null, owner.book.Sheets[name.Sheet - 1].Name, null), FormulaParser.Filed(name.Name));
                // A name of the workbook called through the workbook itself: [0]! as Excel writes it (measured).
                return new NameNode(new SheetPrefix("[0]", "0", null, null), FormulaParser.Filed(name.Name));
            }
            if (index < 1 || index > supBook.Names.Count)
                throw Damaged($"it names external name {index}, which is none");
            var external = supBook.Names[index - 1];
            if (supBook.Kind == 2)
                return new NameNode(null, external.Name);
            var number = owner.externalNumber(supBookIndex).ToString(CultureInfo.InvariantCulture);
            if (external.Sheet > 0 && external.Sheet <= supBook.Sheets.Count)
                return new NameNode(Prefix(number, supBook.Sheets[external.Sheet - 1], null), external.Name);
            _ = first;
            // The data of another program may have names that stand between apostrophes: [1]!'!OLE_LINK1'.
            var plain = !supBook.Path.Contains('\u0003') || external.Name.Length > 0 && !char.IsAsciiDigit(external.Name[0]) && external.Name.All(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '?' or '\\');
            return new NameNode(new SheetPrefix("[" + number + "]", number, null, null), external.Name) { Quoted = !plain };
        }

        // ------------------------------------------------------------------------------------------------------------
        // What follows the tokens

        /// <summary>An array of constants: its size, then its values row by row ([MS-XLS] 2.5.198.59).</summary>
        Node Array()
        {
            if (extraAt + 3 > extra.Length)
                throw Damaged("an array has no values");
            var (columns, rows) = (extra[extraAt] + 1, BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(extraAt + 1)) + 1);
            // Before BIFF8 the numbers of columns and rows as they are, 0 for 256 columns.
            if (Older)
                (columns, rows) = (columns == 1 ? 256 : columns - 1, rows - 1);
            if (rows == 0)
                throw Damaged("an array has no rows");
            extraAt += 3;
            var count = (long)rows * columns;
            // Each value takes nine bytes, an empty text four, before BIFF8 two.
            if (count * (Older ? 2 : 4) > extra.Length - extraAt)
                throw Damaged("an array is longer than the formula");
            var items = new CellValue[count];
            var texts = new string[count];
            for (var i = 0; i < count; i++)
            {
                if (extraAt >= extra.Length)
                    throw Damaged("an array is cut short");
                var kind = extra[extraAt++];
                switch (kind)
                {
                    case 0x00:
                        Need(8);
                        extraAt += 8;
                        items[i] = CellValue.Empty;
                        texts[i] = "";
                        break;
                    case 0x01:
                        {
                            Need(8);
                            var value = BinaryPrimitives.ReadDoubleLittleEndian(extra.AsSpan(extraAt));
                            extraAt += 8;
                            items[i] = CellValue.From(value);
                            texts[i] = Culture.EnUS.General(value, 21);
                            break;
                        }
                    case 0x02 when Older:
                        {
                            Need(1);
                            var length = extra[extraAt++];
                            Need(length);
                            var text = Characters(extra, extraAt, length);
                            extraAt += length;
                            items[i] = CellValue.From(text);
                            texts[i] = "\"" + text.Replace("\"", "\"\"") + "\"";
                            break;
                        }
                    case 0x02:
                        {
                            Need(3);
                            var length = BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(extraAt));
                            var wide = (extra[extraAt + 2] & 1) != 0;
                            extraAt += 3;
                            var bytes = wide ? length * 2 : length;
                            Need(bytes);
                            var text = wide ? Encoding.Unicode.GetString(extra, extraAt, bytes) : Encoding.Latin1.GetString(extra, extraAt, bytes);
                            extraAt += bytes;
                            items[i] = CellValue.From(text);
                            texts[i] = "\"" + text.Replace("\"", "\"\"") + "\"";
                            break;
                        }
                    case 0x04:
                        {
                            Need(8);
                            var value = extra[extraAt] != 0;
                            extraAt += 8;
                            items[i] = CellValue.From(value);
                            texts[i] = value ? "TRUE" : "FALSE";
                            break;
                        }
                    case 0x10:
                        {
                            Need(8);
                            var error = (CellError)extra[extraAt];
                            extraAt += 8;
                            items[i] = CellValue.From(error);
                            texts[i] = error.Text();
                            break;
                        }
                    default:
                        throw Damaged($"an array holds a value of kind {kind}");
                }
            }
            return new ArrayNode(rows, columns, items, texts);
        }

        void Need(int count)
        {
            if (extraAt + count > extra.Length)
                throw Damaged("an array is cut short");
        }

        /// <summary>The areas a PtgMemArea went through: passed over.</summary>
        void MemoryExtra()
        {
            if (extraAt + 2 > extra.Length)
                return;
            var count = BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(extraAt));
            extraAt += 2;
            extraAt = (int)Math.Min(extra.Length, extraAt + count * (Older ? 6L : 8L));
        }
    }
}
