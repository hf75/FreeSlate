using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// Writes a formula read into its parts as the tokens the binary formats hold ([MS-XLSB] 2.5.98.88 and [MS-XLS]
/// 2.5.198.25 Rgce, with their RgbExtra): the parts in reverse Polish order, blanks, parentheses and the jumps of IF,
/// CHOOSE and IFERROR between them, and every token of a value with the class Excel gives it. Excel calculates by
/// those classes: a range of the value class is cut to the cell beside the formula, one of the array class stays whole.
/// Measured from the tokens Excel writes for some 8,000 formulas in both formats, and held against the 35,000
/// formulas of the test workbooks. One writer serves all formulas of a file, one after the other.
/// </summary>
sealed partial class TokenWriter(TokenFormat format, TokenTables tables)
{
    /// <summary>The longest formula in bytes of tokens: 16,384 in .xlsb, 1,800 in .xls, beyond which Excel keeps #VALUE! in its place.</summary>
    const int LongestXlsb = 16384, LongestXls = 1800;

    readonly bool xls = format == TokenFormat.Xls;

    byte[] tokens = new byte[512], extra = new byte[256];
    int count, extraCount;

    /// <summary>The formula works on arrays throughout: ranges stay whole where a function takes one value.</summary>
    bool arrays;

    /// <summary>Relative references are kept as distances from the cell the formula is written for.</summary>
    bool distances;

    TokenPlace place;
    int row, column;
    bool volatility;
    int functionDepth;

    /// <summary>How many at signs that stay around the part that is written.</summary>
    int singled;

    /// <summary>Where an intersection was written last, and the length it belongs to: blanks right after it stand before it.</summary>
    int intersected, intersectedLength;

    /// <summary>The tokens of the formula written last.</summary>
    public ReadOnlySpan<byte> Tokens => tokens.AsSpan(0, count);

    /// <summary>What the tokens keep behind the formula: the values of array constants, the areas of joined references.</summary>
    public ReadOnlySpan<byte> Extra => extra.AsSpan(0, extraCount);

    /// <summary>.xls has no tokens for the formula: #VALUE! stands in its place, as Excel writes it, and the cell keeps its value.</summary>
    public bool Replaced { get; private set; }

    /// <summary>.xls has not the rows or columns the formula written last names: #REF! stands in their place.</summary>
    public bool Clipped { get; private set; }

    /// <summary>
    /// Whether several cells can share the formula written last. Cells of other sheets and workbooks, tables, constants
    /// of arrays and joined or intersected areas cannot be shared: Excel refuses a file that does it (measured), and
    /// writes the formula of each cell for itself.
    /// </summary>
    public bool Shareable { get; private set; }

    /// <summary>Why the last formula could not be written.</summary>
    public string? Problem { get; private set; }

    sealed class Unwritable(string message) : Exception(message);

    /// <summary>The names that stand for a field or an item of a pivot cache, with its number among those the formula names; null for formulas elsewhere.</summary>
    public Dictionary<string, int>? Places;

    /// <summary>A formula .xls cannot hold and Excel replaces by an error value.</summary>
    sealed class Beyond : Exception;

    /// <summary>
    /// Writes a formula; false where the format has no tokens for it (see <see cref="Problem"/>). The row and the
    /// column are those of the cell it was read for: A1 for a name, a range's first cell for a rule.
    /// </summary>
    public bool Write(ParsedFormula formula, int row, int column, TokenPlace place) => Write(formula.Root, row, column, place);

    public bool Write(Node root, int row, int column, TokenPlace place)
    {
        (this.row, this.column, this.place) = (row, column, place);
        arrays = place is TokenPlace.Array or TokenPlace.Name or TokenPlace.Rule or TokenPlace.Value;
        distances = place is not (TokenPlace.Cell or TokenPlace.Array or TokenPlace.Object);
        (count, extraCount, volatility, functionDepth, singled) = (0, 0, false, 0, 0);
        (Replaced, Clipped, Shareable, Problem) = (false, false, true, null);
        intersected = -1;
        chain.Clear();
        try
        {
            // Room for the token that says the formula is volatile, which goes first.
            count = 4;
            var (state, keep) = place switch
            {
                TokenPlace.Name => (State.Arrays, true),
                TokenPlace.List or TokenPlace.Object => (State.Constants, true),
                _ => (State.One, false),
            };
            // A rule whose whole condition is an area has lost it in .xls (measured).
            if (xls && place == TokenPlace.Rule && root is RefNode { Kind: not RefKind.Cell })
                Lost(-1, 1, area: true);
            else
                Emit(root, state, keep, joined: false);
            if (volatility)
                (tokens[0], tokens[1], tokens[2], tokens[3]) = (0x19, 0x01, 0, 0);
            else
            {
                Buffer.BlockCopy(tokens, 4, tokens, 0, count - 4);
                count -= 4;
            }
            if (count > (xls ? LongestXls : LongestXlsb))
                throw TooLong();
            return true;
        }
        catch (Beyond)
        {
            // Measured: what .xls has no tokens for (LET, more than 30 arguments, functions nested more than eight
            // deep) is #VALUE! there, and the cell keeps its value.
            (tokens[0], tokens[1], count, extraCount) = (0x1C, 0x0F, 2, 0);
            Replaced = true;
            return true;
        }
        catch (Unwritable problem)
        {
            (count, extraCount) = (0, 0);
            Problem = problem.Message;
            return false;
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The classes of the tokens
    //
    // A token of a value says how the value is taken: 1 as a reference, 2 as one value, 3 as an array. Excel gives a
    // token its class from what surrounds it, function by function: what follows was found from the answers for every
    // function in five surroundings, and gives all classes of the test workbooks' formulas.

    /// <summary>What a place of the formula takes.</summary>
    enum State : byte
    {
        /// <summary>One value: ranges and array constants are cut to one.</summary>
        One,

        /// <summary>One value, but array constants stay whole: inside SUM and the functions that take anything.</summary>
        Constants,

        /// <summary>Arrays: inside SUMPRODUCT, in array formulas.</summary>
        Arrays,

        /// <summary>Arrays, one value again inside the next function: what SUM takes inside SUMPRODUCT.</summary>
        Whole,
    }

    /// <summary>The class of a reference, or of a function's result that may be one.</summary>
    static int Referring(State state, bool keep) => keep ? 1 : state <= State.Constants ? 2 : 3;

    /// <summary>The class of an array constant, or of a function's result that is an array.</summary>
    static int Listing(State state) => state == State.One ? 2 : 3;

    static int Valued(State state) => state <= State.Constants ? 2 : 3;

    int ClassOf(TokenFunction function, State state, bool keep) => function.Result switch
    {
        TokenFunction.Gives.Reference => Referring(state, keep),
        TokenFunction.Gives.Array => Listing(state),
        TokenFunction.Gives.Spill => keep ? 1 : Listing(state),
        TokenFunction.Gives.Always => 2,
        _ => Valued(state),
    };

    /// <summary>What an argument of a class takes (see <see cref="Calc.Function.Class"/>) inside a call that stands in a place itself.</summary>
    (State State, bool Keep) Taken(char letter, State state, int own)
    {
        // Inside a function that gives a reference to where one is taken, everything is one value again.
        var inside = own == 1 ? State.One : state == State.Whole ? State.Constants : state;
        var constants = arrays ? State.Arrays : State.Constants;
        var anything = arrays ? State.Arrays : state == State.Arrays ? State.Whole : State.Constants;
        return letter switch
        {
            'x' => (inside, true),
            'V' => (State.One, false),
            'B' => (State.One, true),
            'A' => (State.Arrays, false),
            'a' => (State.Arrays, true),
            'F' or 'G' or 'R' => (anything, true),
            't' => (anything, false),
            'T' => (constants, false),
            'w' => (constants, true),
            _ => (inside, false),
        };
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The parts

    /// <summary>The operators from the outermost down the left side of a formula to its first value, with the place of the token that announces joined references.</summary>
    readonly List<(BinaryNode Node, int Announced)> chain = [];

    /// <summary>Writes a part standing in a place.</summary>
    /// <param name="keep">References stay references there.</param>
    /// <param name="joined">The part belongs to joined references that were announced.</param>
    void Emit(Node node, State state, bool keep, bool joined)
    {
        // A sum of a thousand terms leans to the left as far: that side is walked without calling itself.
        var from = chain.Count;
        while (node is BinaryNode binary)
        {
            var joins = binary.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range;
            chain.Add((binary, joins && !joined ? Announce(binary, Referring(state, keep), state, keep) : -1));
            (keep, joined) = (joins, joins);
            node = binary.Left;
        }
        One(node, state, keep, joined);
        while (chain.Count > from)
        {
            var (binary, announced) = chain[^1];
            chain.RemoveAt(chain.Count - 1);
            var joins = binary.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range;
            Emit(binary.Right, state, joins, joins);
            // For the intersection a blank is the operator: the others before it are blanks.
            Blanks(binary.Op == BinaryOp.Intersect && binary.OpSpace.Length > 0 ? binary.OpSpace[1..] : binary.OpSpace, 0);
            Put(Token(binary.Op));
            if (binary.Op is BinaryOp.Union or BinaryOp.Intersect)
                Shareable = false;
            if (announced >= 0)
                Length(announced, count - announced - 2);
            if (binary.Op == BinaryOp.Intersect)
                (intersected, intersectedLength) = (count, announced);
        }
    }

    static byte Token(BinaryOp op) => op switch
    {
        BinaryOp.Add => 0x03,
        BinaryOp.Subtract => 0x04,
        BinaryOp.Multiply => 0x05,
        BinaryOp.Divide => 0x06,
        BinaryOp.Power => 0x07,
        BinaryOp.Concat => 0x08,
        BinaryOp.Less => 0x09,
        BinaryOp.LessEqual => 0x0A,
        BinaryOp.Equal => 0x0B,
        BinaryOp.GreaterEqual => 0x0C,
        BinaryOp.Greater => 0x0D,
        BinaryOp.NotEqual => 0x0E,
        BinaryOp.Intersect => 0x0F,
        BinaryOp.Union => 0x10,
        _ => 0x11,
    };

    void One(Node node, State state, bool keep, bool joined)
    {
        switch (node)
        {
            case RefNode reference:
                // Inside an at sign that stays, one the class would say stands there itself: SINGLE(A1:A3+1) is SINGLE(SINGLE(A1:A3)+1) in a plain formula.
                if (singled > 0 && !arrays && Referring(state, keep) == 2 && reference.Kind != RefKind.Cell && tables.Several(reference, row, column))
                {
                    Single(new UnaryNode('@', reference), reference, "", state, keep, stays: true);
                    break;
                }
                Lead(node);
                Reference(reference, Referring(state, keep));
                break;
            case NumberNode number:
                Lead(node);
                Number(number.Value);
                break;
            case TextNode text:
                Lead(node);
                Text(text.Value);
                break;
            case LogicalNode logical:
                Lead(node);
                Put(0x1D);
                Put(logical.Value ? (byte)1 : (byte)0);
                break;
            case ErrorNode error:
                Lead(node);
                if (error.Value == CellError.Reference)
                    Lost(error, Referring(state, keep));
                else
                {
                    Put(0x1C);
                    Put((byte)error.Value);
                }
                break;
            case MissingNode:
                Lead(node);
                Put(0x16);
                break;
            case ArrayNode array:
                Lead(node);
                Constants(array, Listing(state));
                break;
            case NameNode name:
                Lead(node);
                if (Places != null && Places.TryGetValue(name.Name, out var index))
                {
                    // PtgSxName: a field or an item of a pivot cache.
                    Put(0x18);
                    Put(0x1D);
                    Long((uint)index);
                    break;
                }
                Name(name, Referring(state, keep));
                break;
            case TableRefNode table:
                Lead(node);
                TablePart(table, Referring(state, keep));
                break;
            case ParenNode paren:
                Emit(paren.Inner, state, keep, joined);
                if (!Ending(paren.CloseSpace, paren))
                {
                    Blanks(paren.Space, 2);
                    Blanks(paren.CloseSpace, 4);
                }
                Put(0x15);
                break;
            case UnaryNode { Op: '@' } single:
                Single(single, single.Operand, "", state, keep);
                break;
            case UnaryNode unary:
                // A minus right before a number belongs to it, a plus there goes (measured: --1 is the sign of -1).
                if (unary.Operand is NumberNode { Space.Length: 0 } value)
                {
                    Lead(node);
                    Number(unary.Op == '-' ? -value.Value : value.Value);
                    break;
                }
                Emit(unary.Operand, state, false, joined: false);
                Lead(node);
                Put(unary.Op == '-' ? (byte)0x13 : (byte)0x12);
                break;
            case PostfixNode { Op: '#' } spilled:
                Call(TokenFunction.Of("_xlfn.ANCHORARRAY", format), spilled, [spilled.Operand], "", state, keep);
                break;
            case PostfixNode percent:
                Emit(percent.Operand, state, false, joined: false);
                Blanks(percent.OpSpace, 0);
                Put(0x14);
                break;
            case FunctionNode function:
                {
                    if (function.Name.LastIndexOf('!') is > 0 and var mark)
                    {
                        Named(function, mark, state, keep);
                        break;
                    }
                    var known = TokenFunction.Of(function.Name, format);
                    if (known.Form == TokenFunction.Shape.Single && function.Arguments.Length == 1)
                        Single(function, function.Arguments[0], function.CloseSpace, state, keep);
                    else
                        Call(known, function, function.Arguments, function.CloseSpace, state, keep);
                    break;
                }
            case CallNode call:
                Called(call, state, keep);
                break;
            default:
                throw new Unwritable("it holds a part no token stands for");
        }
    }

    /// <summary>
    /// The blanks before a part that is one token. Those the whole formula begins with are kept like all others: only
    /// what Excel reads from .xlsx has lost them, by its reader.
    /// </summary>
    void Lead(Node node) => Blanks(node.Space, 0);

    /// <summary>
    /// The blanks written before something, as Excel keeps them: how many line breaks, then how many blanks stand
    /// after the last of them. The type says before what: 0 a value, an operator or a function's name, 2 an opening
    /// and 4 a closing parenthesis; one more for line breaks.
    /// </summary>
    void Blanks(string space, int type)
    {
        if (space.Length == 0)
            return;
        var last = space.LastIndexOf('\n');
        if (last >= 0)
            Spaces((byte)(type + 1), space.AsSpan(0, last + 1).Count('\n'));
        Spaces((byte)type, space.Length - last - 1);
    }

    /// <summary>
    /// The blanks before a closing parenthesis right behind an intersection stand before the intersection's token,
    /// inside the joined references (measured, SUM(A1:C3 B1:B3 )): the blank that is the operator is the first of them.
    /// </summary>
    bool Ending(string close, ParenNode? paren = null)
    {
        if (close.Length == 0 || count != intersected)
            return false;
        count--;
        if (paren != null)
            Blanks(paren.Space, 2);
        Blanks(close, 4);
        Put(0x0F);
        if (intersectedLength >= 0)
            Length(intersectedLength, count - intersectedLength - 2);
        return true;
    }

    void Spaces(byte type, int number)
    {
        for (; number > 0; number -= 255)
        {
            Put(0x19);
            Put(0x40);
            Put(type);
            Put((byte)Math.Min(number, 255));
        }
    }

    void Number(double value)
    {
        if (value >= 0 && value <= ushort.MaxValue && value == Math.Floor(value))
        {
            Put(0x1E);
            Short((ushort)value);
            return;
        }
        Put(0x1F);
        BinaryPrimitives.WriteDoubleLittleEndian(Room(8), value);
    }

    void Text(string text)
    {
        // Excel takes no longer text in a formula.
        if (text.Length > 255)
            throw new Unwritable("a text in it is longer than 255 characters");
        Put(0x17);
        if (xls)
            ShortText(text, ref tokens, ref count);
        else
        {
            Short((ushort)text.Length);
            System.Text.Encoding.Unicode.GetBytes(text, Room(text.Length * 2));
        }
    }

    /// <summary>A text of .xls: its length and a flag, a byte for each character where that is enough for all.</summary>
    static void ShortText(string text, ref byte[] bytes, ref int count, bool longLength = false)
    {
        var wide = text.AsSpan().ContainsAnyExceptInRange('\0', '\u00FF');
        var head = longLength ? 3 : 2;
        var space = Room(ref bytes, ref count, head + (wide ? text.Length * 2 : text.Length));
        if (longLength)
            BinaryPrimitives.WriteUInt16LittleEndian(space, (ushort)text.Length);
        else
            space[0] = (byte)text.Length;
        space[head - 1] = wide ? (byte)1 : (byte)0;
        if (wide)
            System.Text.Encoding.Unicode.GetBytes(text, space[head..]);
        else
            System.Text.Encoding.Latin1.GetBytes(text, space[head..]);
    }

    /// <summary>An array constant: the token holds its place, its size and values stand behind the formula.</summary>
    void Constants(ArrayNode array, int cls)
    {
        Shareable = false;
        Class(0x20, cls);
        Room(xls ? 7 : 14).Clear();
        if (xls)
        {
            if (array.Columns > 256 || array.Rows > 65536)
                throw new Beyond();
            ExtraRoom(1)[0] = (byte)(array.Columns - 1);
            BinaryPrimitives.WriteUInt16LittleEndian(ExtraRoom(2), (ushort)(array.Rows - 1));
        }
        else
        {
            BinaryPrimitives.WriteInt32LittleEndian(ExtraRoom(4), array.Rows);
            BinaryPrimitives.WriteInt32LittleEndian(ExtraRoom(4), array.Columns);
        }
        foreach (var item in array.Items)
        {
            switch (item.Kind)
            {
                case ValueKind.Text:
                    var text = item.Text;
                    if (xls)
                    {
                        ExtraRoom(1)[0] = 0x02;
                        ShortText(text, ref extra, ref extraCount, longLength: true);
                    }
                    else
                    {
                        ExtraRoom(1)[0] = 0x01;
                        BinaryPrimitives.WriteUInt16LittleEndian(ExtraRoom(2), (ushort)text.Length);
                        System.Text.Encoding.Unicode.GetBytes(text, ExtraRoom(text.Length * 2));
                    }
                    break;
                case ValueKind.Logical:
                    Small(xls ? (byte)0x04 : (byte)0x02, item.Logical ? (byte)1 : (byte)0, xls ? 8 : 1);
                    break;
                case ValueKind.Error:
                    Small(xls ? (byte)0x10 : (byte)0x04, (byte)item.Error, xls ? 8 : 4);
                    break;
                default:
                    ExtraRoom(1)[0] = xls ? (byte)0x01 : (byte)0x00;
                    BinaryPrimitives.WriteDoubleLittleEndian(ExtraRoom(8), item.Number);
                    break;
            }
        }

        void Small(byte type, byte value, int size)
        {
            ExtraRoom(1)[0] = type;
            var room = ExtraRoom(size);
            room.Clear();
            room[0] = value;
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Functions

    /// <summary>A function by its number, or by name where the format has none for it.</summary>
    void Call(TokenFunction function, Node node, Node[] arguments, string close, State state, bool keep)
    {
        if (function.Unknown)
            throw new Beyond();
        if (function.Volatile)
            volatility = true;
        var own = ClassOf(function, state, keep);
        if (xls && arguments.Length > 30 || ++functionDepth > 8 && xls)
            throw new Beyond();
        if (function.Number == TokenFunction.ByName)
        {
            ByName(function, node, arguments, close, state, own);
            functionDepth--;
            return;
        }
        // What the format's tables do not allow Excel refuses the whole file for.
        if (!function.Command && (arguments.Length < function.Least || arguments.Length > function.Most))
            throw new Unwritable($"{function.Name} has {arguments.Length} arguments");
        if (function.Form == TokenFunction.Shape.Sum && arguments.Length == 1)
        {
            Argument(function, arguments, 0, state, own);
            Closing(node, close);
            Attribute(0x10, 0);
            functionDepth--;
            return;
        }
        var form = function.Form;
        if (form == TokenFunction.Shape.If && arguments.Length is 2 or 3)
            Branches(function, node, arguments, close, state, own);
        else if (form == TokenFunction.Shape.Choose && arguments.Length >= 2)
            Choices(function, node, arguments, close, state, own);
        else if (form == TokenFunction.Shape.IfError && arguments.Length == 2)
        {
            // Where the value is no error, the jump passes over the other one.
            Argument(function, arguments, 0, state, own);
            Attribute(0x80, 0);
            var jump = count - 2;
            Argument(function, arguments, 1, state, own);
            Closing(node, close);
            Length(jump, count - jump - 2);
            Attribute(0x08, 2);
        }
        else
        {
            for (var i = 0; i < arguments.Length; i++)
                Argument(function, arguments, i, state, own);
            Closing(node, close);
        }
        if (function.Fixed)
        {
            Class(0x21, own);
            Short((ushort)function.Number);
        }
        else
        {
            Class(0x22, own);
            Put((byte)arguments.Length);
            Short((ushort)(function.Command ? function.Number | 0x8000 : function.Number));
        }
        functionDepth--;
    }

    void Argument(TokenFunction function, Node[] arguments, int index, State state, int own)
    {
        var (taken, keep) = Taken(function.Class(index, arguments.Length), state, own);
        Emit(arguments[index], taken, keep, joined: false);
    }

    /// <summary>The blanks before a function's closing parenthesis, then those before its name: both stand right before the function's token.</summary>
    void Closing(Node node, string close)
    {
        if (!Ending(close))
            Blanks(close, 4);
        Blanks(node.Space, 0);
    }

    /// <summary>IF: a jump after the condition to the second branch, one after each branch to the end.</summary>
    void Branches(TokenFunction function, Node node, Node[] arguments, string close, State state, int own)
    {
        Argument(function, arguments, 0, state, own);
        Attribute(0x02, 0);
        var test = count - 2;
        Argument(function, arguments, 1, state, own);
        if (arguments.Length == 2)
        {
            Closing(node, close);
            Attribute(0x08, 3);
            Length(test, count - test - 2);
            return;
        }
        Attribute(0x08, 0);
        var first = count - 2;
        Length(test, count - test - 2);
        Argument(function, arguments, 2, state, own);
        Closing(node, close);
        Attribute(0x08, 3);
        // To the last byte of the function's token, which is four long.
        Length(first, count + 4 - first - 2 - 1);
    }

    /// <summary>CHOOSE: a table of where each choice begins, counted from the table, and the function's token last; a jump to the end after each choice.</summary>
    void Choices(TokenFunction function, Node node, Node[] arguments, string close, State state, int own)
    {
        Argument(function, arguments, 0, state, own);
        var choices = arguments.Length - 1;
        Attribute(0x04, (ushort)choices);
        var table = count;
        Room((choices + 1) * 2).Clear();
        Span<int> jumps = choices <= 64 ? stackalloc int[choices] : new int[choices];
        for (var i = 0; i < choices; i++)
        {
            Length(table + i * 2, count - table);
            Argument(function, arguments, i + 1, state, own);
            if (i == choices - 1)
                Closing(node, close);
            Attribute(0x08, 0);
            jumps[i] = count - 2;
        }
        Length(table + choices * 2, count - table);
        foreach (var jump in jumps)
            Length(jump, count + 4 - jump - 2 - 1);
    }

    /// <summary>A function called by a name that stands before its arguments: one newer than the format, an add-in's, the user's.</summary>
    void ByName(TokenFunction function, Node node, Node[] arguments, string close, State state, int own)
    {
        var known = function.AddIn || function.Name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase);
        if (arguments.Length > 254)
            throw new Unwritable($"{function.Name} has too many arguments");
        // In .xls the name counts as one of a user's function's thirty arguments; and a name that holds a LAMBDA is no function there.
        if (xls && !known && (arguments.Length > 29 || tables.MakesFunction(function.Name)))
            throw new Beyond();
        // A function of Excel's keeps the blanks before its name at its own token, and those before its first
        // argument stand before the name (measured; not so in LET, whose first argument is a name it declares). A
        // function of the user's keeps them before its name, and before the argument.
        if (!known)
            Blanks(node.Space, 0);
        var at = count;
        if (function.AddIn)
        {
            var (sheets, name) = tables.AddIn(function.Name);
            External(sheets, name, 1);
        }
        else
        {
            Class(0x23, 1);
            Counted(-1, tables.Name(function.Name, called: true));
        }
        var size = count - at;
        // LAMBDA loses the blanks before the names of its parameters (measured), and keeps those before what it calculates.
        var lambda = function.Result == TokenFunction.Gives.Always;
        for (var i = 0; i < arguments.Length; i++)
        {
            if (lambda && i < arguments.Length - 1 && arguments[i] is NameNode parameter)
            {
                Name(parameter, 1);
                continue;
            }
            Argument(function, arguments, i, state, own);
            if (i == 0 && known && !lambda && arguments[0] is not NameNode { Name: ['_', 'x' or 'X', 'l' or 'L', 'p' or 'P', 'm' or 'M', '.', ..] })
                Behind(at, size);
        }
        if (known)
            Closing(node, close);
        else if (!Ending(close))
            Blanks(close, 4);
        Class(0x22, own);
        Put((byte)(arguments.Length + 1));
        Short(TokenFunction.ByName);
    }

    /// <summary>Moves a name's token behind the blanks that follow it.</summary>
    void Behind(int at, int size)
    {
        var end = at + size;
        while (end + 4 <= count && tokens[end] == 0x19 && tokens[end + 1] == 0x40)
            end += 4;
        if (end == at + size)
            return;
        Span<byte> name = stackalloc byte[size];
        tokens.AsSpan(at, size).CopyTo(name);
        tokens.AsSpan(at + size, end - at - size).CopyTo(tokens.AsSpan(at));
        name.CopyTo(tokens.AsSpan(end - size));
    }

    /// <summary>A function of another workbook or of a sheet ([1]!Rate(2)), called by its name as a user's function is.</summary>
    void Named(FunctionNode function, int mark, State state, bool keep)
    {
        var sheet = FormulaParser.PrefixOf(function.Name[..mark]);
        if (function.Arguments.Length > (xls ? 29 : 254) || ++functionDepth > 8 && xls)
            throw xls ? new Beyond() : new Unwritable($"{function.Name} has too many arguments");
        Lead(function);
        var user = TokenFunction.Of(function.Name, format);
        var own = Referring(state, keep);
        var called = function.Name[(mark + 1)..];
        // One named as a function of Excel's goes without the mark that tells it from that.
        if (called.StartsWith(Openable.Mark, StringComparison.OrdinalIgnoreCase))
            called = called[Openable.Mark.Length..];
        // Another workbook's name with a LAMBDA is not known as one here.
        if (xls && sheet.Book == "0" && tables.MakesFunction(called))
            throw new Beyond();
        var (sheets, name) = tables.Name(sheet, called, called: true);
        External(sheets, name, 1);
        for (var i = 0; i < function.Arguments.Length; i++)
            Argument(user, function.Arguments, i, state, own);
        if (!Ending(function.CloseSpace))
            Blanks(function.CloseSpace, 4);
        Class(0x22, own);
        Put((byte)(function.Arguments.Length + 1));
        Short(TokenFunction.ByName);
        functionDepth--;
    }

    /// <summary>A LAMBDA called where it is written: it stands where a name would.</summary>
    void Called(CallNode call, State state, bool keep)
    {
        if (xls)
            throw new Beyond();
        if (call.Arguments.Length > 254)
            throw new Unwritable("a call in it has too many arguments");
        var own = Referring(state, keep);
        var user = TokenFunction.Of("", format);
        Lead(call);
        Emit(call.Target, State.Constants, true, joined: false);
        for (var i = 0; i < call.Arguments.Length; i++)
            Argument(user, call.Arguments, i, state, own);
        if (!Ending(call.CloseSpace))
            Blanks(call.CloseSpace, 4);
        Class(0x22, own);
        Put((byte)(call.Arguments.Length + 1));
        Short(TokenFunction.ByName);
    }

    /// <summary>
    /// The at sign, _xlfn.SINGLE in files. In a cell's plain formula it goes where one value is taken and what stands
    /// behind it may be several: the class of its token says it, and Excel shows the sign there by itself. Where it
    /// stays, it is a function called by name: before one cell, in array formulas and names, and where a parenthesis or
    /// a blank stands between what it is about and its own token (SINGLE((A1:A3)), 1+ SINGLE(A1:A3), SINGLE(A1:A3 )).
    /// What Excel turns from shared formulas of a few cells into single ones for .xls keeps it everywhere; the class
    /// says the same.
    /// </summary>
    void Single(Node node, Node operand, string close, State state, bool keep, bool stays = false)
    {
        var written = node is UnaryNode;
        if (!stays && !keep && place is TokenPlace.Cell or TokenPlace.Shared && operand is not ParenNode && (written || close.Length == 0 && node.Space.Length == 0) && OneOf(operand, state) && tables.Several(operand, row, column))
        {
            if (operand is TableRefNode table)
            {
                Lead(node);
                Lead(operand);
                TablePart(table, Referring(state, false), single: true);
            }
            else
            {
                // The blanks before the sign stand before what it is about.
                if (written)
                    Lead(node);
                Emit(operand, state, false, joined: false);
            }
            return;
        }
        singled++;
        Call(TokenFunction.Of("_xlfn.SINGLE", format), node, [operand], close, state, keep);
        singled--;
    }

    /// <summary>Whether a part's token is of the class of one value in a place: inside SUMPRODUCT it is not, and the at sign stays.</summary>
    bool OneOf(Node operand, State state) => operand switch
    {
        ArrayNode => Listing(state),
        FunctionNode function when !function.Name.Contains('!') => ClassOf(TokenFunction.Of(function.Name, format), state, false),
        _ => Referring(state, false),
    } == 2;

    // ----------------------------------------------------------------------------------------------------------------
    // Bytes

    void Class(int token, int cls) => Put((byte)((token & 0x1F) | cls << 5));

    void Attribute(byte flag, ushort value)
    {
        Put(0x19);
        Put(flag);
        Short(value);
    }

    void Put(byte value)
    {
        if (count == tokens.Length)
            Array.Resize(ref tokens, count * 2);
        tokens[count++] = value;
    }

    /// <summary>Puts a length or a jump where it was left open.</summary>
    void Length(int at, int length)
    {
        if (length > ushort.MaxValue)
            throw TooLong();
        BinaryPrimitives.WriteUInt16LittleEndian(tokens.AsSpan(at), (ushort)length);
    }

    Exception TooLong() => xls ? new Beyond() : new Unwritable("it is too long");

    void Short(ushort value) => BinaryPrimitives.WriteUInt16LittleEndian(Room(2), value);

    void Long(uint value) => BinaryPrimitives.WriteUInt32LittleEndian(Room(4), value);

    Span<byte> Room(int size) => Room(ref tokens, ref count, size);

    Span<byte> ExtraRoom(int size) => Room(ref extra, ref extraCount, size);

    static Span<byte> Room(ref byte[] bytes, ref int count, int size)
    {
        if (count + size > bytes.Length)
        {
            // A formula's length is bounded: more is no formula.
            if (count + size > 1 << 26)
                throw new Unwritable("it is too long");
            Array.Resize(ref bytes, Math.Max(bytes.Length * 2, count + size));
        }
        var room = bytes.AsSpan(count, size);
        count += size;
        return room;
    }
}
