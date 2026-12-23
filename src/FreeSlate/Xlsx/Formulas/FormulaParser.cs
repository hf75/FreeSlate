using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>A formula that cannot be read: what is wrong and where.</summary>
sealed class FormulaException(string message, int position) : Exception(message)
{
    public int Position { get; } = position;

    /// <summary>The formula ends where a parenthesis is still open: what Excel closes where a user types it.</summary>
    public bool Unclosed { get; init; }
}

/// <summary>
/// Reads a formula's text into its parts, by the grammar Excel reads formulas with: the reference operators bind most
/// (colon, blank, comma), then the sign, the percent sign, the power, multiplication and division, addition and
/// subtraction, the ampersand, and last the comparisons; operators of one rank work from left to right, the power too.
/// A comma is the union of references only between parentheses or at the formula's top, among a function's arguments
/// it separates them. References are read relative to the cell the formula is written for (see RefNode). With a
/// culture's syntax it reads a formula as a user of that language types it, into the parts of the file's English.
/// </summary>
sealed partial class FormulaParser
{
    readonly string text;
    readonly int row, column;
    readonly Syntax syntax;

    /// <summary>
    /// Whether cells are read as names, but those with a dollar sign and those of a sheet: so Excel reads the whole of a
    /// formula where LET or LAMBDA gives a name that is a cell's (measured: =LET(x1,1,x1+A1)+B1 is kept as
    /// LET(_xlpm.x1,1,_xlpm.x1+_xlnm.A1)+_xlnm.B1, and A1 and B1 are names nobody gave).
    /// </summary>
    readonly bool cellNames;

    /// <summary>Whether such a name was met.</summary>
    bool cellGiven;
    int at;

    const int Joined = 0, Comparison = 1, Concat = 2, Additive = 3, Multiplicative = 4, Power = 5, Percent = 6, Union = 8, Intersect = 9, Range = 10, Area = 11;

    FormulaParser(string text, int row, int column, Syntax syntax, bool cellNames)
    {
        this.cellNames = cellNames;
        this.text = text;
        this.row = row;
        this.column = column;
        this.syntax = syntax;
    }

    /// <summary>
    /// The function a typed name calls: one typed by its name in the culture's language is kept by its English one;
    /// an English name the culture writes otherwise names a function of the user's, which files mark as one where
    /// Excel has a function of that name ("=SUM(1;2)" in German is _xludf.SUM, measured).
    /// </summary>
    string Called(string word)
    {
        if (syntax.Culture is not { } culture)
            return word;
        // What files write for a field is typed with a dot (measured: =_FV(A1,"Name") is refused).
        if (Calc.Functions.Plain(word).Equals(Calc.Functions.FieldNotation, StringComparison.OrdinalIgnoreCase))
            throw Error("That function isn't valid.");
        var english = culture.EnglishFunction(word);
        if (!english.Equals(word, StringComparison.OrdinalIgnoreCase))
            return english;
        // A name with the prefix of files (_xlfn.SEQUENCE) is the function it names.
        if (Calc.Functions.Plain(word).Length != word.Length)
            return word;
        return Calc.Functions.Find(word) is { } known && !culture.FunctionName(known.Name).Equals(word, StringComparison.OrdinalIgnoreCase)
            ? "_xludf." + word
            : word;
    }

    /// <summary>Reads a formula written for a cell; the text without the equals sign (one in front is passed over).</summary>
    /// <exception cref="FormulaException">The text is no formula.</exception>
    public static ParsedFormula Parse(string text, int row, int column, Syntax? syntax = null) => Parse(text, row, column, syntax ?? Syntax.File, cellNames: false);

    static ParsedFormula Parse(string text, int row, int column, Syntax syntax, bool cellNames)
    {
        var parser = new FormulaParser(text, row, column, syntax, cellNames);
        if (text.StartsWith('='))
            parser.at = 1;
        parser.dense = syntax is { Lotus: true } && Signed(text);
        var root = parser.Expression(0, union: !parser.dense);
        var trailing = parser.Whitespace();
        if (parser.at < text.Length)
            throw parser.Error($"Unexpected '{text[parser.at]}'");
        return parser.cellGiven ? Parse(text, row, column, syntax, cellNames: true) : new ParsedFormula(root, trailing);
    }

    public static ParsedFormula? TryParse(string text, int row, int column, Syntax? syntax = null)
    {
        try
        {
            return Parse(text, row, column, syntax);
        }
        catch (FormulaException)
        {
            return null;
        }
    }

    FormulaException Error(string message) => new($"{message} at {at + 1} in '{text}'", at);

    FormulaException Unclosed(string message) => new($"{message} at {at + 1} in '{text}'", at) { Unclosed = true };

    string Whitespace()
    {
        var start = at;
        while (at < text.Length && text[at] is ' ' or '\n' or '\r' or '\t' or '\u00A0')
            at++;
        return at == start || dense ? "" : text[start..at];
    }

    /// <summary>How deep parentheses, functions and signs may nest (Excel nests functions 64 deep): what is read is walked by code that calls itself.</summary>
    const int Deepest = 256;
    int depth;

    Node Expression(int min, bool union)
    {
        if (++depth > Deepest)
            throw Error("The formula nests too deeply");
        try
        {
            return Operators(min, union);
        }
        finally
        {
            depth--;
        }
    }

    Node Operators(int min, bool union)
    {
        var left = Prefix();
        while (true)
        {
            var mark = at;
            var space = Whitespace();
            if (at >= text.Length)
            {
                at = mark;
                return left;
            }
            var c = text[at];
            if (c == '%')
            {
                if (Percent < min)
                {
                    at = mark;
                    return left;
                }
                at++;
                left = new PostfixNode(left, '%', space);
                continue;
            }
            if (c == '.' && left is not NumberNode && FieldsAt(at) is > 0 and var end)
            {
                if (Union < min)
                {
                    at = mark;
                    return left;
                }
                left = Fields(left, end);
                // What is called with arguments behind a field is the field's value (A1.Name(1)).
                if (at < text.Length && text[at] == '(')
                    left = Postfixes(left);
                continue;
            }
            BinaryOp op;
            int rank, length = 1;
            switch (c)
            {
                case '+': (op, rank) = (BinaryOp.Add, Additive); break;
                case '-': (op, rank) = (BinaryOp.Subtract, Additive); break;
                case '*': (op, rank) = (BinaryOp.Multiply, Multiplicative); break;
                case '/': (op, rank) = (BinaryOp.Divide, Multiplicative); break;
                case '^': (op, rank) = (BinaryOp.Power, Power); break;
                case '&': (op, rank) = (BinaryOp.Concat, Concat); break;
                case '=': (op, rank) = (BinaryOp.Equal, Comparison); break;
                case '<':
                    rank = Comparison;
                    var next = at + 1 < text.Length ? text[at + 1] : '\0';
                    (op, length) = next == '=' ? (BinaryOp.LessEqual, 2) : next == '>' ? (BinaryOp.NotEqual, 2) : (BinaryOp.Less, 1);
                    break;
                case '>':
                    rank = Comparison;
                    (op, length) = at + 1 < text.Length && text[at + 1] == '=' ? (BinaryOp.GreaterEqual, 2) : (BinaryOp.Greater, 1);
                    break;
                case ':':
                    // Two cells right beside a colon are an area before anything else is joined: A1:A3 : B2:B3 joins two areas.
                    (op, rank) = (BinaryOp.Range, space.Length == 0 && left is RefNode { Kind: RefKind.Cell } && CellAt(at + 1, out _, out _, out _, out _) >= 0 ? Area : Range);
                    break;
                case '.' when syntax.Culture != null && at + 1 < text.Length && text[at + 1] == '.':
                    (op, rank, length) = (BinaryOp.Range, space.Length == 0 && left is RefNode { Kind: RefKind.Cell } && Points(at) ? Area : Range, 2);
                    break;
                case '#' when SignedWord(at) is { } word and not "NOT":
                    // Lotus' own words bind least, one like the other, from left to right.
                    if (Joined < min)
                    {
                        at = mark;
                        return left;
                    }
                    at += word.Length + 2;
                    left = new FunctionNode(word, [left, Expression(Joined + 1, union)], "") { Space = space };
                    continue;
                default:
                    if (c == syntax.Argument && union)
                        (op, rank) = (BinaryOp.Union, Union);
                    else if (space.Length > 0 && StartsOperand(c))
                        (op, rank, length) = (BinaryOp.Intersect, Intersect, 0);
                    else
                    {
                        at = mark;
                        return left;
                    }
                    break;
            }
            if (rank < min)
            {
                at = mark;
                return left;
            }
            at += length;
            var before = names;
            names |= op == BinaryOp.Range && left is NameNode;
            var right = Expression(rank + 1, union);
            names = before;
            left = Fold(op, left, right, space);
        }
    }

    /// <summary>Whether a character can begin a value: after a blank it makes the blank the intersection operator.</summary>
    static bool StartsOperand(char c) => char.IsLetter(c) || c is '$' or '_' or '\\' or '\'' or '[' or '(' or '#' or '@' || char.IsAsciiDigit(c);

    /// <summary>Two cells joined by a colon with nothing between are one reference to an area.</summary>
    static Node Fold(BinaryOp op, Node left, Node right, string space)
    {
        if (op == BinaryOp.Range && space.Length == 0 && left is RefNode { Kind: RefKind.Cell } first && right is RefNode { Kind: RefKind.Cell, Sheet: null, Space.Length: 0 } last)
        {
            first.Kind = RefKind.Area;
            (first.Row2, first.Column2, first.RowAbsolute2, first.ColumnAbsolute2) = (last.Row1, last.Column1, last.RowAbsolute1, last.ColumnAbsolute1);
            return first;
        }
        return new BinaryNode(op, left, right, space);
    }

    Node Prefix()
    {
        var space = Whitespace();
        if (at >= text.Length)
            throw Error("The formula ends where a value is expected");
        var c = text[at];
        Node node;
        if (c == '@' && syntax.Lotus)
            node = AtFunction();
        else if (c is '-' or '+' or '@')
        {
            at++;
            node = new UnaryNode(c, Expression(c == '@' ? Intersect : Union, union: false));
        }
        else if (c == '#' && SignedWord(at) == "NOT")
            return Negated(space);
        else
            node = Postfixes(Primary());
        node.Space = space;
        return node;
    }

    /// <summary>What may follow a value directly: the hash of a spilled range, and arguments that call it.</summary>
    Node Postfixes(Node node)
    {
        while (at < text.Length)
        {
            if (text[at] == '#' && node is RefNode or NameNode or ParenNode or FunctionNode or TableRefNode && ErrorLength(at, out _) == 0 && SignedWord(at) == null)
            {
                at++;
                node = new PostfixNode(node, '#', "");
            }
            else if (text[at] == '(' && node is ParenNode or FunctionNode or CallNode)
            {
                at++;
                var arguments = Arguments(out var close, out var gaps);
                node = new CallNode(node, arguments, close) { Gaps = gaps };
            }
            else
                break;
        }
        return node;
    }

    Node Primary()
    {
        var c = text[at];
        if (c == '"')
            return Text();
        if (char.IsAsciiDigit(c) || c == syntax.Decimal && at + 1 < text.Length && char.IsAsciiDigit(text[at + 1]))
            return (Node?)RowsAt(at, null) ?? Number();
        switch (c)
        {
            case '#': return ErrorValue();
            case '{': return Array();
            case '(':
                at++;
                var inner = Expression(0, union: !dense);
                var close = Whitespace();
                // Excel closes a function's parentheses left open where a user types a formula, not these (measured).
                if (at >= text.Length)
                    throw Error("')' expected");
                Expect(')');
                return new ParenNode(inner, close);
            case '\'': return Quoted();
            case '[': return Bracket();
        }
        if (c == '$' || IsNameStart(c))
            return Word();
        throw Error($"Unexpected '{c}'");
    }

    void Expect(char c)
    {
        if (at >= text.Length || text[at] != c)
            throw Error($"'{c}' expected");
        at++;
    }

    TextNode Text()
    {
        var start = ++at;
        StringBuilder? value = null;
        while (true)
        {
            var quote = text.IndexOf('"', at);
            if (quote < 0)
                throw Error("A text has no closing quote");
            if (quote + 1 < text.Length && text[quote + 1] == '"')
            {
                (value ??= new StringBuilder()).Append(text, start, quote + 1 - start);
                start = at = quote + 2;
                continue;
            }
            at = quote + 1;
            return new TextNode(value == null ? text[start..quote] : value.Append(text, start, quote - start).ToString());
        }
    }

    NumberNode Number()
    {
        var start = at;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        if (at < text.Length && text[at] == syntax.Decimal)
        {
            at++;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
        }
        if (at < text.Length && text[at] is 'E' or 'e')
        {
            var exponent = at + 1;
            if (exponent < text.Length && text[exponent] is '+' or '-')
                exponent++;
            if (exponent < text.Length && char.IsAsciiDigit(text[exponent]))
            {
                at = exponent;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
            }
        }
        var written = text[start..at];
        if (!TryReadNumber(written, syntax.Decimal, out var value))
            throw Error($"'{written}' is no number");
        return new NumberNode(value, syntax.Decimal == '.' ? written : written.Replace(syntax.Decimal, '.'));
    }

    /// <summary>
    /// A number as Excel takes it where it is written into a formula: of its digits the first fifteen count, the rest
    /// are cut off, not rounded (1.0049999999999999 is 1.00499999999999); what is too small to be a number is zero.
    /// </summary>
    internal static bool TryReadNumber(string written, char decimalSeparator, out double value)
    {
        Span<char> kept = stackalloc char[written.Length];
        var (significant, mantissa) = (0, true);
        for (var i = 0; i < written.Length; i++)
        {
            var c = written[i];
            if (c == decimalSeparator && mantissa)
                c = '.';
            else if (c is 'E' or 'e')
                mantissa = false;
            else if (mantissa && char.IsAsciiDigit(c) && (significant > 0 || c != '0') && ++significant > 15)
                c = '0';
            kept[i] = c;
        }
        if (!double.TryParse(kept, NumberStyles.Float, CultureInfo.InvariantCulture, out value) || !double.IsFinite(value))
            return false;
        if (Math.Abs(value) < 2.2250738585072014E-308)
            value = 0;
        return true;
    }

    /// <summary>The length of an error value's text at a place, 0 where there is none.</summary>
    int ErrorLength(int position, out CellError error)
    {
        if (syntax.Culture is { } culture)
            return culture.Language.ErrorAt(text.AsSpan(position), out error);
        error = default;
        var best = 0;
        foreach (var candidate in CellErrors.All)
        {
            var name = candidate.Text();
            if (name.Length > best && position + name.Length <= text.Length && syntax.Same(text.AsSpan(position, name.Length), name))
                (best, error) = (name.Length, candidate);
        }
        return best;
    }

    /// <summary>An error value, in an array constant without anything behind it: the point there may be the separator ({#RIF!.1} in Italian).</summary>
    ErrorNode ErrorValue(bool alone = false)
    {
        var start = at;
        var length = ErrorLength(at, out var error);
        if (length == 0)
            throw Error("Unknown error value");
        at += length;
        var named = at;
        // A reference whose sheet is gone reads #REF!A1: the rest belongs to the lost reference.
        if (error == CellError.Reference && !alone)
        {
            while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '$' or '_' or '.' || text[at] == ':' && at + 1 < text.Length && (char.IsLetterOrDigit(text[at + 1]) || text[at + 1] == '$')))
                at++;
        }
        return new ErrorNode(error, syntax.Culture == null ? text[start..at] : error.Text() + text[named..at]);
    }

    ArrayNode Array()
    {
        at++;
        var items = new List<CellValue>();
        var texts = new List<string>();
        var (rows, columns, inRow) = (1, -1, 0);
        while (true)
        {
            Whitespace();
            var start = at;
            if (at >= text.Length)
                throw Error("An array constant has no closing brace");
            var c = text[at];
            CellValue value;
            // The item as the file writes it, where a culture's syntax writes it otherwise.
            string? written = null;
            if (c == '"')
                value = Text().Value;
            else if (c == '#')
            {
                var error = ErrorValue(alone: true);
                (value, written) = (error.Value, error.Text);
            }
            else if (c is '-' or '+' || char.IsAsciiDigit(c) || c == syntax.Decimal)
            {
                var negative = c == '-';
                if (c is '-' or '+')
                    at++;
                var number = Number();
                value = negative ? -number.Value : number.Value;
                written = c is '-' or '+' ? c + number.Text : number.Text;
            }
            else if (char.IsLetter(c))
            {
                while (at < text.Length && char.IsLetter(text[at]))
                    at++;
                var word = text.AsSpan(start, at - start);
                if (syntax.Same(word, syntax.Culture?.TrueText ?? "TRUE"))
                    (value, written) = (true, "TRUE");
                else if (syntax.Same(word, syntax.Culture?.FalseText ?? "FALSE"))
                    (value, written) = (false, "FALSE");
                else
                    throw Error($"'{word}' cannot stand in an array constant");
            }
            else
                throw Error($"Unexpected '{c}' in an array constant");
            items.Add(value);
            texts.Add(syntax.Culture != null && written != null ? written : text[start..at]);
            inRow++;
            Whitespace();
            if (at >= text.Length)
                throw Error("An array constant has no closing brace");
            c = text[at++];
            if (c == syntax.ArrayColumn)
                continue;
            if (columns < 0)
                columns = inRow;
            else if (columns != inRow)
                throw Error("The rows of an array constant differ in length");
            if (c == '}')
                return new ArrayNode(rows, columns, [.. items], [.. texts]);
            if (c != syntax.ArrayRow)
                throw Error($"Unexpected '{c}' in an array constant");
            rows++;
            inRow = 0;
        }
    }

    /// <summary>
    /// A function's arguments up to its closing parenthesis; the whitespace before that, and the whitespace between an
    /// argument and the comma after it where there is some (rare, kept so the formula reads as it was written).
    /// </summary>
    Node[] Arguments(out string close, out string[]? gaps)
    {
        var arguments = new List<Node>();
        List<string>? between = null;
        while (true)
        {
            var mark = at;
            var space = Whitespace();
            if (at >= text.Length)
                throw Unclosed("A function has no closing parenthesis");
            var c = text[at];
            if (c == ')' && arguments.Count == 0)
            {
                at++;
                (close, gaps) = (space, null);
                return [];
            }
            if (c == syntax.Argument || c == ')')
                arguments.Add(new MissingNode { Space = space });
            else
            {
                at = mark;
                arguments.Add(Expression(0, union: false));
            }
            var before = Whitespace();
            if (at >= text.Length)
                throw Unclosed("A function has no closing parenthesis");
            c = text[at];
            if (c == ')')
            {
                at++;
                (close, gaps) = (before, between?.ToArray());
                return [.. arguments];
            }
            if (c != syntax.Argument)
                throw Error($"Unexpected '{c}'");
            at++;
            if (before.Length > 0)
            {
                between ??= [];
                while (between.Count < arguments.Count - 1)
                    between.Add("");
                between.Add(before);
            }
            else
                between?.Add("");
        }
    }

    /// <summary>
    /// Whether a text can name something (a name, a table): a letter, an underscore or a backslash first, then letters,
    /// digits, points, underscores, backslashes and question marks, 255 at most; no reference to a cell in either
    /// notation (A1, R1C1, R, C).
    /// </summary>
    public static bool IsName(string text)
    {
        if (text.Length is 0 or > 255 || !IsNameStart(text[0]))
            return false;
        foreach (var c in text)
        {
            if (!IsNameChar(c))
                return false;
        }
        if (CellRef.TryParse(text, out _))
            return false;
        // R, C, R1, C5, RC, R1C1: references where rows and columns are counted.
        var i = 0;
        if (text[i] is 'R' or 'r')
        {
            i++;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
                i++;
        }
        if (i < text.Length && text[i] is 'C' or 'c')
        {
            i++;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
                i++;
        }
        return i < text.Length;
    }

    static bool IsNameStart(char c) => char.IsLetter(c) || c is '_' or '\\';
    // The middle dots of Japanese words are letters to Excel.
    static bool IsNameChar(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?' or '\u30FB' or '\uFF65';

    /// <summary>A cell reference at a place: the place behind it, or -1.</summary>
    int CellAt(int position, out int cellRow, out int cellColumn, out bool rowAbsolute, out bool columnAbsolute, bool points = true)
    {
        (cellRow, cellColumn, rowAbsolute, columnAbsolute) = (0, 0, false, false);
        var i = position;
        if (i < text.Length && text[i] == '$')
        {
            columnAbsolute = true;
            i++;
        }
        var letters = i;
        var number = 0;
        while (i < text.Length && char.IsAsciiLetter(text[i]) && i - letters < 4)
        {
            number = number * 26 + ((text[i] | 0x20) - 'a' + 1);
            i++;
        }
        if (i == letters || i - letters > 3 || number > Grid.Columns)
            return -1;
        cellColumn = number - 1;
        if (i < text.Length && text[i] == '$')
        {
            rowAbsolute = true;
            i++;
        }
        var digits = i;
        long line = 0;
        while (i < text.Length && char.IsAsciiDigit(text[i]) && i - digits < 8)
        {
            line = line * 10 + (text[i] - '0');
            i++;
        }
        if (i == digits || text[digits] == '0' || line > Grid.Rows)
            return -1;
        cellRow = (int)line - 1;
        // What goes on as a name is a name: A1B, LOG10(, Q1.Sales in a file.
        if (i < text.Length && (GoesOn(i) && !(points && Points(i)) || text[i] is '(' or '!'))
            return -1;
        return i;
    }

    RefNode Cell(int cellRow, int cellColumn, bool rowAbsolute, bool columnAbsolute, SheetPrefix? sheet) => new()
    {
        Sheet = sheet, Kind = RefKind.Cell,
        Row1 = rowAbsolute ? cellRow : cellRow - row, Column1 = columnAbsolute ? cellColumn : cellColumn - column,
        RowAbsolute1 = rowAbsolute, ColumnAbsolute1 = columnAbsolute,
        Row2 = rowAbsolute ? cellRow : cellRow - row, Column2 = columnAbsolute ? cellColumn : cellColumn - column,
        RowAbsolute2 = rowAbsolute, ColumnAbsolute2 = columnAbsolute,
    };

    /// <summary>Whole columns at a place (A:C, $A:$C); null where there are none.</summary>
    RefNode? ColumnsAt(int position, SheetPrefix? sheet)
    {
        var i = position;
        if (!ColumnAt(ref i, out var first, out var firstAbsolute) || i >= text.Length || text[i] != ':')
            return null;
        i++;
        if (!ColumnAt(ref i, out var last, out var lastAbsolute))
            return null;
        // A field takes a dollar sign before the last column (measured: =$A:$A.Name is one, =A:A.Name a name after a colon).
        if (i < text.Length && ((lastAbsolute ? GoesOn(i) : IsNameChar(text[i])) || text[i] is '(' or '!' or '$'))
            return null;
        at = i;
        return new RefNode
        {
            Sheet = sheet, Kind = RefKind.Columns, RowAbsolute1 = true, RowAbsolute2 = true, Row1 = 0, Row2 = Grid.Rows - 1,
            Column1 = firstAbsolute ? first : first - column, ColumnAbsolute1 = firstAbsolute,
            Column2 = lastAbsolute ? last : last - column, ColumnAbsolute2 = lastAbsolute,
        };
    }

    bool ColumnAt(ref int i, out int index, out bool absolute)
    {
        (index, absolute) = (0, false);
        var start = i;
        if (i < text.Length && text[i] == '$')
        {
            absolute = true;
            i++;
        }
        var letters = i;
        var number = 0;
        while (i < text.Length && char.IsAsciiLetter(text[i]) && i - letters < 4)
        {
            number = number * 26 + ((text[i] | 0x20) - 'a' + 1);
            i++;
        }
        if (i == letters || i - letters > 3 || number > Grid.Columns)
        {
            i = start;
            return false;
        }
        index = number - 1;
        return true;
    }

    /// <summary>Whole rows at a place (1:3, $1:$3); null where there are none.</summary>
    RefNode? RowsAt(int position, SheetPrefix? sheet)
    {
        var i = position;
        if (!RowAt(ref i, out var first, out var firstAbsolute) || i >= text.Length || text[i] != ':')
            return null;
        i++;
        if (!RowAt(ref i, out var last, out var lastAbsolute))
            return null;
        if (i < text.Length && (GoesOn(i) || text[i] == syntax.Decimal && syntax.Decimal != syntax.Argument && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1])))
            return null;
        at = i;
        return new RefNode
        {
            Sheet = sheet, Kind = RefKind.Rows, ColumnAbsolute1 = true, ColumnAbsolute2 = true, Column1 = 0, Column2 = Grid.Columns - 1,
            Row1 = firstAbsolute ? first : first - row, RowAbsolute1 = firstAbsolute,
            Row2 = lastAbsolute ? last : last - row, RowAbsolute2 = lastAbsolute,
        };
    }

    bool RowAt(ref int i, out int index, out bool absolute)
    {
        (index, absolute) = (0, false);
        var start = i;
        if (i < text.Length && text[i] == '$')
        {
            absolute = true;
            i++;
        }
        var digits = i;
        long line = 0;
        while (i < text.Length && char.IsAsciiDigit(text[i]) && i - digits < 8)
        {
            line = line * 10 + (text[i] - '0');
            i++;
        }
        if (i == digits || text[digits] == '0' || line > Grid.Rows)
        {
            i = start;
            return false;
        }
        index = (int)line - 1;
        return true;
    }

    /// <summary>What begins with a letter or a dollar sign: a cell, columns, a sheet before its exclamation mark, a function, a table, TRUE or FALSE, a name.</summary>
    Node Word()
    {
        if (!(cellNames && CellAt(at, out _, out _, out var fixedRow, out var fixedColumn) >= 0 && !fixedRow && !fixedColumn) && After(null) is { } reference)
            return reference;
        if (text[at] == '$')
            return (Node?)RowsAt(at, null) ?? FixedName() ?? throw Error("'$' is not followed by a reference");
        var start = at;
        while (at < text.Length && IsNameChar(text[at]))
            at++;
        var word = text[start..at];
        if (at < text.Length)
        {
            switch (text[at])
            {
                case '!':
                    at++;
                    var single = new SheetPrefix(word, null, word, null);
                    return After(single) ?? NameAfter(single);
                case ':':
                    // A range of sheets, Sheet1:Sheet3!A1.
                    var end = at + 1;
                    while (end < text.Length && IsNameChar(text[end]))
                        end++;
                    if (end > at + 1 && end < text.Length && text[end] == '!')
                    {
                        var last = text[(at + 1)..end];
                        at = end + 1;
                        var prefix = new SheetPrefix(text[start..end], null, word, last);
                        return After(prefix) ?? NameAfter(prefix);
                    }
                    break;
                case '(':
                    at++;
                    var arguments = Arguments(out var close, out var gaps);
                    var called = Called(word);
                    cellGiven |= !cellNames && GivesCell(called, arguments);
                    return new FunctionNode(called, arguments, close) { Gaps = gaps };
                case '[' when EndsBeforeField(word):
                    at--;
                    return new NameNode(null, word[..^1]);
                case '[':
                    return new TableRefNode(word, Specifier(Brackets()));
            }
        }
        if (syntax.Same(word, syntax.Culture?.TrueText ?? "TRUE"))
            return new LogicalNode(true, syntax.Culture == null ? word : "TRUE");
        if (syntax.Same(word, syntax.Culture?.FalseText ?? "FALSE"))
            return new LogicalNode(false, syntax.Culture == null ? word : "FALSE");
        return new NameNode(null, word);
    }

    /// <summary>Whether LET or LAMBDA gives a name that is a cell's: LET(x1,1,x1+1), LAMBDA([x1],1).</summary>
    static bool GivesCell(string function, Node[] arguments)
    {
        var step = function.EndsWith("LET", StringComparison.OrdinalIgnoreCase) ? 2 : function.EndsWith("LAMBDA", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        if (step == 0 || Calc.Functions.Plain(function).Length != (step == 2 ? 3 : 6))
            return false;
        for (var i = 0; i < arguments.Length - 1; i += step)
        {
            if (arguments[i] is RefNode { Sheet: null, Kind: RefKind.Cell, RowAbsolute1: false, ColumnAbsolute1: false }
                || arguments[i] is TableRefNode { Table: null or "", Specifier: ['[', .. var inner, ']'] } && CellRef.TryParse(inner, out _))
                return true;
        }
        return false;
    }

    /// <summary>A reference at the current place, as it stands alone or after a sheet's exclamation mark: a cell, an area, columns, rows; null for anything else.</summary>
    Node? After(SheetPrefix? sheet)
    {
        var end = CellAt(at, out var cellRow, out var cellColumn, out var rowAbsolute, out var columnAbsolute);
        if (end >= 0)
        {
            at = end;
            var cell = Cell(cellRow, cellColumn, rowAbsolute, columnAbsolute, sheet);
            // After a sheet the area belongs to it as a whole: Sheet1!A1:B2.
            var join = at < text.Length && text[at] == ':' ? 1 : sheet != null && Points(at) ? 2 : 0;
            if (sheet != null && join > 0)
            {
                var second = CellAt(at + join, out var lastRow, out var lastColumn, out var lastRowAbsolute, out var lastColumnAbsolute);
                if (second >= 0)
                {
                    at = second;
                    cell.Kind = RefKind.Area;
                    (cell.Row2, cell.Column2) = (lastRowAbsolute ? lastRow : lastRow - row, lastColumnAbsolute ? lastColumn : lastColumn - column);
                    (cell.RowAbsolute2, cell.ColumnAbsolute2) = (lastRowAbsolute, lastColumnAbsolute);
                    return cell;
                }
            }
            return cell;
        }
        if (ColumnsAt(at, sheet) is { } columns)
            return columns;
        if (sheet != null && RowsAt(at, sheet) is { } rows)
            return rows;
        return null;
    }

    /// <summary>What a sheet's exclamation mark is followed by where it is no cell: a name, or the error of a lost reference.</summary>
    Node NameAfter(SheetPrefix sheet)
    {
        if (at < text.Length && text[at] == '#')
        {
            var lost = ErrorValue();
            return new ErrorNode(lost.Value, sheet.Text + "!" + lost.Text);
        }
        var start = at;
        if (at < text.Length && text[at] == '\'' && QuotedName(out var end) is { } between)
        {
            at = end;
            return Between(sheet, between);
        }
        if (at < text.Length && IsNameStart(text[at]))
        {
            while (at < text.Length && IsNameChar(text[at]))
                at++;
        }
        if (at == start)
            throw Error("A sheet's name is followed by no reference");
        var name = text[start..at];
        if (at < text.Length && text[at] == '(')
        {
            // A function of a sheet's or another workbook's: a name that holds a LAMBDA, or a macro.
            at++;
            var arguments = Arguments(out var close, out var gaps);
            return new FunctionNode(sheet.Text + "!" + name, arguments, close) { Gaps = gaps };
        }
        // A table of another workbook: [1]!Sales[Amount].
        if (at < text.Length && text[at] == '[')
            return new TableRefNode(sheet.Text + "!" + name, Specifier(Brackets()));
        return new NameNode(sheet, name);
    }

    /// <summary>
    /// A name between apostrophes at the current place of a typed formula, and where it ends: one that would be a cell
    /// without them, or rows or columns by their numbers in the culture's letters (measured: a name z is shown as ='z' in
    /// German, what is left of a cell beside a name of LET's that is one too, as =LET(x1;1;x1+'A1')); null for others.
    /// </summary>
    string? QuotedName(out int end)
    {
        end = text.IndexOf('\'', at + 1) + 1;
        return syntax.Culture is { } culture && end > at + 2 && (end == text.Length || text[end] is not ('\'' or '!'))
               && text[(at + 1)..(end - 1)] is var name && culture.NeedsQuotes(name) ? name : null;
    }

    /// <summary>A name that stood between apostrophes, or a call of the LAMBDA it holds.</summary>
    Node Between(SheetPrefix? sheet, string name)
    {
        if (at >= text.Length || text[at] != '(')
            return new NameNode(sheet, name) { Quoted = true };
        at++;
        var arguments = Arguments(out var close, out var gaps);
        return new FunctionNode(sheet == null ? name : sheet.Text + "!" + name, arguments, close) { Gaps = gaps };
    }

    /// <summary>A sheet's name between quotes, with the reference after its exclamation mark; or a name that needs them.</summary>
    Node Quoted()
    {
        if (QuotedName(out var end) is { } between)
        {
            at = end;
            return Between(null, between);
        }
        var start = at++;
        var name = new StringBuilder();
        while (true)
        {
            var quote = text.IndexOf('\'', at);
            if (quote < 0)
                throw Error("A sheet's name has no closing quote");
            name.Append(text, at, quote - at);
            at = quote + 1;
            if (at < text.Length && text[at] == '\'')
            {
                name.Append('\'');
                at++;
                continue;
            }
            break;
        }
        var written = text[start..at];
        if (at >= text.Length || text[at] != '!')
            throw Error("A quoted name is followed by no exclamation mark");
        at++;
        var prefix = Prefix(written, name.ToString());
        return After(prefix) ?? NameAfter(prefix);
    }

    /// <summary>The parts of what stands before an exclamation mark, without its quotes: a workbook between brackets, a sheet or two.</summary>
    static SheetPrefix Prefix(string written, string name)
    {
        string? book = null;
        var close = name.LastIndexOf(']');
        if (close >= 0 && name.IndexOf('[') is >= 0 and var open && open < close)
        {
            // The workbook, with the path before it where one is written.
            book = name[..open] + name[(open + 1)..close];
            name = name[(close + 1)..];
        }
        var colon = name.IndexOf(':');
        return colon > 0
            ? new SheetPrefix(written, book, name[..colon], name[(colon + 1)..])
            : new SheetPrefix(written, book, name.Length > 0 ? name : null, null);
    }

    /// <summary>The parts of what is written before the exclamation mark of a function's name or of a lost reference, with its quotes.</summary>
    public static SheetPrefix PrefixOf(string written) =>
        Prefix(written, written.Length > 1 && written[0] == '\'' && written[^1] == '\'' ? written[1..^1].Replace("''", "'") : written);

    /// <summary>The brackets at the current place with all they hold, nested ones too; an apostrophe makes the next character an ordinary one.</summary>
    string Brackets()
    {
        var start = at;
        var depth = 0;
        while (at < text.Length)
        {
            var c = text[at++];
            if (c == '\'' && at < text.Length)
                at++;
            else if (c == '[')
                depth++;
            else if (c == ']' && --depth == 0)
                return text[start..at];
        }
        throw Error("A bracket is not closed");
    }

    /// <summary>What begins with a bracket: another workbook before a sheet's name ([1]Sheet1!A1, [1]!Name), or a reference into the table the formula stands in ([@Amount]).</summary>
    Node Bracket()
    {
        var start = at;
        var close = text.IndexOf(']', at);
        if (close > at && text.AsSpan(at + 1, close - at - 1).IndexOfAny("['#@") < 0)
        {
            // A sheet's name after the bracket and an exclamation mark after that make it a workbook.
            var end = close + 1;
            while (end < text.Length && IsNameChar(text[end]))
                end++;
            if (end < text.Length && text[end] == ':')
            {
                var second = end + 1;
                while (second < text.Length && IsNameChar(text[second]))
                    second++;
                if (second > end + 1 && second < text.Length && text[second] == '!')
                    end = second;
            }
            if (end < text.Length && text[end] == '!')
            {
                var written = text[start..end];
                at = end + 1;
                var prefix = Prefix(written, written);
                return After(prefix) ?? NameAfter(prefix);
            }
        }
        return new TableRefNode(null, Specifier(Brackets()));
    }

    /// <summary>
    /// What a reference into a table holds between its brackets as the file writes it, where the formula is typed:
    /// the culture's words for the table's parts in English, its separator between the items a comma, and the at sign
    /// of the formula's own row the item files write for it ([@Amount] is [[#This Row],[Amount]]). The names of
    /// columns stay as they are written.
    /// </summary>
    string Specifier(string written)
    {
        if (syntax.Culture is not { } local || written.Length < 2)
            return written;
        var inner = written.AsSpan(1, written.Length - 2);
        var result = new StringBuilder(written.Length + 16).Append('[');
        if (!StructuredReference.Opens(inner))
        {
            // One item without brackets of its own: the at sign with or without a column, a part's word, a column's name.
            var trimmed = inner.TrimStart(' ');
            if (trimmed.Length > 0 && trimmed[0] == '@')
            {
                var column = trimmed[1..].Trim(' ');
                return column.Length == 0 ? "[#This Row]" : result.Append("[#This Row],[").Append(column).Append("]]").ToString();
            }
            // A column's name with a comma, the file's separator, has brackets of its own there: Odd[ x,y ] is Odd[ [x,y] ].
            var name = inner.Trim(' ');
            if (name.IndexOf(',') >= 0 && Word(inner, local) == inner.ToString())
            {
                var before = inner.Length - inner.TrimStart(' ').Length;
                return result.Append(' ', before).Append('[').Append(name).Append(']').Append(' ', inner.Length - before - name.Length).Append(']').ToString();
            }
            return result.Append(Word(inner, local)).Append(']').ToString();
        }
        for (var i = 0; i < inner.Length;)
        {
            var c = inner[i];
            if (c == '[')
            {
                var start = ++i;
                while (i < inner.Length && inner[i] != ']')
                    i += inner[i] == '\'' ? 2 : 1;
                i = Math.Min(i, inner.Length);
                result.Append('[').Append(Word(inner[start..i], local)).Append(']');
                i++;
            }
            else if (c == '@')
            {
                result.Append("[#This Row],");
                i++;
                while (i < inner.Length && inner[i] == ' ')
                    i++;
            }
            else
            {
                result.Append(c == local.ListSeparator ? ',' : c);
                i++;
            }
        }
        return result.Append(']').ToString();

        // A part's word in English; a column's name as it is.
        static string Word(ReadOnlySpan<char> item, Culture local) => local.Language.TablePart(item.Trim(' ')) ?? item.ToString();
    }
}
