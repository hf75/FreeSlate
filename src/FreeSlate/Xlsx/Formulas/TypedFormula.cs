using System.Globalization;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// A formula as a user types it into a cell: in the culture's language (in German =SUMME(A1:A3;1,5)), with an at sign
/// where one value is wanted of several and a hash after a cell whose spilled range is meant, parentheses left open
/// at its end. Excel keeps it in the file's notation: functions by their English names, the newer ones with the
/// prefixes files give them, the names LET and LAMBDA give with theirs, a function named without parentheses (where
/// a function is given to another) with its own, the at sign and the hash as the functions files write for them
/// (SINGLE, ANCHORARRAY). Numbers it writes as Excel shows them (=1,0 is =1, =1E3 is =1000), without a plus sign right
/// before them; sheets by the names they have. All of it measured from the files Excel saves (XlsxCheck prefixes,
/// entries).
/// </summary>
static class TypedFormula
{
    /// <summary>
    /// Reads a typed formula, with or without the equals sign in front. A function's parentheses left open at its end
    /// are closed, as Excel closes them where a user types the formula; not where it reads one from a file.
    /// </summary>
    /// <param name="byNumbers">Whether the formula names its cells by numbers (R1C1, in the culture's letters).</param>
    /// <exception cref="FormulaException">The text is no formula.</exception>
    public static ParsedFormula Read(string text, int row, int column, Culture culture, bool close = true, bool byNumbers = false, bool lotus = false)
    {
        var syntax = Syntax.Typed(culture, byNumbers, lotus);
        for (var added = 0; ; added++)
        {
            try
            {
                return FormulaParser.Parse(text, row, column, syntax);
            }
            catch (FormulaException e) when (close && e.Unclosed && added < 64)
            {
                text += ")";
            }
        }
    }

    /// <summary>
    /// The parts of a typed formula as a file keeps them, with the at signs a choice keeps, by their order in the
    /// text (a formula of the older kind takes one value of several where it stands without one); how many there are.
    /// A name that is defined (a defined name, a table) is that, even where a function has it. A range of sheets is
    /// written in the order the workbook has them (Sheet3:Sheet1!A1 is Sheet1:Sheet3!A1), where <paramref name="place"/>
    /// tells a sheet's place. A reference into a table names the table, that of the cell where it is typed without one
    /// ([@Qty]), and table and columns with their own capitals; a table typed alone stands for its data (Sales[]).
    /// A name Excel shows between apostrophes, because it would be rows or columns by their numbers in the culture's
    /// letters, it takes neither with them nor without (measured: a German Excel shows =z*2, given in English, as ='z'*2
    /// and refuses that where it is typed). Here one that is defined is taken: no workbook of a German Excel defines a
    /// name z, and it opens none that does, but one of an English Excel may.
    /// </summary>
    /// <param name="defined">Whether the workbook has a name or a table of that name, or the sheet of a name a name of its own.</param>
    /// <param name="table">A table by its name.</param>
    /// <param name="own">The table the cell lies in.</param>
    /// <param name="column">The column of the cell the formula was read for.</param>
    /// <exception cref="FormulaException">A number is beyond what Excel keeps, or Excel does not take the formula (see <see cref="TypedRules"/>).</exception>
    public static ParsedFormula ForFile(ParsedFormula typed, Culture culture, Func<int, bool> kept, Func<string, string?, bool> defined, out int signs,
        Func<string, string?>? sheet = null, Func<string, string>? spelled = null, Func<string, int>? place = null, Func<string, Table?>? table = null, Func<Table?>? own = null, bool macros = false, int column = 0)
    {
        TypedRules.Check(typed.Root, macros);
        var rewriter = new Rewriter(culture, kept, defined, sheet ?? (_ => null), spelled ?? (name => name), place ?? (_ => 0), table ?? (_ => null), own ?? (() => null), table != null, column);
        var root = rewriter.Node(typed.Root);
        signs = rewriter.Signs;
        return new ParsedFormula(root, typed.Trailing);
    }

    /// <summary>
    /// A function's name as files write it: one of Excel's in capitals, the newer ones with the prefix that tells
    /// older versions they do not know it; any other name as it is.
    /// </summary>
    public static string Stored(string name)
    {
        // One the engine leaves to the host (WEBSERVICE) has its prefix all the same.
        if (Functions.Find(name) is not { } known || known.Is(FunctionFlags.Foreign))
            return Newer.Contains(name) ? "_xlfn." + name.ToUpperInvariant() : name;
        return Sheets.Contains(known.Name) ? "_xlfn._xlws." + known.Name : Newer.Contains(known.Name) ? "_xlfn." + known.Name : known.Name;
    }

    /// <summary>
    /// Whether a formula of the file's notation has a name for what are rows and columns by numbers to Excel (R1C1, RC,
    /// R[1]), besides those LET and LAMBDA give.
    /// </summary>
    public static bool NamesNumbers(ParsedFormula formula)
    {
        try
        {
            new Rewriter(Culture.EnUS, _ => true, (_, _) => false, _ => null, given => given, _ => 0, _ => null, () => null, false, 0).Node(formula.Root);
            return false;
        }
        catch (FormulaException e)
        {
            return e.ByNumbers;
        }
    }

    /// <summary>
    /// A formula given in the grammar of files, with the prefixes files give the newer functions, the names of LET and
    /// LAMBDA and the functions named alone where they were left out: STDEV.S(A1:A9) is _xlfn.STDEV.S(A1:A9) there,
    /// GROUPBY(A2:A9,B2:B9,SUM) is _xlfn.GROUPBY(A2:A9,B2:B9,_xleta.SUM), and Excel takes the bare names for somebody else's.
    /// </summary>
    /// <param name="defined">Whether the workbook has something of a name, which means that then and no function.</param>
    /// <param name="anywhere">
    /// Whether a function named alone is one wherever it stands, as where Excel reads a formula typed (TYPE(SUM)); without it only
    /// where a function is wanted, since a program may define the names of its formulas (Rate, Price, Year) after them.
    /// </param>
    /// <exception cref="FormatException">Beside the names of LET and LAMBDA stands one that is rows or columns by their numbers.</exception>
    public static string Prefixed(string text, int row = 0, int column = 0, Func<string, bool>? defined = null, bool anywhere = false)
    {
        System.Text.StringBuilder? made = null;
        var (kept, named) = (0, false);
        for (var at = 0; at < text.Length;)
        {
            var c = text[at];
            if (c is '"' or '\'')
            {
                // A text, or the name of a sheet in quotes.
                at = text.IndexOf(c, at + 1) is > 0 and var end ? end + 1 : text.Length;
                continue;
            }
            if (!char.IsLetter(c) && c is not ('_' or '\\'))
            {
                at++;
                continue;
            }
            var start = at;
            while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '.' or '\\' or '?'))
                at++;
            if (start > 0 && text[start - 1] is '!' or '[' or '#' or '@')
                continue;
            var name = text.AsSpan(start, at - start);
            if (at == text.Length || text[at] != '(')
            {
                named |= !named && Functions.Find(name.ToString()) != null && defined?.Invoke(name.ToString()) != true;
                continue;
            }
            named |= name.EndsWith("LET", StringComparison.OrdinalIgnoreCase) || name.EndsWith("LAMBDA", StringComparison.OrdinalIgnoreCase);
            var prefix = Later.Contains(name) ? "_xlfn." : LaterSheets.Contains(name) ? "_xlfn._xlws." : null;
            if (prefix == null)
                continue;
            (made ??= new System.Text.StringBuilder(text.Length + 12)).Append(text, kept, start - kept).Append(prefix);
            kept = start;
        }
        // Names get their prefixes wherever they stand: the formula has to be read for that.
        if (named && FormulaParser.TryParse(text, row, column) is { } parsed)
        {
            var rewriter = new Rewriter(Culture.EnUS, _ => true, (name, _) => defined?.Invoke(name) == true, _ => null, given => given, _ => 0, _ => null, () => null, false, column) { Anywhere = anywhere };
            try
            {
                var root = rewriter.Node(parsed.Root);
                if (rewriter.Completed)
                    return FormulaWriter.Write(new ParsedFormula(root, parsed.Trailing), row, column);
            }
            catch (FormulaException e)
            {
                throw new FormatException(e.Message, e);
            }
        }
        return made == null ? text : made.Append(text, kept, text.Length - kept).ToString();
    }

    /// <summary>Which argument of a function is a function itself (MAP's last), by its name without a prefix; -1 for none.</summary>
    static int Applied(string function, int arguments) => function.ToUpperInvariant() switch
    {
        "BYCOL" or "BYROW" => 1,
        "GROUPBY" or "MAKEARRAY" or "REDUCE" or "SCAN" => 2,
        "PIVOTBY" => 3,
        "MAP" => arguments - 1,
        _ => -1,
    };

    /// <summary>The prefix files write before the names LET and LAMBDA give.</summary>
    const string Parameter = "_xlpm.";

    /// <summary>The prefix files write before a parameter of LAMBDA that may be left out, typed in brackets ([b]).</summary>
    const string Optional = "_xlop.";

    /// <summary>The prefix files write before a function named without parentheses, given to another (MAP(A1:A3,_xleta.ABS)).</summary>
    const string Eta = "_xleta.";

    sealed class Rewriter(Culture culture, Func<int, bool> kept, Func<string, string?, bool> defined, Func<string, string?> sheet, Func<string, string> spelled, Func<string, int> place, Func<string, Table?> table, Func<Table?> own, bool checks, int column)
    {
        /// <summary>The names LET and LAMBDA give, where the part being rewritten stands, innermost last.</summary>
        readonly List<string> given = [];

        /// <summary>The at signs met so far.</summary>
        public int Signs;

        /// <summary>Whether a function named alone is one wherever it stands, not only where a function is wanted.</summary>
        public bool Anywhere = true;

        /// <summary>Whether a name got a prefix it had not.</summary>
        public bool Completed;

        /// <summary>Whether a function is wanted where the part being rewritten stands (GROUPBY(A1:A9,B1:B9,HSTACK(SUM,MAX))).</summary>
        bool wanted;

        public Node Node(Node node)
        {
            switch (node)
            {
                case UnaryNode { Op: '@' } single:
                    {
                        var keep = kept(Signs++);
                        var operand = Node(single.Operand);
                        if (keep)
                            return new FunctionNode("_xlfn.SINGLE", [operand], "") { Space = single.Space };
                        operand.Space = single.Space + operand.Space;
                        return operand;
                    }
                case UnaryNode { Op: '+', Operand: NumberNode { Space: "" } after } plus:
                    {
                        // A plus sign right before a number Excel leaves out (=+5 is =5, =+ 5 stays).
                        var number = Node(after);
                        number.Space = plus.Space;
                        return number;
                    }
                case UnaryNode { Op: '-', Operand: NumberNode { Space: "", Value: 0 } zero } minus when Kept(zero.Text):
                    // A minus right before a number makes a negative number of it, which for a zero is the zero (=-0 is =0).
                    return new NumberNode(0, "0") { Space = minus.Space };
                case UnaryNode unary:
                    return new UnaryNode(unary.Op, Node(unary.Operand)) { Space = unary.Space };
                case NumberNode number:
                    if (!Kept(number.Text))
                        throw new FormulaException($"'{number.Text}' is beyond the numbers Excel keeps", 0);
                    return new NumberNode(number.Value, Culture.EnUS.General(number.Value, 21)) { Space = number.Space };
                case ArrayNode array:
                    {
                        var texts = (string[])array.Texts.Clone();
                        for (var i = 0; i < texts.Length; i++)
                        {
                            if (array.Items[i].Kind != ValueKind.Number)
                                continue;
                            if (!Kept(texts[i]))
                                throw new FormulaException($"'{texts[i]}' is beyond the numbers Excel keeps", 0);
                            texts[i] = Culture.EnUS.General(array.Items[i].Number, 21);
                        }
                        return new ArrayNode(array.Rows, array.Columns, array.Items, texts) { Space = array.Space };
                    }
                case RefNode { Sheet: { Book: null } prefix } reference when Named(prefix) is { } named:
                    return new RefNode
                    {
                        Sheet = named, Kind = reference.Kind, Row1 = reference.Row1, Column1 = reference.Column1, Row2 = reference.Row2,
                        Column2 = reference.Column2, RowAbsolute1 = reference.RowAbsolute1, ColumnAbsolute1 = reference.ColumnAbsolute1,
                        RowAbsolute2 = reference.RowAbsolute2, ColumnAbsolute2 = reference.ColumnAbsolute2, Space = reference.Space,
                    };
                case RefNode { Sheet: null, Kind: RefKind.Columns, ColumnAbsolute1: false, ColumnAbsolute2: false } columns
                    when given.Count > 0 && Letters(columns.Column1) is var one && Given(one):
                    // Columns of which the first is a name LET or LAMBDA gave are two names around a colon (measured:
                    // LET(a,A1,b,B2,ROWS(a:b)) is 2, LET(a,A1,ROWS(a:b)) #NAME?, LET(b,B2,ROWS(a:b)) and LET(a,A1,b,B2,ROWS($a:b)) 1048576).
                    Completed = true;
                    return new BinaryNode(BinaryOp.Range, Node(new NameNode(null, one) { Space = columns.Space }), Node(new NameNode(null, Letters(columns.Column2))), "");
                case PostfixNode { Op: '#' } spilled:
                    return new FunctionNode("_xlfn.ANCHORARRAY", [Node(spilled.Operand)], "") { Space = spilled.Space };
                case PostfixNode postfix:
                    return new PostfixNode(Node(postfix.Operand), postfix.Op, postfix.OpSpace) { Space = postfix.Space };
                case BinaryNode binary:
                    {
                        // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                        var chain = new Stack<BinaryNode>();
                        Node first = binary;
                        while (first is BinaryNode link)
                        {
                            chain.Push(link);
                            first = link.Left;
                        }
                        var left = Node(first);
                        while (chain.TryPop(out var link))
                        {
                            // Behind a colon the reader puts a name of a column's letters between parentheses, but only one
                            // the workbook has keeps them, and not beside a name the formula gives itself (measured:
                            // Total:abc is Total:(abc) with a name abc and stays Total:abc without one, as do LET(xfe,A1,SUM(xfe:abc))
                            // and LET(xfe,A1,xfd,B2,SUM(xfe:xfd)); parentheses somebody typed all stay).
                            var right = Node(link.Right is ParenNode { Added: true, Inner: NameNode letters } && (Given(letters.Name) || !defined(letters.Name, null) || link.Left is NameNode { Sheet: null } own && Given(own.Name))
                                ? letters : link.Right);
                            var opSpace = link.OpSpace;
                            // Two cells joined by the colon are one range to Excel, which keeps no whitespace around the
                            // colon there (measured: =A1 :A3 and =SUM(A1: A3) are =A1:A3 and =SUM(A1:A3)).
                            if (link.Op == BinaryOp.Range && left is RefNode { Kind: RefKind.Cell } && right is RefNode { Kind: RefKind.Cell, Sheet: null })
                                (opSpace, right.Space) = ("", "");
                            left = new BinaryNode(link.Op, left, right, opSpace) { Space = link.Space };
                        }
                        return left;
                    }
                case ParenNode paren:
                    return new ParenNode(Node(paren.Inner), paren.CloseSpace) { Space = paren.Space };
                case FunctionNode { Word: { } word } field when defined(word, null):
                    return Node(new NameNode(null, word) { Space = field.Space });
                case FunctionNode { Arguments: [NameNode { Sheet: null, Quoted: false } own, ..] } field when FormulaParser.FieldOf(field) != null && !Given(own.Name) && culture.IsByNumbers(own.Name) && !own.Name.AsSpan().ContainsAnyInRange('0', '9'):
                    // The formula's own row or column is a name before a field (measured: =RC.[Name] is ='RC'.[Name] and #FIELD!).
                    return field;
                case FunctionNode function:
                    return Function(function);
                case CallNode call:
                    return new CallNode(Node(call.Target), Arguments(call.Arguments, i => call.Arguments[i] is NameNode), call.CloseSpace) { Gaps = call.Gaps, Space = call.Space };
                case NameNode { Quoted: true, Sheet: not { Book: not null } } name when CellRef.TryParse(name.Name, out _) || !defined(name.Name, name.Sheet?.First):
                    throw Numbers(name.Name);
                case NameNode { Sheet: null, Quoted: false } name when Given(name.Name):
                    Completed |= !name.Name.StartsWith(Parameter, StringComparison.OrdinalIgnoreCase);
                    return new NameNode(null, Parameter + Declared(name.Name)) { Space = name.Space };
                case NameNode { Sheet: null } name when given.Count > 0 && !defined(name.Name, null) && FormulaParser.Fields(name, Given) is { } fields:
                    return Node(fields);
                case NameNode { Sheet: null } name when CellRef.TryParse(name.Name, out _):
                    // A cell beside a name of LET's that is one too: a name, with the prefix of Excel's own (measured).
                    return new NameNode(null, FormulaParser.CellPrefix + name.Name) { Space = name.Space };
                case NameNode { Quoted: false } name when culture.IsByNumbers(Unmarked(name.Name)):
                    throw Numbers(Unmarked(name.Name));
                case NameNode { Sheet: null } name when table(name.Name) is { } alone:
                    return new TableRefNode(alone.Name, "[]") { Space = name.Space };
                case TableRefNode reference:
                    return Reference(reference);
                case NameNode { Sheet: null, Quoted: false } name when (Anywhere || wanted) && !defined(name.Name, null) && FormulaParser.Called(name.Name, culture) is var called:
                    // A function by its name in the language; by its English one it is a name nobody has defined where the
                    // language has another (measured: =SUM in German is #NAME? and stays =SUM in English, =SUMME is the
                    // function). Excel writes such a name as it is, and reads it with the prefix as the same.
                    if (called.StartsWith("_xludf.", StringComparison.Ordinal))
                        return new NameNode(null, called) { Space = name.Space };
                    if (Functions.Find(called) is not { } real || real.Is(FunctionFlags.Foreign))
                        return node;
                    Completed = true;
                    return new NameNode(null, Eta + real.Name) { Space = name.Space };
                default:
                    return node;
            }
        }

        /// <summary>A reference into a table with the table's name, that of the cell's own where it was typed without one, table and columns spelled as they are.</summary>
        TableRefNode Reference(TableRefNode reference)
        {
            Table named;
            if (culture.IsByNumbers(reference.Table))
                throw Numbers(reference.Table!);
            if (string.IsNullOrEmpty(reference.Table))
                named = own() ?? throw new FormulaException($"'{reference.Specifier}' names a column of the cell's table, and the cell lies in none", 0);
            else if (table(reference.Table) is { } known)
                named = known;
            else if (!checks || reference.Table.AsSpan().IndexOfAny('!', '[') >= 0)
                return reference;
            else
                throw new FormulaException($"There is no table {reference.Table}", 0);
            var columns = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var column in named.Columns)
                columns[column.Name] = column.Name;
            if (StructuredReference.Parse(named.Name, reference.Specifier) is not { } parts || parts.FirstColumn is { } first && !columns.ContainsKey(first) || parts.LastColumn is { } last && !columns.ContainsKey(last))
                throw new FormulaException($"{named.Name} has no such column: {reference.Specifier}", 0);
            return new TableRefNode(named.Name, Editing.RangeTables.Specifier(reference.Specifier, columns) ?? reference.Specifier) { Space = reference.Space };
        }

        /// <summary>
        /// A prefix of sheets as Excel writes it anew: with the capitals the sheets have, in quotes where the names need
        /// them ('tabelle1'!A1 is Tabelle1!A1); null where it is written so, or names a sheet the workbook has not.
        /// </summary>
        SheetPrefix? Named(SheetPrefix prefix)
        {
            if (prefix.First == null || sheet(prefix.First) is not { } first)
                return null;
            var last = prefix.Last == null ? null : sheet(prefix.Last);
            if (prefix.Last != null && last == null)
                return null;
            if (last != null && place(first) > place(last))
                (first, last) = (last, first);
            string text;
            if (last == null)
                text = Culture.EnUS.SheetName(first);
            else
            {
                var plain = Culture.EnUS.SheetName(first) == first && Culture.EnUS.SheetName(last) == last;
                text = plain ? first + ":" + last : "'" + first.Replace("'", "''") + ":" + last.Replace("'", "''") + "'";
            }
            return text == prefix.Text && first == prefix.First && last == prefix.Last ? null : new SheetPrefix(text, null, first, last);
        }

        /// <summary>
        /// Whether a number as written is one Excel takes: its first digit from E-309 to E+307 (measured: =1E308,
        /// =9,9E-310 and =1E-400 are refused, =1,5E-309 and =100000000000E-320 are zero, as is all below the smallest
        /// number Excel keeps).
        /// </summary>
        static bool Kept(string written)
        {
            var e = written.AsSpan().IndexOfAny('E', 'e');
            var mantissa = e < 0 ? written.AsSpan() : written.AsSpan(0, e);
            var exponent = 0L;
            if (e >= 0 && !long.TryParse(written.AsSpan(e + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out exponent))
                return false;
            var point = mantissa.IndexOf('.');
            if (point < 0)
                point = mantissa.Length;
            var first = mantissa.IndexOfAnyInRange('1', '9');
            if (first < 0)
                return true;
            var power = first < point ? point - first - 1 : point - first;
            if (power + exponent is > 307 or < -309)
                return false;
            return double.TryParse(written, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && value != 0;
        }

        static FormulaException Numbers(string name) => new($"'{name}' is no name but rows or columns by their numbers", 0) { ByNumbers = true };

        Node Function(FunctionNode function)
        {
            // In A1 a row or column before parentheses is no function either (=R(1), =Z(1) and =Two!ZS(1) in German).
            var mark = function.Name.LastIndexOf('!');
            var bare = Unmarked(function.Name[(mark + 1)..]);
            if (function.Quoted ? !defined(bare, mark < 0 ? null : FormulaParser.PrefixOf(function.Name[..mark]).First) : culture.IsByNumbers(bare) && !Given(function.Name))
                throw Numbers(function.Name);
            var plain = Functions.Plain(function.Name);
            var arguments = function.Arguments;
            var before = given.Count;
            Node[] rewritten;
            if (plain.Equals("LET", StringComparison.OrdinalIgnoreCase))
            {
                // Names and their values by turns, each name known from its value on; the calculation last.
                rewritten = new Node[arguments.Length];
                for (var i = 0; i < arguments.Length; i++)
                {
                    if (i % 2 == 0 && i < arguments.Length - 1 && arguments[i] is NameNode { Sheet: null, Quoted: false } name)
                    {
                        rewritten[i] = Named(name);
                        given.Add(Bare(name.Name));
                    }
                    else
                        rewritten[i] = Node(arguments[i], i % 2 == 1 && (arguments[i] is NameNode || arguments[i] is FunctionNode { Name: { } chooses } && Functions.Plain(chooses).ToUpperInvariant() is "IF" or "IFS" or "CHOOSE" or "SWITCH"));
                }
            }
            else if (plain.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase))
            {
                // The parameters, then the calculation that knows them.
                rewritten = new Node[arguments.Length];
                for (var i = 0; i < arguments.Length - 1; i++)
                {
                    if (arguments[i] is NameNode { Sheet: null, Quoted: false } name)
                    {
                        rewritten[i] = Named(name);
                        given.Add(Bare(name.Name));
                    }
                    else if (arguments[i] is TableRefNode { Table: null or "" } optional && optional.Specifier is ['[', .. var inner, ']']
                             && inner.Length > 0 && inner.AsSpan().IndexOfAny(" []#@,") < 0)
                    {
                        // A parameter that may be left out: typed in brackets, written with a prefix of its own.
                        rewritten[i] = new NameNode(null, Optional + inner) { Space = optional.Space };
                        given.Add(inner);
                        Completed = true;
                    }
                    else
                        rewritten[i] = Node(arguments[i]);
                }
                if (arguments.Length > 0)
                    rewritten[^1] = Node(arguments[^1], false);
            }
            else
            {
                var (own, applied) = (Given(function.Name) || Functions.Find(plain) == null && defined(function.Name, null), Applied(plain, arguments.Length));
                rewritten = Arguments(arguments, i => wanted || i == applied || own && arguments[i] is NameNode);
                // A function named alone is nothing a range could stand for (measured: =DCOUNTA(Base,"Name",A1:A2) is
                // refused where nothing in the workbook is called Base).
                if (checks && Functions.Find(plain) is { } known && rewritten.Where((n, i) => known.Class(i) is 'F' or 'G' && n is NameNode name && name.Name.StartsWith(Eta, StringComparison.Ordinal)).Any())
                    throw new FormulaException("There's a problem with this formula.", 0);
            }
            given.RemoveRange(before, given.Count - before);
            // A name LET or LAMBDA gave, called as a function, is that name; one of no function of Excel's is written as
            // the workbook has it (a host's function as given, another as first typed).
            var called = Given(function.Name) ? Parameter + Declared(function.Name)
                : Functions.Find(plain) == null && !defined(function.Name, null) ? function.Name[..^Unmarked(function.Name).Length] + spelled(Unmarked(function.Name))
                : Stored(function.Name);
            return new FunctionNode(called, rewritten, function.CloseSpace) { Gaps = function.Gaps, Space = function.Space };
        }

        Node[] Arguments(Node[] arguments, Func<int, bool> functions)
        {
            var rewritten = new Node[arguments.Length];
            for (var i = 0; i < arguments.Length; i++)
                rewritten[i] = Node(arguments[i], functions(i));
            return rewritten;
        }

        /// <summary>Rewrites a part where a function is wanted, or none.</summary>
        Node Node(Node node, bool function)
        {
            var before = wanted;
            wanted = function;
            var made = Node(node);
            wanted = before;
            return made;
        }

        NameNode Named(NameNode name)
        {
            if (name.Name.StartsWith(Parameter, StringComparison.OrdinalIgnoreCase) || name.Name.StartsWith(Optional, StringComparison.OrdinalIgnoreCase))
                return new(null, name.Name) { Space = name.Space };
            Completed = true;
            return new(null, Parameter + Unmarked(name.Name)) { Space = name.Space };
        }

        /// <summary>The letters of a column written without a dollar sign.</summary>
        string Letters(int distance) => CellRef.ColumnName(RefNode.At(distance, false, column, Grid.Columns));

        static string Bare(string name) => name.StartsWith(Parameter, StringComparison.OrdinalIgnoreCase) || name.StartsWith(Optional, StringComparison.OrdinalIgnoreCase)
            ? name[Parameter.Length..] : Unmarked(name);

        /// <summary>A name without the prefix files write before one that reads as a cell in A1 or a logical value (_xlnm.A1, _xlnm.TRUE).</summary>
        static string Unmarked(string name) => FormulaWriter.CellName(name) ?? name;

        bool Given(string name)
        {
            name = Unmarked(name);
            foreach (var one in given)
            {
                if (one.Equals(name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        /// <summary>
        /// A name LET or LAMBDA gave, as it was given: Excel writes every use with the capitals of the name where it
        /// was given (measured: LAMBDA(a,[B],b) is shown as LAMBDA(a,[B],B)); the nearest one where names repeat.
        /// </summary>
        string Declared(string name)
        {
            name = Unmarked(name);
            for (var i = given.Count - 1; i >= 0; i--)
            {
                if (given[i].Equals(name, StringComparison.OrdinalIgnoreCase))
                    return given[i];
            }
            return name;
        }
    }

    // How files write the names of Excel's functions, measured (XlsxCheck prefixes): the ones that came after Excel 2007
    // with _xlfn., FILTER and SORT with _xlfn._xlws., every other one as it is.

    static readonly HashSet<string> Newer = new(StringComparer.OrdinalIgnoreCase)
    {
        "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV",
        "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL",
        "BYROW", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT",
        "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COPILOT", "COT",
        "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DETECTLANGUAGE", "DROP", "ENCODEURL", "ERF.PRECISE",
        "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FIELDVALUE",
        "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY",
        "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE",
        "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
        "IMPORTCSV", "IMPORTTEXT", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
        "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST",
        "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC",
        "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY",
        "POISSON.DIST", "PYTHON_STR", "PYTHON_TYPE", "PYTHON_TYPENAME", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE", "REGEXEXTRACT",
        "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SINGLE", "SKEW.P",
        "SORTBY", "STDEV.P", "STDEV.S", "STOCKHISTORY", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST",
        "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRANSLATE", "TRIMRANGE", "UNICHAR",
        "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST", "WRAPCOLS", "WRAPROWS",
        "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
    };

    static readonly HashSet<string> Sheets = new(StringComparer.OrdinalIgnoreCase) { "FILTER", "SORT", "PY" };

    static readonly HashSet<string>.AlternateLookup<ReadOnlySpan<char>> Later = Newer.GetAlternateLookup<ReadOnlySpan<char>>();
    static readonly HashSet<string>.AlternateLookup<ReadOnlySpan<char>> LaterSheets = Sheets.GetAlternateLookup<ReadOnlySpan<char>>();
}
