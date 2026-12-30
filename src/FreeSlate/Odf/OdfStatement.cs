using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

/// <summary>
/// A statement of SQL that asks a database: SELECT with all around it, in the dialects of HSQLDB 1.8 and Firebird 3, which LibreOffice Base keeps
/// its databases in, and with what LibreOffice adds to them (names in braces for functions, days and outer joins, queries in the place of tables).
/// </summary>
sealed partial class OdfStatement
{
    /// <summary>The most parts a statement may lie within each other: none written by a person comes near.</summary>
    const int MaxDepth = 200;

    static FormatException TooDeep() => new("The statement's parts lie too deep within each other.");

    /// <summary>Sees to it that there is room to go on: statements come from files, and one that uses up the stack would end the program.</summary>
    static void Room()
    {
        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
            throw TooDeep();
    }

    // ---------------------------------------------------------------- what a statement is made of

    abstract class Node;

    sealed class Constant(object? value, DatabaseType type, int digits = 0) : Node
    {
        public object? Value => value;
        public DatabaseType Type => type;
        public int Digits => digits;
    }

    /// <summary>A column by its name, behind that of its table if one is said; where it was found last is kept with it.</summary>
    sealed class Named(string? table, string name, bool quoted) : Node
    {
        public string? Table => table;
        public string Name => name;

        /// <summary>Whether it stands in quotation marks: names without them mean capitals.</summary>
        public bool Quoted => quoted;

        public Head? Head { get; set; }
        public int Depth { get; set; }
        public int Index { get; set; }
    }

    sealed class Parameter(string name) : Node
    {
        public string Name => name;
    }

    sealed class Signed(string sign, Node of) : Node
    {
        public string Sign => sign;
        public Node Of => of;
    }

    sealed class Pair(string sign, Node left, Node right) : Node
    {
        public string Sign => sign;
        public Node Left => left;
        public Node Right => right;
    }

    sealed class Call(string name, List<Node> arguments, bool distinct = false, string? word = null) : Node
    {
        public string Name => name;
        public List<Node> Arguments => arguments;
        public bool Distinct => distinct;

        /// <summary>A word among its arguments: the part of a day, the side to trim.</summary>
        public string? Word => word;

        public bool IsAggregate { get; } = name is "COUNT" or "SUM" or "AVG" or "EVERY" or "SOME" or "ANY" or "STDDEV_POP" or "STDDEV_SAMP" or "VAR_POP" or "VAR_SAMP" or "LIST" or "GROUP_CONCAT" || name is "MIN" or "MAX" && arguments.Count == 1;
    }

    sealed class Case(Node? of, List<(Node When, Node Then)> parts, Node? other) : Node
    {
        public Node? Of => of;
        public List<(Node When, Node Then)> Parts => parts;
        public Node? Else => other;
    }

    sealed class Cast(Node of, DatabaseType type, int length, int digits) : Node
    {
        public Node Of => of;
        public DatabaseType Type => type;
        public int Length => length;
        public int Digits => digits;
    }

    /// <summary>Whether a value is nothing, or yes, or no; whether two are alike with nothing being alike to nothing.</summary>
    sealed class Being(Node of, string what, Node? other, bool not) : Node
    {
        public Node Of => of;
        public string What => what;
        public Node? Other => other;
        public bool Not => not;
    }

    sealed class Between(Node of, Node from, Node to, bool not) : Node
    {
        public Node Of => of;
        public Node From => from;
        public Node To => to;
        public bool Not => not;
    }

    sealed class Among(Node of, List<Node>? list, Question? asked, bool not) : Node
    {
        public Node Of => of;
        public List<Node>? List => list;
        public Question? Asked => asked;
        public bool Not => not;
    }

    sealed class Like(Node of, Node pattern, Node? escape, bool not) : Node
    {
        public Node Of => of;
        public Node Pattern => pattern;
        public Node? Escape => escape;
        public bool Not => not;
    }

    /// <summary>A statement within the statement: whether it has rows, its one value, or a comparison with any or all of its values.</summary>
    sealed class Within(Question asked, string what, string sign = "", Node? of = null) : Node
    {
        public Question Asked => asked;
        public string What => what;
        public string Sign => sign;
        public Node? Of => of;
    }

    abstract class Source
    {
        public string? Alias { get; set; }
    }

    sealed class TableSource(string name, bool quoted) : Source
    {
        public string Name => name;
        public bool Quoted => quoted;
    }

    sealed class AskedSource(Question asked) : Source
    {
        public Question Asked => asked;
        public List<string> Names { get; } = [];
    }

    sealed class Join(Source left, Source right, string kind) : Source
    {
        public Source Left => left;
        public Source Right => right;

        /// <summary>INNER, LEFT, RIGHT or FULL.</summary>
        public string Kind => kind;

        public Node? On { get; set; }

        /// <summary>The columns both have that must be alike: those said, or with none of them for a natural join all.</summary>
        public List<string>? Using { get; set; }
    }

    /// <summary>A column of the answer: an expression with a name of its own, or all columns of a table or of all.</summary>
    sealed record Shown(Node? Of, string? Table, string? Alias);

    sealed record Order(Node Of, bool Descending, bool? NothingFirst);

    /// <summary>SELECT with what follows it, or two of them put together.</summary>
    sealed class Question
    {
        public List<Shown> Columns { get; } = [];
        public List<Source> From { get; } = [];
        public Node? Where { get; set; }
        public List<Node> Groups { get; } = [];
        public Node? Having { get; set; }
        public bool Distinct { get; set; }

        /// <summary>UNION, EXCEPT or INTERSECT of these two; the rest above is empty then.</summary>
        public (string Kind, bool All, Question Left, Question Right)? Both { get; set; }

        public List<Order> Orders { get; } = [];
        public Node? Skip { get; set; }
        public Node? Take { get; set; }

        /// <summary>The statements named before it (WITH).</summary>
        public List<(string Name, List<string> Columns, Question Asked)> Before { get; } = [];

        /// <summary>The answer, once it is known not to hang on the row of a statement around it.</summary>
        public DatabaseRows? Known { get; set; }
    }

    readonly Question question;

    OdfStatement(Question question) => this.question = question;

    /// <summary>Reads a statement.</summary>
    /// <exception cref="FormatException">It can not be read.</exception>
    public static OdfStatement Parse(string statement)
    {
        var reader = new Reader(statement);
        var question = reader.Question(0);
        reader.TakeSign(";");
        if (!reader.Over)
            throw reader.Refused();
        return new(question);
    }

    /// <summary>Reads a condition, as the filters of forms and reports have it.</summary>
    static Node Condition(string condition)
    {
        var reader = new Reader(condition);
        var node = reader.Expression(0);
        if (!reader.Over)
            throw reader.Refused();
        return node;
    }

    /// <summary>Reads what rows are ordered by, as forms and tables have it: columns with ASC or DESC.</summary>
    static List<Order> Ordering(string orders)
    {
        var reader = new Reader(orders);
        if (reader.Take("ORDER"))
            reader.Take("BY");
        var result = reader.Orders(0);
        if (!reader.Over)
            throw reader.Refused();
        return result;
    }

    // ---------------------------------------------------------------- reading

    enum PieceKind { Word, Name, Text, Number, Sign, Parameter, End }

    readonly record struct Piece(PieceKind Kind, string Text, int Place, string Raw = "", int End = 0);

    static List<Piece> Pieces(string text)
    {
        var result = new List<Piece>();
        for (var i = 0; i < text.Length;)
        {
            var (c, next, start) = (text[i], i + 1 < text.Length ? text[i + 1] : '\0', i);
            if (char.IsWhiteSpace(c))
                i++;
            else if (c == '-' && next == '-' || c == '/' && next == '/')
            {
                while (i < text.Length && text[i] is not ('\n' or '\r'))
                    i++;
            }
            else if (c == '/' && next == '*')
                i = text.IndexOf("*/", i + 2, StringComparison.Ordinal) is >= 0 and var end ? end + 2 : text.Length;
            else if (c is '\'' or '"' or '`' or '[')
            {
                var (made, close) = (new StringBuilder(), c == '[' ? ']' : c);
                for (i++; ; i++)
                {
                    if (i >= text.Length)
                        throw new FormatException($"The statement ends within the quotation marks that begin at {start + 1}.");
                    if (text[i] != close)
                        made.Append(text[i]);
                    else if (i + 1 < text.Length && text[i + 1] == close && c != '[')
                        made.Append(text[i++]);
                    else
                        break;
                }
                i++;
                result.Add(new(c == '\'' ? PieceKind.Text : PieceKind.Name, made.ToString(), start, "", i));
            }
            else if (char.IsAsciiDigit(c) || c == '.' && char.IsAsciiDigit(next))
            {
                while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] == '.'))
                    i++;
                if (i < text.Length && text[i] is 'e' or 'E' && (i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]) || i + 2 < text.Length && text[i + 1] is '+' or '-' && char.IsAsciiDigit(text[i + 2])))
                {
                    for (i += 2; i < text.Length && char.IsAsciiDigit(text[i]);)
                        i++;
                }
                result.Add(new(PieceKind.Number, text[start..i], start));
            }
            else if (c == ':' && (char.IsLetter(next) || next == '_'))
            {
                for (i++; i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] is '_' or '$');)
                    i++;
                result.Add(new(PieceKind.Parameter, text[(start + 1)..i], start));
            }
            else if (char.IsLetter(c) || c == '_')
            {
                while (i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] is '_' or '$'))
                    i++;
                result.Add(new(PieceKind.Word, text[start..i].ToUpperInvariant(), start, text[start..i], i));
            }
            else
            {
                var two = i + 1 < text.Length ? text.Substring(i, 2) : "";
                var sign = two is "<=" or ">=" or "<>" or "!=" or "||" ? two : c.ToString();
                i += sign.Length;
                result.Add(new(PieceKind.Sign, sign == "!=" ? "<>" : sign, start));
            }
        }
        result.Add(new(PieceKind.End, "", text.Length));
        return result;
    }

    sealed class Reader(string text)
    {
        readonly List<Piece> pieces = Pieces(text);
        int at;

        Piece Now => pieces[at];

        Piece Then => pieces[Math.Min(at + 1, pieces.Count - 1)];

        public bool Over => Now.Kind == PieceKind.End;

        public FormatException Refused() => new(Over ? "The statement ends too early." : $"The statement can not be read from '{text[Now.Place..Math.Min(text.Length, Now.Place + 20)]}' at {Now.Place + 1} on.");

        bool Is(string word) => Now.Kind == PieceKind.Word && Now.Text == word;

        bool IsSign(string sign) => Now.Kind == PieceKind.Sign && Now.Text == sign;

        public bool Take(string word)
        {
            if (!Is(word))
                return false;
            at++;
            return true;
        }

        public bool TakeSign(string sign)
        {
            if (!IsSign(sign))
                return false;
            at++;
            return true;
        }

        void Need(string word)
        {
            if (!Take(word))
                throw Refused();
        }

        void NeedSign(string sign)
        {
            if (!TakeSign(sign))
                throw Refused();
        }

        static void Deeper(int depth)
        {
            if (depth > MaxDepth)
                throw TooDeep();
            Room();
        }

        /// <summary>For each bracket that opens the place of the one that closes it; -1 for one that none does.</summary>
        int[] Closing()
        {
            var (result, open) = (new int[pieces.Count], new Stack<int>());
            for (var i = 0; i < pieces.Count; i++)
            {
                result[i] = -1;
                if (pieces[i].Kind != PieceKind.Sign)
                    continue;
                if (pieces[i].Text == "(")
                    open.Push(i);
                else if (pieces[i].Text == ")" && open.TryPop(out var place))
                    result[place] = i;
            }
            return result;
        }

        int[]? closing;

        /// <summary>Whether a bracket holds a statement, not joins. Where another one comes first in it, that shows behind this one: ((SELECT ...) UNION ...), ((SELECT ...) AS "a" JOIN ...).</summary>
        bool Asks(int open)
        {
            closing ??= Closing();
            while (true)
            {
                var first = pieces[open + 1];
                if (first is { Kind: PieceKind.Word, Text: "SELECT" or "WITH" })
                    return true;
                if (first is not { Kind: PieceKind.Sign, Text: "(" } || closing[open + 1] < 0)
                    return false;
                if (pieces[closing[open + 1] + 1] is { Kind: PieceKind.Word, Text: "UNION" or "EXCEPT" or "MINUS" or "INTERSECT" or "ORDER" or "LIMIT" or "OFFSET" or "FETCH" or "ROWS" or "FOR" })
                    return true;
                if (pieces[closing[open + 1] + 1] is not { Kind: PieceKind.Sign, Text: ")" })
                    return false;
                open++;
            }
        }

        public Question Question(int depth)
        {
            Deeper(depth);
            var before = new List<(string, List<string>, Question)>();
            if (Take("WITH"))
            {
                Take("RECURSIVE");
                do
                {
                    var name = Name() ?? throw Refused();
                    var names = IsSign("(") ? Names() : [];
                    Need("AS");
                    NeedSign("(");
                    before.Add((name, names, Question(depth + 1)));
                    NeedSign(")");
                }
                while (TakeSign(","));
            }
            var result = Term(depth);
            while (Now.Kind == PieceKind.Word && Now.Text is "UNION" or "EXCEPT" or "MINUS" or "INTERSECT")
            {
                var kind = Now.Text == "MINUS" ? "EXCEPT" : Now.Text;
                at++;
                var all = Take("ALL");
                if (!all)
                    Take("DISTINCT");
                result = new Question { Both = (kind, all, result, Term(depth)) };
            }
            result.Before.AddRange(before);
            if (Take("ORDER"))
            {
                Need("BY");
                result.Orders.AddRange(Orders(depth));
            }
            while (true)
            {
                if (Take("LIMIT"))
                    result.Take = Primary(depth);
                else if (Take("OFFSET"))
                {
                    result.Skip = Primary(depth);
                    if (!Take("ROWS"))
                        Take("ROW");
                }
                else if (Take("FETCH"))
                {
                    if (!Take("FIRST"))
                        Need("NEXT");
                    result.Take = Primary(depth);
                    if (!Take("ROWS"))
                        Need("ROW");
                    Need("ONLY");
                }
                else if (Take("ROWS"))
                {
                    // Firebird: so many rows, or from one to another, counted from 1.
                    var first = Primary(depth);
                    if (Take("TO"))
                    {
                        var last = Primary(depth);
                        var one = new Constant(1m, DatabaseType.Whole);
                        result.Skip = new Pair("-", first, one);
                        result.Take = new Pair("+", new Pair("-", last, first), one);
                    }
                    else
                        result.Take = first;
                }
                else if (Take("FOR"))
                {
                    // A lock of the rows it reads.
                    while (Now.Kind == PieceKind.Word)
                        at++;
                }
                else
                    return result;
            }
        }

        Question Term(int depth)
        {
            Deeper(depth);
            if (TakeSign("("))
            {
                var inner = Question(depth + 1);
                NeedSign(")");
                return inner;
            }
            Need("SELECT");
            var result = new Question();
            while (true)
            {
                if (Is("LIMIT") && Then.Kind == PieceKind.Number)
                {
                    at++;
                    (result.Skip, result.Take) = (Primary(depth), Primary(depth));
                    // As many as there are, in HSQLDB.
                    if (result.Take is Constant { Value: 0m })
                        result.Take = null;
                }
                else if (Now.Text is "TOP" or "FIRST" && Now.Kind == PieceKind.Word && (Then.Kind == PieceKind.Number || Then is { Kind: PieceKind.Sign, Text: "(" }))
                {
                    at++;
                    result.Take = Primary(depth);
                }
                else if (Is("SKIP") && (Then.Kind == PieceKind.Number || Then is { Kind: PieceKind.Sign, Text: "(" }))
                {
                    at++;
                    result.Skip = Primary(depth);
                }
                else if (Take("DISTINCT"))
                    result.Distinct = true;
                else if (!Take("ALL"))
                    break;
            }
            do
                result.Columns.Add(Column(depth));
            while (TakeSign(","));
            if (Take("FROM"))
            {
                do
                    result.From.Add(Sources(depth));
                while (TakeSign(","));
            }
            if (Take("WHERE"))
                result.Where = Expression(depth);
            if (Take("GROUP"))
            {
                Need("BY");
                do
                    result.Groups.Add(Expression(depth));
                while (TakeSign(","));
            }
            if (Take("HAVING"))
                result.Having = Expression(depth);
            return result;
        }

        Shown Column(int depth)
        {
            if (TakeSign("*"))
                return new(null, null, null);
            // All columns of one table.
            for (var i = at; i + 2 < pieces.Count && pieces[i].Kind is PieceKind.Name or PieceKind.Word && pieces[i + 1] is { Kind: PieceKind.Sign, Text: "." }; i += 2)
            {
                if (pieces[i + 2] is not { Kind: PieceKind.Sign, Text: "*" })
                    continue;
                var table = pieces[i];
                at = i + 3;
                return new(null, table.Kind == PieceKind.Name ? table.Text : table.Raw, null);
            }
            var of = Expression(depth);
            if (Take("AS"))
                return new(of, null, Name() ?? throw Refused());
            return new(of, null, Now.Kind == PieceKind.Name || Now.Kind == PieceKind.Word && !Follows(Now.Text) ? Name() : null);
        }

        /// <summary>The words that go on with a statement behind a column or a table: they are no other name for it.</summary>
        static bool Follows(string word) => word is "FROM" or "WHERE" or "GROUP" or "HAVING" or "ORDER" or "UNION" or "EXCEPT" or "MINUS" or "INTERSECT" or "LIMIT" or "OFFSET" or "FETCH" or "ROWS" or "ON" or "USING" or "JOIN" or "INNER" or "LEFT" or "RIGHT"
            or "FULL" or "OUTER" or "CROSS" or "NATURAL" or "AS" or "AND" or "OR" or "NOT" or "FOR" or "PLAN" or "WINDOW";

        /// <summary>A name as it is meant: in quotation marks as it stands, else in capitals.</summary>
        string? Name()
        {
            if (Now.Kind is not (PieceKind.Name or PieceKind.Word))
                return null;
            return pieces[at++].Text;
        }

        List<string> Names()
        {
            NeedSign("(");
            var names = new List<string>();
            do
                names.Add(Name() ?? throw Refused());
            while (TakeSign(","));
            NeedSign(")");
            return names;
        }

        public List<Order> Orders(int depth)
        {
            var result = new List<Order>();
            do
            {
                var of = Expression(depth);
                var descending = Take("DESC") || Take("DESCENDING");
                if (!descending && !Take("ASC"))
                    Take("ASCENDING");
                bool? first = null;
                if (Take("NULLS"))
                {
                    first = Take("FIRST");
                    if (first == false)
                        Need("LAST");
                }
                result.Add(new(of, descending, first));
            }
            while (TakeSign(","));
            return result;
        }

        Source Sources(int depth)
        {
            Deeper(depth);
            var left = One(depth);
            while (true)
            {
                var natural = Take("NATURAL");
                string? kind = null;
                if (Take("CROSS"))
                    kind = "CROSS";
                else if (Take("INNER"))
                    kind = "INNER";
                else if (Now.Kind == PieceKind.Word && Now.Text is "LEFT" or "RIGHT" or "FULL")
                {
                    kind = pieces[at++].Text;
                    Take("OUTER");
                }
                if (!Take("JOIN"))
                {
                    if (kind != null || natural)
                        throw Refused();
                    return left;
                }
                var join = new Join(left, One(depth), kind is null or "CROSS" ? "INNER" : kind);
                if (natural)
                    join.Using = [];
                else if (kind != "CROSS" && Take("ON"))
                    join.On = Expression(depth);
                else if (kind != "CROSS" && Take("USING"))
                    join.Using = Names();
                left = join;
            }
        }

        Source One(int depth)
        {
            Source result;
            if (TakeSign("{"))
            {
                // The notation of ODBC for joins that keep rows without a partner.
                Need("OJ");
                result = Sources(depth + 1);
                NeedSign("}");
                return result;
            }
            if (TakeSign("("))
            {
                result = Asks(at - 1) ? new AskedSource(Question(depth + 1)) : Sources(depth + 1);
                NeedSign(")");
            }
            else
            {
                var quoted = Now.Kind == PieceKind.Name;
                var name = Name() ?? throw Refused();
                // The names of a catalog and a schema may stand before it.
                while (TakeSign("."))
                {
                    quoted = Now.Kind == PieceKind.Name;
                    name = Name() ?? throw Refused();
                }
                result = new TableSource(name, quoted);
            }
            var said = Take("AS");
            if (Now.Kind == PieceKind.Name || Now.Kind == PieceKind.Word && !Follows(Now.Text))
                result.Alias = Name();
            else if (said)
                throw Refused();
            if (result is AskedSource asked && result.Alias != null && IsSign("("))
                asked.Names.AddRange(Names());
            return result;
        }

        // ------------------------------------------------ expressions, from what binds least to what binds most

        public Node Expression(int depth)
        {
            Deeper(depth);
            var parts = new List<Node> { Both(depth) };
            while (Take("OR"))
                parts.Add(Both(depth));
            return Halved("OR", parts, 0, parts.Count);
        }

        Node Both(int depth)
        {
            var parts = new List<Node> { Not(depth) };
            while (Take("AND"))
                parts.Add(Not(depth));
            return Halved("AND", parts, 0, parts.Count);
        }

        /// <summary>Conditions put together half by half: programs write thousands of them, which one after the other would lie as deep within each other.</summary>
        static Node Halved(string sign, List<Node> parts, int from, int to) =>
            to - from == 1 ? parts[from] : new Pair(sign, Halved(sign, parts, from, (from + to) / 2), Halved(sign, parts, (from + to) / 2, to));

        Node Not(int depth)
        {
            var nots = 0;
            while (Take("NOT"))
                nots++;
            var of = Predicate(depth);
            return nots % 2 == 1 ? new Signed("NOT", of) : of;
        }

        Node Predicate(int depth)
        {
            var left = Sum(depth);
            while (true)
            {
                if (Now.Kind == PieceKind.Sign && Now.Text is "=" or "<" or ">" or "<=" or ">=" or "<>")
                {
                    var sign = pieces[at++].Text;
                    if (Now.Kind == PieceKind.Word && Now.Text is "ANY" or "SOME" or "ALL" && Then is { Kind: PieceKind.Sign, Text: "(" })
                    {
                        var what = pieces[at++].Text == "ALL" ? "ALL" : "ANY";
                        NeedSign("(");
                        left = new Within(Question(depth + 1), what, sign, left);
                        NeedSign(")");
                    }
                    else
                        left = new Pair(sign, left, Sum(depth));
                    continue;
                }
                if (Take("IS"))
                {
                    var no = Take("NOT");
                    if (Take("DISTINCT"))
                    {
                        Need("FROM");
                        left = new Being(left, "ALIKE", Sum(depth), !no);
                    }
                    else
                        left = new Being(left, Take("NULL") || Take("UNKNOWN") ? "NULL" : Take("TRUE") ? "TRUE" : Take("FALSE") ? "FALSE" : throw Refused(), null, no);
                    continue;
                }
                var not = Is("NOT") && Then.Kind == PieceKind.Word && Then.Text is "IN" or "BETWEEN" or "LIKE" or "STARTING" or "CONTAINING" && Take("NOT");
                if (Take("BETWEEN"))
                {
                    var from = Sum(depth);
                    Need("AND");
                    left = new Between(left, from, Sum(depth), not);
                }
                else if (Take("IN"))
                {
                    NeedSign("(");
                    if (Is("SELECT") || Is("WITH"))
                        left = new Among(left, null, Question(depth + 1), not);
                    else
                    {
                        var list = new List<Node>();
                        do
                            list.Add(Expression(depth + 1));
                        while (TakeSign(","));
                        left = new Among(left, list, null, not);
                    }
                    NeedSign(")");
                }
                else if (Take("LIKE"))
                {
                    var pattern = Sum(depth);
                    Node? escape = null;
                    if (TakeSign("{"))
                    {
                        Need("ESCAPE");
                        escape = Primary(depth);
                        NeedSign("}");
                    }
                    else if (Take("ESCAPE"))
                        escape = Primary(depth);
                    left = new Like(left, pattern, escape, not);
                }
                else if (Take("STARTING"))
                {
                    Take("WITH");
                    left = new Call("STARTING", [left, Sum(depth)]);
                    if (not)
                        left = new Signed("NOT", left);
                }
                else if (Take("CONTAINING"))
                {
                    left = new Call("CONTAINING", [left, Sum(depth)]);
                    if (not)
                        left = new Signed("NOT", left);
                }
                else
                    return left;
            }
        }

        Node Sum(int depth)
        {
            var left = Product(depth);
            while (Now.Kind == PieceKind.Sign && Now.Text is "+" or "-" or "||")
                left = new Pair(pieces[at++].Text, left, Product(depth));
            return left;
        }

        Node Product(int depth)
        {
            var left = Unary(depth);
            while (Now.Kind == PieceKind.Sign && Now.Text is "*" or "/")
                left = new Pair(pieces[at++].Text, left, Unary(depth));
            return left;
        }

        Node Unary(int depth)
        {
            var minus = false;
            while (Now.Kind == PieceKind.Sign && Now.Text is "+" or "-")
                minus ^= pieces[at++].Text == "-";
            var of = Primary(depth);
            return !minus ? of : of is Constant { Value: decimal number } constant ? new Constant(-number, constant.Type, constant.Digits) : of is Constant { Value: double real } ? new Constant(-real, DatabaseType.Real) : new Signed("-", of);
        }

        Node Primary(int depth)
        {
            Deeper(depth);
            var piece = Now;
            switch (piece.Kind)
            {
                case PieceKind.Number:
                    at++;
                    if (!piece.Text.Contains('E', StringComparison.OrdinalIgnoreCase) && decimal.TryParse(piece.Text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number))
                        return piece.Text.Contains('.', StringComparison.Ordinal) ? new Constant(number, DatabaseType.Decimal, number.Scale) : new Constant(number, DatabaseType.Whole);
                    return double.TryParse(piece.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var real) ? new Constant(real, DatabaseType.Real) : throw Refused();
                case PieceKind.Text:
                    at++;
                    return new Constant(piece.Text, DatabaseType.Text);
                case PieceKind.Parameter:
                    at++;
                    return new Parameter(piece.Text);
                case PieceKind.Sign when piece.Text == "?":
                    at++;
                    return new Parameter("");
                case PieceKind.Sign when piece.Text == "(":
                    at++;
                    Node inner;
                    if (Is("SELECT") || Is("WITH"))
                        inner = new Within(Question(depth + 1), "VALUE");
                    else
                        inner = Expression(depth + 1);
                    NeedSign(")");
                    return inner;
                case PieceKind.Sign when piece.Text == "{":
                    at++;
                    var word = Name() ?? throw Refused();
                    Node braced;
                    if (word == "FN")
                        braced = Primary(depth + 1);
                    else if (Now.Kind == PieceKind.Text && word is "D" or "T" or "TS")
                        braced = Literal(word == "D" ? DatabaseType.Date : word == "T" ? DatabaseType.Time : DatabaseType.Moment);
                    else
                        throw Refused();
                    NeedSign("}");
                    return braced;
                case PieceKind.Name:
                    return Column(null);
                case PieceKind.Word:
                    return Worded(depth);
                default:
                    throw Refused();
            }
        }

        /// <summary>A day or time as a statement writes it in quotation marks.</summary>
        Constant Literal(DatabaseType type)
        {
            var text = pieces[at++].Text;
            return new(Converted(text, type) ?? throw new FormatException($"'{text}' is no {(type == DatabaseType.Time ? "time" : "day")}."), type);
        }

        Node Column(string? first)
        {
            var names = new List<Piece>();
            if (first == null)
                names.Add(pieces[at++]);
            while (IsSign(".") && Then.Kind is PieceKind.Name or PieceKind.Word)
            {
                names.Add(Then);
                at += 2;
            }
            return new Named(names.Count > 1 ? names[^2].Text : null, names[^1].Kind == PieceKind.Name ? names[^1].Text : names[^1].Raw, names[^1].Kind == PieceKind.Name);
        }

        /// <summary>What begins with a word: a value of the language, a function with its brackets, or a column whose name has no quotation marks.</summary>
        Node Worded(int depth)
        {
            var word = Now.Text;
            var called = Then is { Kind: PieceKind.Sign, Text: "(" };
            switch (word)
            {
                case "NULL":
                    at++;
                    return new Constant(null, DatabaseType.Text);
                case "TRUE" or "FALSE":
                    at++;
                    return new Constant(word == "TRUE", DatabaseType.Logical);
                case "DATE" or "TIME" or "TIMESTAMP" when Then.Kind == PieceKind.Text:
                    at++;
                    return Literal(word == "DATE" ? DatabaseType.Date : word == "TIME" ? DatabaseType.Time : DatabaseType.Moment);
                case "CURRENT_DATE" or "CURRENT_TIME" or "CURRENT_TIMESTAMP" or "LOCALTIME" or "LOCALTIMESTAMP" or "CURRENT_USER" or "TODAY" or "SYSDATE" when !called:
                    at++;
                    return new Call(word, []);
                case "EXISTS" when called:
                    at += 2;
                    var exists = new Within(Question(depth + 1), "EXISTS");
                    NeedSign(")");
                    return exists;
                case "CASE":
                    at++;
                    var of = Is("WHEN") ? null : Expression(depth + 1);
                    var parts = new List<(Node, Node)>();
                    while (Take("WHEN"))
                    {
                        var when = Expression(depth + 1);
                        Need("THEN");
                        parts.Add((when, Expression(depth + 1)));
                    }
                    var other = Take("ELSE") ? Expression(depth + 1) : null;
                    Need("END");
                    return new Case(of, parts, other);
                case "CAST" or "CONVERT" when called:
                    at += 2;
                    var kept = Expression(depth + 1);
                    if (!Take("AS"))
                        NeedSign(",");
                    var (type, length, digits) = Type();
                    NeedSign(")");
                    return new Cast(kept, type, length, digits);
            }
            if (!called)
                return Column(null);
            at += 2;
            return Function(word, depth + 1);
        }

        /// <summary>The name of a type with its sizes.</summary>
        (DatabaseType Type, int Length, int Digits) Type()
        {
            var name = Name() ?? throw Refused();
            // Those of two words, and the names other databases have for them.
            if (name == "DOUBLE")
                Take("PRECISION");
            else if (name == "CHARACTER" && Take("VARYING"))
                name = "VARCHAR";
            else if (name == "BLOB" && Take("SUB_TYPE"))
                name = pieces[at++].Text is "TEXT" or "1" ? "VARCHAR" : "BLOB";
            if (name.StartsWith("SQL_", StringComparison.Ordinal))
                name = name[4..];
            var (length, digits) = (0, 0);
            if (TakeSign("("))
            {
                int Size() => Now.Kind == PieceKind.Number && int.TryParse(pieces[at++].Text, NumberStyles.None, CultureInfo.InvariantCulture, out var size) ? size : throw Refused();
                length = Size();
                if (TakeSign(","))
                    digits = Size();
                NeedSign(")");
            }
            return (OdfDatabase.Kind(name), length, digits);
        }

        /// <summary>A function behind its opening bracket: some have words between their arguments.</summary>
        Node Function(string name, int depth)
        {
            var arguments = new List<Node>();
            string? word = null;
            var distinct = false;
            switch (name)
            {
                case "COUNT" when TakeSign("*"):
                    break;
                case "EXTRACT":
                    word = Name() ?? throw Refused();
                    Need("FROM");
                    arguments.Add(Expression(depth));
                    break;
                case "TRIM":
                    word = Now.Kind == PieceKind.Word && Now.Text is "LEADING" or "TRAILING" or "BOTH" ? Name() : "BOTH";
                    var of = Is("FROM") ? null : Expression(depth);
                    if (Take("FROM"))
                    {
                        arguments.Add(Expression(depth));
                        if (of != null)
                            arguments.Add(of);
                    }
                    else
                        arguments.Add(of ?? throw Refused());
                    break;
                case "SUBSTRING" or "OVERLAY":
                    arguments.Add(Expression(depth));
                    if (name == "OVERLAY" && Take("PLACING"))
                        arguments.Add(Expression(depth));
                    if (Take("FROM"))
                    {
                        arguments.Add(Expression(depth));
                        if (Take("FOR"))
                            arguments.Add(Expression(depth));
                    }
                    else
                        More(arguments, depth);
                    break;
                case "POSITION":
                    // Without what may stand in a comparison: IN goes on.
                    arguments.Add(Sum(depth));
                    if (Take("IN"))
                        arguments.Add(Expression(depth));
                    else
                        More(arguments, depth);
                    break;
                case "DATEADD" or "DATEDIFF" when Now.Kind == PieceKind.Word && Part(Now.Text) && Then is { Kind: PieceKind.Sign, Text: "," } or { Kind: PieceKind.Word, Text: "FROM" }:
                    word = Name();
                    if (Take("FROM"))
                    {
                        arguments.Add(Sum(depth));
                        Need("TO");
                        arguments.Add(Sum(depth));
                    }
                    else
                        More(arguments, depth);
                    break;
                case "DATEADD":
                    arguments.Add(Sum(depth));
                    word = Name() ?? throw Refused();
                    Need("TO");
                    arguments.Add(Sum(depth));
                    break;
                default:
                    distinct = Take("DISTINCT");
                    if (!distinct)
                        Take("ALL");
                    if (!IsSign(")"))
                    {
                        arguments.Add(Expression(depth));
                        More(arguments, depth);
                    }
                    break;
            }
            NeedSign(")");
            return new Call(name, arguments, distinct, word);
        }

        static bool Part(string word) => word is "YEAR" or "MONTH" or "DAY" or "WEEK" or "HOUR" or "MINUTE" or "SECOND" or "MILLISECOND" or "QUARTER";

        void More(List<Node> arguments, int depth)
        {
            while (TakeSign(","))
                arguments.Add(Expression(depth));
        }
    }
}
