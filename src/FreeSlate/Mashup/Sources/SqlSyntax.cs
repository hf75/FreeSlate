using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>A value in a statement of the language SQL.</summary>
abstract record SqlValue
{
    /// <summary>How deep values lie in it: what is written and read one within the other has an end.</summary>
    public int Depth { get; protected init; }

    protected static int Over(params IEnumerable<SqlValue?> parts) => 1 + parts.Select(p => p?.Depth ?? 0).DefaultIfEmpty().Max();
}

sealed record SqlColumn(string? Table, string Name) : SqlValue;

/// <param name="Value">The constant.</param>
/// <param name="Type">Its type: numbers with a point are decimal ones.</param>
/// <param name="Text">How a formula writes it.</param>
sealed record SqlConstant(MValue Value, MType Type, string Text) : SqlValue;

/// <summary>Two values and what stands between them: + - * / % || = &lt;&gt; &lt; &gt; &lt;= &gt;= and or like; "case" where a case is told by a value.</summary>
sealed record SqlPair : SqlValue
{
    public SqlPair(string sign, SqlValue left, SqlValue right) => (Sign, Left, Right, Depth) = (sign, left, right, Over(left, right));

    public string Sign { get; }
    public SqlValue Left { get; }
    public SqlValue Right { get; }
}

/// <summary>A value with "-", "not", "is null" or "is not null".</summary>
sealed record SqlSingle : SqlValue
{
    public SqlSingle(string sign, SqlValue value) => (Sign, Value, Depth) = (sign, value, Over(value));

    public string Sign { get; }
    public SqlValue Value { get; }
}

sealed record SqlList : SqlValue
{
    public SqlList(SqlValue value, IReadOnlyList<SqlValue> among) => (Value, Among, Depth) = (value, among, Over(among.Append(value)));

    public SqlValue Value { get; }
    public IReadOnlyList<SqlValue> Among { get; }
}

/// <summary>Whether a value is among those a query gives.</summary>
sealed record SqlAmong : SqlValue
{
    public SqlAmong(SqlValue value, SqlSelect query) => (Value, Query, Depth) = (value, query, Over(value));

    public SqlValue Value { get; }
    public SqlSelect Query { get; }
}

/// <summary>A function; "count(*)" has no argument, "cast(a as varchar(10))" is one named "cast" with the type beside it.</summary>
sealed record SqlCall : SqlValue
{
    public SqlCall(string name, IReadOnlyList<SqlValue> arguments, bool isDistinct = false, string? type = null, int? length = null) =>
        (Name, Arguments, IsDistinct, Type, Length, Depth) = (name, arguments, isDistinct, type, length, Over(arguments));

    public string Name { get; }
    public IReadOnlyList<SqlValue> Arguments { get; }
    public bool IsDistinct { get; }
    public string? Type { get; }
    public int? Length { get; }
}

sealed record SqlCase : SqlValue
{
    public SqlCase(IReadOnlyList<(SqlValue When, SqlValue Then)> cases, SqlValue? otherwise) => (Cases, Otherwise, Depth) = (cases, otherwise, cases.Count + Over(cases.SelectMany(c => new[] { c.When, c.Then }).Append(otherwise)));

    public IReadOnlyList<(SqlValue When, SqlValue Then)> Cases { get; }
    public SqlValue? Otherwise { get; }
}

/// <summary>A column of a query: a value with a name, or all columns (of a table) where there is no value.</summary>
sealed record SqlItem(SqlValue? Value, string? Name, string? Table);

/// <summary>Where a query takes its rows from: a table, a query in brackets, or two of them together.</summary>
abstract record SqlSource;

sealed record SqlTable(string Name, string Alias) : SqlSource;

sealed record SqlInner(SqlSelect Query, string Alias) : SqlSource;

/// <param name="Left">What stands before it.</param>
/// <param name="Right">What stands behind it.</param>
/// <param name="Kind">As <c>JoinKind</c> has it; null where only a comma stands between them.</param>
/// <param name="On">Which rows belong together.</param>
sealed record SqlJoin(SqlSource Left, SqlSource Right, string? Kind, SqlValue? On) : SqlSource;

sealed record SqlSelect(bool IsDistinct, int? Top, IReadOnlyList<SqlItem> Items, SqlSource? From, SqlValue? Where, IReadOnlyList<SqlValue> GroupBy, SqlValue? Having)
{
    public IReadOnlyList<(SqlValue Value, bool IsDescending)> OrderBy { get; init; } = [];

    /// <summary>The queries whose rows follow, and whether rows that are there already stay.</summary>
    public IReadOnlyList<(SqlSelect Query, bool IsAll)> Others { get; init; } = [];
}

/// <summary>Reads one query of the language SQL: what of it a table of a workbook can be asked.</summary>
sealed class SqlSyntax
{
    const int Deepest = 200;

    enum Kind { Word, Name, Text, Number, Sign, End }

    readonly record struct Token(Kind Kind, string Text);

    static readonly HashSet<string> Reserved = new(StringComparer.OrdinalIgnoreCase)
    {
        "select", "from", "where", "group", "by", "having", "order", "union", "all", "distinct", "top", "as", "on", "join", "inner", "left", "right", "full", "outer", "cross", "and", "or", "not", "in", "is", "null",
        "like", "between", "case", "when", "then", "else", "end", "asc", "desc", "escape", "exists", "except", "intersect",
    };

    readonly List<Token> tokens = [];
    int at, depth;

    SqlSyntax(string text)
    {
        for (var i = 0; i < text.Length;)
        {
            var c = text[i];
            if (char.IsWhiteSpace(c))
                i++;
            else if (Starts(text, i, "--"))
                i = text.IndexOf('\n', i) is var end && end < 0 ? text.Length : end;
            else if (Starts(text, i, "/*"))
                i = text.IndexOf("*/", i + 2, StringComparison.Ordinal) is var end && end < 0 ? throw Wrong("a remark has no end") : end + 2;
            else if (c is '\'' or '[')
            {
                var close = c == '[' ? ']' : '\'';
                var made = new StringBuilder();
                for (i++; ; i++)
                {
                    if (i >= text.Length)
                        throw Wrong("a text or a name has no end");
                    if (text[i] != close)
                        made.Append(text[i]);
                    else if (i + 1 < text.Length && text[i + 1] == close)
                        made.Append(text[i++]);
                    else
                        break;
                }
                i++;
                tokens.Add(new(c == '[' ? Kind.Name : Kind.Text, made.ToString()));
            }
            else if (c is 'N' or 'n' && Starts(text, i + 1, "'"))
                i++;
            else if (char.IsAsciiDigit(c) || c == '.' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
            {
                var start = i;
                while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] == '.'))
                    i++;
                if (i < text.Length && text[i] is 'e' or 'E' && i + 1 < text.Length && (char.IsAsciiDigit(text[i + 1]) || i + 2 < text.Length && text[i + 1] is '+' or '-' && char.IsAsciiDigit(text[i + 2])))
                {
                    for (i += 2; i < text.Length && char.IsAsciiDigit(text[i]);)
                        i++;
                }
                tokens.Add(new(Kind.Number, text[start..i]));
            }
            else if (char.IsLetter(c) || c is '_' or '#' or '@')
            {
                var start = i;
                while (i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] is '_' or '#' or '@' or '$'))
                    i++;
                tokens.Add(new(Kind.Word, text[start..i]));
            }
            else
            {
                var sign = i + 1 < text.Length && text.Substring(i, 2) is "<>" or "!=" or "<=" or ">=" or "||" ? text.Substring(i, 2) : c.ToString();
                if (sign.Length == 1 && !"+-*/%=<>(),.".Contains(c))
                    throw Wrong($"\"{c}\" has no meaning");
                i += sign.Length;
                tokens.Add(new(Kind.Sign, sign == "!=" ? "<>" : sign));
            }
        }
        tokens.Add(new(Kind.End, ""));

        static bool Starts(string text, int at, string with) => string.CompareOrdinal(text, at, with, 0, with.Length) == 0;
    }

    /// <summary>Thrown for what cannot be read, with the reason.</summary>
    public sealed class Refused(string reason) : Exception(reason);

    static Refused Wrong(string reason) => new(reason);

    public static SqlSelect Read(string text)
    {
        var reader = new SqlSyntax(text);
        var query = reader.Queries();
        return reader.Next.Kind == Kind.End ? query : throw reader.Unexpected();
    }

    // --- Words -----------------------------------------------------------------------------------------------------------

    Token Next => tokens[at];

    Refused Unexpected() => Wrong(Next.Kind == Kind.End ? "the statement ends too early" : $"\"{Next.Text}\" is not expected");

    bool Is(string word, int ahead = 0) => at + ahead < tokens.Count && tokens[at + ahead] is var token && token.Kind is Kind.Word or Kind.Sign && token.Text.Equals(word, StringComparison.OrdinalIgnoreCase);

    bool Take(string word)
    {
        if (!Is(word))
            return false;
        at++;
        return true;
    }

    void Expect(string word)
    {
        if (!Take(word))
            throw Unexpected();
    }

    bool IsName => Next.Kind == Kind.Name || Next.Kind == Kind.Word && !Reserved.Contains(Next.Text);

    string Name() => IsName ? tokens[at++].Text : throw Unexpected();

    int Number() => Next.Kind == Kind.Number && int.TryParse(tokens[at++].Text, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : throw Unexpected();

    T Within<T>(Func<T> read)
    {
        if (++depth > Deepest)
            throw Wrong("too much lies within each other");
        var value = read();
        depth--;
        return value;
    }

    static T Checked<T>(T value) where T : SqlValue => value.Depth > Deepest ? throw Wrong("too much lies within each other") : value;

    // --- Queries ---------------------------------------------------------------------------------------------------------

    SqlSelect Queries() => Within(() =>
    {
        var first = Select();
        List<(SqlSelect, bool)> others = [];
        while (Take("union"))
        {
            var isAll = Take("all");
            others.Add((Select(), isAll));
        }
        List<(SqlValue, bool)> order = [];
        if (Take("order"))
        {
            Expect("by");
            order = Several(() =>
            {
                var value = Value();
                var isDescending = Take("desc");
                if (!isDescending)
                    Take("asc");
                return (value, isDescending);
            });
        }
        return first with { Others = others, OrderBy = order };
    });

    List<T> Several<T>(Func<T> read)
    {
        var all = new List<T> { read() };
        while (Take(","))
            all.Add(read());
        return all;
    }

    SqlSelect Select()
    {
        Expect("select");
        var isDistinct = Take("distinct");
        if (!isDistinct)
            Take("all");
        int? top = null;
        if (Take("top"))
        {
            var isWithin = Take("(");
            top = Number();
            if (isWithin)
                Expect(")");
        }
        var items = Several(Item);
        var from = Take("from") ? From() : null;
        var where = Take("where") ? Value() : null;
        List<SqlValue> groups = [];
        if (Take("group"))
        {
            Expect("by");
            groups = Several(Value);
        }
        return new(isDistinct, top, items, from, where, groups, Take("having") ? Value() : null);
    }

    SqlItem Item()
    {
        if (Take("*"))
            return new(null, null, null);
        if (IsName && Is(".", 1) && Is("*", 2))
        {
            var table = Name();
            at += 2;
            return new(null, null, table);
        }
        var value = Value();
        return new(value, Alias(), null);
    }

    string? Alias() => Take("as") ? Next.Kind == Kind.Text ? tokens[at++].Text : Name() : IsName ? Name() : null;

    SqlSource From()
    {
        var first = Joined();
        while (Take(","))
            first = new SqlJoin(first, Joined(), null, null);
        return first;
    }

    SqlSource Joined() => Within(() =>
    {
        var left = Source();
        while (true)
        {
            var kind = Is("join") ? "Inner" : Take("inner") ? "Inner" : Take("left") ? "LeftOuter" : Take("right") ? "RightOuter" : Take("full") ? "FullOuter" : Take("cross") ? "" : null;
            if (kind == null)
                return left;
            if (kind.EndsWith("Outer", StringComparison.Ordinal))
                Take("outer");
            Expect("join");
            var right = Source();
            if (kind.Length > 0)
                Expect("on");
            left = new SqlJoin(left, right, kind.Length > 0 ? kind : null, kind.Length > 0 ? Value() : null);
        }
    });

    SqlSource Source()
    {
        if (!Take("("))
        {
            var name = Name();
            // Of "server.database.owner.table" the last is the name of the table.
            while (Take("."))
                name = Name();
            return new SqlTable(name, Alias() ?? name);
        }
        if (Is("select"))
        {
            var query = Queries();
            Expect(")");
            return new SqlInner(query, Alias() ?? throw Wrong("a query in brackets needs a name"));
        }
        var joined = From();
        Expect(")");
        return joined;
    }

    // --- Values ------------------------------------------------------------------------------------------------------------

    SqlValue Value() => Within(() =>
    {
        var left = All();
        while (Take("or"))
            left = Checked(new SqlPair("or", left, All()));
        return left;
    });

    SqlValue All()
    {
        var left = Negated();
        while (Take("and"))
            left = Checked(new SqlPair("and", left, Negated()));
        return left;
    }

    SqlValue Negated() => Take("not") ? Within(() => Checked(new SqlSingle("not", Negated()))) : Compared();

    SqlValue Compared()
    {
        var left = Sum();
        if (Next is { Kind: Kind.Sign, Text: "=" or "<>" or "<" or ">" or "<=" or ">=" } sign)
        {
            at++;
            return Checked(new SqlPair(sign.Text, left, Sum()));
        }
        if (Take("is"))
        {
            var isNot = Take("not");
            Expect("null");
            return Checked(new SqlSingle(isNot ? "is not null" : "is null", left));
        }
        var isOther = Is("not") && (Is("in", 1) || Is("between", 1) || Is("like", 1)) && Take("not");
        SqlValue? found = null;
        if (Take("in"))
        {
            Expect("(");
            found = Is("select") ? new SqlAmong(left, Queries()) : new SqlList(left, Several(Value));
            Expect(")");
        }
        else if (Take("between"))
        {
            var from = Sum();
            Expect("and");
            found = new SqlPair("and", Checked(new SqlPair(">=", left, from)), Checked(new SqlPair("<=", left, Sum())));
        }
        else if (Take("like"))
            found = new SqlPair("like", left, Sum());
        return found == null ? left : Checked(isOther ? new SqlSingle("not", Checked(found)) : found);
    }

    SqlValue Sum()
    {
        var left = Product();
        while (Next is { Kind: Kind.Sign, Text: "+" or "-" or "||" } sign)
        {
            at++;
            left = Checked(new SqlPair(sign.Text, left, Product()));
        }
        return left;
    }

    SqlValue Product()
    {
        var left = Factor();
        while (Next is { Kind: Kind.Sign, Text: "*" or "/" or "%" } sign)
        {
            at++;
            left = Checked(new SqlPair(sign.Text, left, Factor()));
        }
        return left;
    }

    SqlValue Factor() => Take("-") ? Within(() => Checked(new SqlSingle("-", Factor()))) : Take("+") ? Within(Factor) : Single();

    SqlValue Single()
    {
        var token = Next;
        switch (token.Kind)
        {
            case Kind.Number:
                at++;
                // What has a point is a decimal number, what has an exponent one of floating point.
                if (token.Text.Contains('e', StringComparison.OrdinalIgnoreCase))
                {
                    var real = MNumber.Of(double.Parse(token.Text, NumberStyles.Float, CultureInfo.InvariantCulture));
                    return new SqlConstant(real, MType.Number, MWriter.NumberText(real));
                }
                if (token.Text.Count(c => c == '.') > 1 || !decimal.TryParse(token.Text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number))
                    throw Wrong($"\"{token.Text}\" is no number");
                return new SqlConstant(MNumber.Of(number), MType.Named[token.Text.Contains('.') ? "Decimal.Type" : "Int64.Type"], number.ToString(CultureInfo.InvariantCulture));
            case Kind.Text:
                at++;
                return new SqlConstant(MText.Of(token.Text), MType.Text, MWriter.TextText(token.Text));
        }
        if (Take("null"))
            return new SqlConstant(MNull.Value, MType.None.Nullable, "null");
        if (Take("("))
        {
            var value = Value();
            Expect(")");
            return value;
        }
        if (Take("case"))
            return Case();
        if (Is("left") && Is("(", 1) || Is("right") && Is("(", 1))
        {
            at++;
            return Call(token.Text);
        }
        var name = Name();
        if (Is("(") && token.Kind == Kind.Word)
            return Call(name);
        if (!Take("."))
            return new SqlColumn(null, name);
        var column = Name();
        while (Take("."))
            (name, column) = (column, Name());
        return new SqlColumn(name, column);
    }

    SqlCase Case()
    {
        var of = Is("when") ? null : Value();
        var cases = new List<(SqlValue, SqlValue)>();
        while (Take("when"))
        {
            var when = Value();
            Expect("then");
            cases.Add((of == null ? when : Checked(new SqlPair("case", of, when)), Value()));
        }
        if (cases.Count == 0)
            throw Unexpected();
        var otherwise = Take("else") ? Value() : null;
        Expect("end");
        return Checked(new SqlCase(cases, otherwise));
    }

    SqlCall Call(string name)
    {
        Expect("(");
        name = name.ToLowerInvariant();
        if (name is "cast" or "convert")
        {
            SqlValue? value = null;
            if (name == "cast")
            {
                value = Value();
                Expect("as");
            }
            var type = Name().ToLowerInvariant();
            int? length = null;
            if (Take("("))
            {
                length = Take("max") ? null : Number();
                if (Take(","))
                    Number();
                Expect(")");
            }
            if (name == "convert")
            {
                Expect(",");
                value = Value();
            }
            Expect(")");
            return Checked(new SqlCall("cast", [value!], false, type, length));
        }
        if (name == "count" && Take("*"))
        {
            Expect(")");
            return new(name, []);
        }
        var isDistinct = Take("distinct");
        if (!isDistinct)
            Take("all");
        var arguments = Is(")") ? [] : Several(Value);
        Expect(")");
        return Checked(new SqlCall(name, arguments, isDistinct));
    }
}
