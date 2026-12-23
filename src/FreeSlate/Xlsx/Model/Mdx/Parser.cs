using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>
/// Reads expressions and queries in MDX: what cube functions are given, and what pivot tables ask cubes. Statements that change a cube or a session
/// are none of it.
/// </summary>
sealed class Parser
{
    /// <summary>How deep parts may stand in each other, and how long a text may be: more is no query anybody wrote.</summary>
    const int Deepest = 200, Longest = 4_000_000;

    enum Kind
    {
        End,
        Name,
        Quoted,
        Key,
        Number,
        Text,
        Sign,
    }

    readonly record struct Token(Kind Kind, string Text, int Position);

    readonly List<Token> tokens = [];
    int at, depth;

    Parser(string text)
    {
        if (text.Length > Longest)
            throw new MdxException("The query is too long.");
        Split(text);
    }

    /// <summary>Reads an expression: a member, a tuple, a set, a value.</summary>
    /// <exception cref="MdxException">It is none.</exception>
    public static Node Expression(string text)
    {
        var parser = new Parser(text);
        var node = parser.Expression();
        parser.End();
        return node;
    }

    /// <summary>Reads a query.</summary>
    /// <exception cref="MdxException">It is none.</exception>
    public static Select Query(string text)
    {
        var parser = new Parser(text);
        var query = parser.Query(true);
        while (parser.Take(";"))
        {
        }
        parser.End();
        return query;
    }

    // ------------------------------------------------------------------------------------------------- signs

    void Split(string text)
    {
        for (var i = 0; i < text.Length;)
        {
            var (c, start) = (text[i], i);
            if (char.IsWhiteSpace(c) || c == '\uFEFF')
                i++;
            else if (c == '-' && Next('-') || c == '/' && Next('/'))
            {
                while (i < text.Length && text[i] is not ('\n' or '\r'))
                    i++;
            }
            else if (c == '/' && Next('*'))
            {
                var end = text.IndexOf("*/", i + 2, StringComparison.Ordinal);
                i = end < 0 ? throw new MdxException("A remark has no end.", start) : end + 2;
            }
            else if (c == '[')
                tokens.Add(new(Kind.Quoted, Quoted(']'), start));
            else if (c == '&')
            {
                // &[2023], &2023, and & alone for the member of blank values.
                i++;
                if (i < text.Length && text[i] == '[')
                    tokens.Add(new(Kind.Key, "[" + Quoted(']'), start));
                else
                {
                    var from = i;
                    while (i < text.Length && IsLetter(text[i]))
                        i++;
                    // Numbers need the brackets (measured: &Red is a key, &2023 is none).
                    if (i > from && char.IsAsciiDigit(text[from]))
                        throw new MdxException("A key that begins with a digit needs brackets.", start);
                    tokens.Add(new(Kind.Key, i > from ? "[" + text[from..i] : "", start));
                }
            }
            else if (c is '"' or '\'')
                tokens.Add(new(Kind.Text, Quoted(c), start));
            else if (char.IsAsciiDigit(c) || c == '.' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
            {
                while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] == '.'))
                    i++;
                if (i < text.Length && text[i] is 'e' or 'E')
                {
                    var exponent = i + 1;
                    if (exponent < text.Length && text[exponent] is '+' or '-')
                        exponent++;
                    if (exponent < text.Length && char.IsAsciiDigit(text[exponent]))
                    {
                        i = exponent;
                        while (i < text.Length && char.IsAsciiDigit(text[i]))
                            i++;
                    }
                }
                tokens.Add(new(Kind.Number, text[start..i], start));
            }
            else if (IsLetter(c) || c == '$')
            {
                while (i < text.Length && (IsLetter(text[i]) || text[i] is '!' or '$'))
                    i++;
                tokens.Add(new(Kind.Name, text[start..i], start));
            }
            else
            {
                var sign = i + 1 < text.Length && text.AsSpan(i, 2) is "<>" or "<=" or ">=" ? text.Substring(i, 2) : c.ToString();
                if (sign.Length == 1 && !"{}(),.:+-*/^=<>;@".Contains(c))
                    throw new MdxException($"'{c}' is no sign of the language.", start);
                tokens.Add(new(Kind.Sign, sign, start));
                i += sign.Length;
            }

            bool Next(char next) => start + 1 < text.Length && text[start + 1] == next;

            string Quoted(char end)
            {
                // The sign that ends it is written twice where it is meant itself.
                var result = new StringBuilder();
                var from = i++;
                for (; i < text.Length; i++)
                {
                    if (text[i] != end)
                        result.Append(text[i]);
                    else if (i + 1 < text.Length && text[i + 1] == end)
                    {
                        result.Append(end);
                        i++;
                    }
                    else
                    {
                        i++;
                        return result.ToString();
                    }
                }
                throw new MdxException($"The {end} is missing for the {text[from]} here.", from);
            }
        }
        tokens.Add(new(Kind.End, "", text.Length));

        static bool IsLetter(char c) => char.IsLetterOrDigit(c) || c == '_' || char.IsSurrogate(c);
    }

    Token Here => tokens[at];

    Token Ahead(int by) => tokens[Math.Min(at + by, tokens.Count - 1)];

    bool Is(string word) => Here.Kind is Kind.Name or Kind.Sign && string.Equals(Here.Text, word, StringComparison.OrdinalIgnoreCase);

    bool Is(string word, int ahead) => Ahead(ahead) is { Kind: Kind.Name or Kind.Sign } token && string.Equals(token.Text, word, StringComparison.OrdinalIgnoreCase);

    bool Take(string word)
    {
        if (!Is(word))
            return false;
        at++;
        return true;
    }

    void Need(string word)
    {
        if (!Take(word))
            throw Fault($"'{word}' is missing");
    }

    void End()
    {
        if (Here.Kind != Kind.End)
            throw Fault("The end was expected");
    }

    MdxException Fault(string what) => new($"{what} at {(Here.Kind == Kind.End ? "the end" : $"'{Here.Text}'")}.", Here.Position);

    // ------------------------------------------------------------------------------------------------- queries

    Select Query(bool whole)
    {
        using var level = Deeper();
        var definitions = new List<Definition>();
        if (whole && Take("WITH"))
        {
            do
                definitions.Add(Definition());
            while (!Is("SELECT") && (Take(",") || Is("MEMBER") || Is("SET") || Is("CALCULATED")));
        }
        Need("SELECT");
        var axes = new List<Axis>();
        if (!Is("FROM"))
        {
            do
                axes.Add(Axis(axes.Count));
            while (Take(","));
        }
        Need("FROM");
        string? cube = null;
        Select? from = null;
        if (Take("("))
        {
            from = Query(false);
            Need(")");
        }
        else if (Here.Kind == Kind.Quoted)
            cube = Name();
        else
            // Without brackets it is no name of a cube (measured).
            throw Fault("The name of a cube in brackets was expected");
        // One without an axis would be good MDX, but Excel's engine refuses it (measured).
        if (axes.Count == 0)
            throw Fault("A query needs an axis");
        var where = Take("WHERE") ? Expression() : null;
        var properties = new List<string>();
        var cell = Take("CELL");
        if (cell)
            Need("PROPERTIES");
        if (cell || Take("PROPERTIES"))
        {
            do
                properties.Add(Name());
            while (Take(","));
        }
        for (var i = 0; i < axes.Count; i++)
        {
            if (!axes.Exists(a => a.Number == i))
                throw new MdxException($"The query has no axis {i.ToString(CultureInfo.InvariantCulture)}.");
        }
        return new Select([.. definitions], [.. axes.OrderBy(a => a.Number)], cube, from, where, [.. properties]);
    }

    string Name()
    {
        var token = Here;
        if (token.Kind is not (Kind.Name or Kind.Quoted))
            throw Fault("A name was expected");
        at++;
        var text = token.Text;
        while (Is(".") && Ahead(1).Kind is Kind.Name or Kind.Quoted)
        {
            at++;
            text = Here.Text;
            at++;
        }
        return text;
    }

    Definition Definition()
    {
        var position = Here.Position;
        Take("CALCULATED");
        var set = Take("SET");
        if (!set)
            Need("MEMBER");
        var name = Path().Segments;
        Need("AS");
        // Older queries write the formula as a text.
        var formula = Here.Kind == Kind.Text && Ahead(1) is { Kind: Kind.End } or { Text: "," } or { Kind: Kind.Name } ? Expression(tokens[at++].Text) : Expression();
        var properties = new Dictionary<string, Node>(StringComparer.OrdinalIgnoreCase);
        while (Is(",") && Ahead(1).Kind == Kind.Name && Is("=", 2))
        {
            at++;
            var property = tokens[at].Text;
            at += 2;
            // FORMAT_STRING = 'Currency' and SOLVE_ORDER = 2 are written as values.
            properties[property] = Expression();
        }
        return new Definition(set, name, formula, properties, position);
    }

    Axis Axis(int number)
    {
        var nonEmpty = false;
        if (Is("NON") && Is("EMPTY", 1))
        {
            at += 2;
            nonEmpty = true;
        }
        var set = Expression();
        var having = Take("HAVING") ? Expression() : null;
        var properties = new List<string>();
        if (Is("DIMENSION") && Is("PROPERTIES", 1) || Is("PROPERTIES"))
        {
            Take("DIMENSION");
            at++;
            do
                properties.Add(Name());
            while (Take(","));
        }
        Need("ON");
        if (Take("AXIS"))
        {
            Need("(");
            number = Number();
            Need(")");
        }
        else if (Here.Kind == Kind.Number)
            number = Number();
        else
        {
            string[] names = ["COLUMNS", "ROWS", "PAGES", "CHAPTERS", "SECTIONS"];
            number = Array.FindIndex(names, Take);
            if (number < 0)
                throw Fault("An axis was expected");
        }
        return new Axis(nonEmpty, set, [.. properties], having, number);

        int Number() => Here.Kind == Kind.Number && int.TryParse(tokens[at++].Text, NumberStyles.None, CultureInfo.InvariantCulture, out var given) && given < 128 ? given : throw Fault("The number of an axis was expected");
    }

    // ------------------------------------------------------------------------------------------------- expressions

    readonly ref struct Level(Parser parser)
    {
        public void Dispose() => parser.depth--;
    }

    Level Deeper()
    {
        if (++depth > Deepest)
            throw new MdxException("The parts of the query stand in each other too deep.", Here.Position);
        return new Level(this);
    }

    Node Expression()
    {
        using var level = Deeper();
        var left = Conjunction();
        while (true)
        {
            var position = Here.Position;
            if (Take("OR"))
                left = new BinaryNode(Operator.Or, left, Conjunction(), position);
            else if (Take("XOR"))
                left = new BinaryNode(Operator.Xor, left, Conjunction(), position);
            else if (Is("AS") && Ahead(1).Kind is Kind.Quoted or Kind.Name)
            {
                // A set may be given a name where it stands: Generate({…} AS [s], … [s].Current …)
                at++;
                left = new NamedNode(left, tokens[at++].Text, position);
            }
            else
                return left;
        }
    }

    Node Conjunction()
    {
        var left = Negation();
        while (Here is var token && Take("AND"))
            left = new BinaryNode(Operator.And, left, Negation(), token.Position);
        return left;
    }

    Node Negation()
    {
        var position = Here.Position;
        if (!Take("NOT"))
            return Comparison();
        using var level = Deeper();
        return new NotNode(Negation(), position);
    }

    Node Comparison()
    {
        var left = Sum();
        while (true)
        {
            var position = Here.Position;
            Operator? found = Take("=") ? Operator.Equal : Take("<>") ? Operator.Unequal : Take("<=") ? Operator.LessOrEqual : Take(">=") ? Operator.GreaterOrEqual
                : Take("<") ? Operator.Less : Take(">") ? Operator.Greater : Take("IS") ? Operator.Is : null;
            if (found is not { } comparison)
                return left;
            left = new BinaryNode(comparison, left, Sum(), position);
        }
    }

    Node Sum()
    {
        var left = Product();
        while (true)
        {
            var position = Here.Position;
            if (Take("+"))
                left = new BinaryNode(Operator.Add, left, Product(), position);
            else if (Take("-"))
                left = new BinaryNode(Operator.Subtract, left, Product(), position);
            else
                return left;
        }
    }

    Node Product()
    {
        var left = Sign();
        while (true)
        {
            var position = Here.Position;
            if (Take("*"))
                left = new BinaryNode(Operator.Multiply, left, Sign(), position);
            else if (Take("/"))
                left = new BinaryNode(Operator.Divide, left, Sign(), position);
            else
                return left;
        }
    }

    Node Sign()
    {
        using var level = Deeper();
        var position = Here.Position;
        if (Take("-"))
            return new NegateNode(Sign(), position);
        if (Take("+"))
            return Sign();
        var left = Range();
        while (Here is var token && Take("^"))
            left = new BinaryNode(Operator.Power, left, Sign(), token.Position);
        return left;
    }

    Node Range()
    {
        var left = Suffixed();
        var position = Here.Position;
        return Take(":") ? new BinaryNode(Operator.Range, left, Suffixed(), position) : left;
    }

    Node Suffixed()
    {
        var node = Primary();
        while (true)
        {
            var position = Here.Position;
            if (Is("(") && node is not PathNode)
            {
                // A set's tuple by its number: {…}(0).
                node = new MemberNode(node, "Item", Arguments(), position);
                continue;
            }
            if (!Is(".") || node is PathNode)
                return node;
            at++;
            if (Here.Kind != Kind.Name)
                throw Fault("A name was expected");
            var name = tokens[at++].Text;
            node = new MemberNode(node, name, Is("(") ? Arguments() : null, position);
        }
    }

    Node?[] Arguments()
    {
        Need("(");
        var arguments = new List<Node?>();
        if (Take(")"))
            return [];
        while (true)
        {
            // An argument may be left out: DrilldownLevel(set, , , INCLUDE_CALC_MEMBERS)
            arguments.Add(Is(",") || Is(")") ? null : Expression());
            if (Take(")"))
                return [.. arguments];
            Need(",");
        }
    }

    Node Primary()
    {
        var token = Here;
        switch (token.Kind)
        {
            case Kind.Number:
                at++;
                if (long.TryParse(token.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var whole))
                    return new NumberNode(ModelValue.Of(whole), token.Position);
                return double.TryParse(token.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)
                    ? new NumberNode(ModelValue.Of(number), token.Position) : throw new MdxException($"{token.Text} is no number.", token.Position);
            case Kind.Text:
                at++;
                return new TextNode(token.Text, token.Position);
            case Kind.Sign when token.Text == "{":
            {
                at++;
                var items = new List<Node>();
                if (!Take("}"))
                {
                    do
                        items.Add(Expression());
                    while (Take(","));
                    Need("}");
                }
                return new SetNode([.. items], token.Position);
            }
            case Kind.Sign when token.Text == "(":
            {
                at++;
                var items = new List<Node>();
                do
                    items.Add(Expression());
                while (Take(","));
                Need(")");
                return new TupleNode([.. items], token.Position);
            }
            case Kind.Quoted or Kind.Key:
                return Named();
            case Kind.Name:
                if (Is("NULL"))
                {
                    at++;
                    return new NullNode(token.Position);
                }
                if ((Is("TRUE") || Is("FALSE")) && !Is(".", 1))
                    return new NumberNode(ModelValue.Of(tokens[at++].Text.Length == 4), token.Position);
                if (Is("CASE"))
                    return Case();
                if (Is("EXISTING"))
                {
                    at++;
                    return new ExistingNode(Range(), token.Position);
                }
                if (Is("(", 1))
                {
                    at++;
                    // Functions of Visual Basic may be called by their library's name: VBA!Left.
                    return new CallNode(token.Text[(token.Text.LastIndexOf('!') + 1)..], Arguments(), token.Position);
                }
                return Named();
            default:
                throw Fault("An expression was expected");
        }
    }

    Node Case()
    {
        var position = tokens[at++].Position;
        var of = Is("WHEN") ? null : Expression();
        var cases = new List<(Node, Node)>();
        while (Take("WHEN"))
        {
            var when = Expression();
            Need("THEN");
            cases.Add((when, Expression()));
        }
        var otherwise = Take("ELSE") ? Expression() : null;
        Need("END");
        return cases.Count == 0 ? throw new MdxException("CASE has no WHEN.", position) : new CaseNode(of, [.. cases], otherwise, position);
    }

    /// <summary>A path, and what is called with arguments behind it: [Dates].[Year].&amp;[2023].Lag(1).Name</summary>
    Node Named()
    {
        Node node = Path();
        while (true)
        {
            var position = Here.Position;
            if (Is("("))
            {
                // The last part of the path is the function; [Set](0) and [Set].Members(0) count in a set.
                if (node is PathNode { Segments: [.. var before, { Quoted: false, Key: false, Text: { } name }] } && before.Length > 0 && !name.Equals("Members", StringComparison.OrdinalIgnoreCase)
                    && !name.Equals("AllMembers", StringComparison.OrdinalIgnoreCase) && !name.Equals("Children", StringComparison.OrdinalIgnoreCase) && !name.Equals("Siblings", StringComparison.OrdinalIgnoreCase))
                    node = new MemberNode(new PathNode(before, node.Position), name, Arguments(), position);
                else
                    node = new MemberNode(node, "Item", Arguments(), position);
            }
            else if (node is not PathNode && Is(".") && Ahead(1).Kind == Kind.Name)
            {
                at++;
                var name = tokens[at++].Text;
                node = new MemberNode(node, name, Is("(") ? Arguments() : null, position);
            }
            else
                return node;
        }
    }

    PathNode Path()
    {
        var position = Here.Position;
        var segments = new List<Segment>();
        do
        {
            var token = Here;
            segments.Add(token.Kind switch
            {
                Kind.Quoted => new Segment(token.Text, true, false, token.Position),
                Kind.Name => new Segment(token.Text, false, false, token.Position),
                // Numbers may be names without brackets: [Year].2023
                Kind.Number when segments.Count > 0 => new Segment(token.Text, false, false, token.Position),
                Kind.Key when segments.Count > 0 => new Segment(token.Text.Length == 0 ? null : token.Text[1..], true, true, token.Position),
                _ => throw Fault("A name was expected"),
            });
            at++;
        }
        while (Take("."));
        return new PathNode([.. segments], position);
    }
}
