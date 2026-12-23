namespace FreeSlate.Xlsx.Queries;

/// <summary>A variable of a let expression: the piece that names it and where its expression stands.</summary>
readonly record struct MVariable(MToken Name, int Start, int End);

/// <summary>
/// Which names an expression of the language M uses, and what each of them means: a variable of a let expression, a
/// parameter of a function or a field of a record that the expression defines itself, or something from outside, as another
/// query of the workbook. Field names ([Qty], [Qty = 1]) and the names of the language's own types are none.
/// </summary>
sealed class MNames
{
    /// <summary>A name used. <see cref="Declared"/> is the place of the name that defines it, -1 for one from outside, <see cref="Member"/> for a member of a section (Section1!Sales).</summary>
    public struct Use
    {
        public MToken Token;
        public int Declared;
        public bool Inclusive;
    }

    public const int Outside = -1, Member = -2;

    /// <summary>Expressions within expressions Excel's language has no bound for; a text that goes deeper is not read.</summary>
    const int Deepest = 250;

    readonly string text;
    readonly List<MToken> tokens;
    int at;

    MNames(string text, List<MToken> tokens) => (this.text, this.tokens) = (text, tokens);

    /// <summary>The names used, in their order.</summary>
    public List<Use> Uses { get; } = [];

    /// <summary>The variables of the let expression the text is; null where it is another one.</summary>
    public List<MVariable>? Variables { get; private set; }

    /// <summary>Whether the expression is a function: (x) => ….</summary>
    public bool IsFunction { get; private set; }

    /// <summary>Where the expression behind the word in stands; both 0 where the text is no let expression.</summary>
    public (int Start, int End) Result { get; private set; }

    /// <summary>Reads an expression; null for a text that is none.</summary>
    public static MNames? Read(string text)
    {
        if (MLexer.Read(text, out _) is not { } tokens)
            return null;
        var names = new MNames(text, tokens);
        try
        {
            names.Expression(0, outer: true);
            return names.Now.Kind == MTokenKind.End ? names : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    MToken Now => tokens[at];

    MToken Next => tokens[Math.Min(at + 1, tokens.Count - 1)];

    MToken Take()
    {
        var token = tokens[at];
        if (at < tokens.Count - 1)
            at++;
        return token;
    }

    bool Taken(string sign)
    {
        if (!Now.Is(sign))
            return false;
        Take();
        return true;
    }

    void Expect(string sign)
    {
        if (!Taken(sign))
            throw new FormatException($"'{sign}' is missing.");
    }

    /// <summary>
    /// An expression: values with operators between them. Which of the operators binds more closely says nothing about the
    /// names, so that they are read in a row.
    /// </summary>
    void Expression(int depth, bool outer = false)
    {
        if (depth > Deepest)
            throw new FormatException("The expression has too many levels.");
        while (true)
        {
            while (Value(depth, outer))
                outer = false;
            outer = false;
            while (Now.Is("as") || Now.Is("is"))
            {
                Take();
                Primitive();
            }
            if (Now is { Kind: MTokenKind.Name, Value: "catch" } && Next.Is("("))
                Take();
            else if (!Operator())
                return;
        }
    }

    /// <summary>Goes past an operator between two values, if there is one.</summary>
    bool Operator()
    {
        if (Now.Kind == MTokenKind.Keyword && Now.Value is "and" or "or" or "meta" or "otherwise" || Now.Kind == MTokenKind.Sign && Now.Value is "+" or "-" or "*" or "/" or "&" or "=" or "<>" or "<" or ">" or "<=" or ">=" or "??")
        {
            Take();
            return true;
        }
        return false;
    }

    /// <summary>A type behind as and is: one of the language's own, or none that is null too.</summary>
    void Primitive()
    {
        if (Now is { Kind: MTokenKind.Name, Value: "nullable" })
            Take();
        if (Now.Kind is not (MTokenKind.Name or MTokenKind.Keyword))
            throw new FormatException("A type is missing.");
        Take();
    }

    /// <summary>One value with what is asked of it: Source{0}[Data](1). Whether another value has to follow, as behind a sign or behind else.</summary>
    bool Value(int depth, bool outer)
    {
        var token = Now;
        switch (token.Kind)
        {
            case MTokenKind.Literal or MTokenKind.Text:
                Take();
                break;
            case MTokenKind.Name:
                Take();
                if (Now.Is("!") && Next.Kind == MTokenKind.Name)
                {
                    Take();
                    Uses.Add(new Use { Token = Take(), Declared = Member });
                }
                else
                    Uses.Add(new Use { Token = token, Declared = Outside });
                break;
            case MTokenKind.Keyword:
                switch (token.Value)
                {
                    case "each" or "error" or "try" or "not":
                        Take();
                        return true;
                    case "if":
                        Take();
                        Expression(depth + 1);
                        Expect("then");
                        Expression(depth + 1);
                        Expect("else");
                        return true;
                    case "let":
                        Let(depth, outer);
                        return false;
                    case "type":
                        Take();
                        Type(depth + 1);
                        break;
                    case "true" or "false" or "null" or ['#', ..]:
                        Take();
                        break;
                    default:
                        throw new FormatException($"'{token.Value}' is no value.");
                }
                break;
            case MTokenKind.Sign:
                switch (token.Value)
                {
                    case "+" or "-":
                        Take();
                        return true;
                    case "@":
                        Take();
                        if (Now.Kind != MTokenKind.Name)
                            throw new FormatException("A name is missing.");
                        Uses.Add(new Use { Token = Take(), Declared = Outside, Inclusive = true });
                        break;
                    case "(":
                        if (BeginsFunction())
                        {
                            Function(depth);
                            IsFunction |= outer && Now.Kind == MTokenKind.End;
                            return false;
                        }
                        Take();
                        Expression(depth + 1);
                        Expect(")");
                        break;
                    case "{":
                        Take();
                        Items(depth, "}");
                        break;
                    case "[":
                        Fields(depth, false);
                        break;
                    case "...":
                        Take();
                        break;
                    default:
                        throw new FormatException($"'{token.Value}' is no value.");
                }
                break;
            default:
                throw new FormatException("A value is missing.");
        }
        After(depth);
        return false;
    }

    /// <summary>What is asked of a value: a function called, an item, a field.</summary>
    void After(int depth)
    {
        while (Now.Kind == MTokenKind.Sign)
        {
            switch (Now.Value)
            {
                case "(":
                    Take();
                    Items(depth, ")");
                    break;
                case "{":
                    Take();
                    Items(depth, "}");
                    break;
                case "[":
                    Fields(depth, true);
                    break;
                case "?":
                    Take();
                    break;
                default:
                    return;
            }
        }
    }

    /// <summary>Expressions up to a closing sign, with commas between them; 1..3 in a list.</summary>
    void Items(int depth, string close)
    {
        if (Taken(close))
            return;
        while (true)
        {
            Expression(depth + 1);
            if (Taken("..") || Taken(","))
                continue;
            Expect(close);
            return;
        }
    }

    /// <summary>
    /// What stands in square brackets: a record's fields, each a name and an expression that sees the other fields; or the
    /// name of a field asked for, or names in brackets of their own.
    /// </summary>
    void Fields(int depth, bool asked)
    {
        Expect("[");
        if (Taken("]"))
            return;
        if (Now.Is("["))
        {
            // Several fields: [[A], [B]].
            while (true)
            {
                Expect("[");
                FieldName();
                Expect("]");
                Taken("?");
                if (!Taken(","))
                    break;
            }
            Expect("]");
            return;
        }
        var name = FieldName();
        if (Taken("]"))
            return;
        if (asked)
            throw new FormatException("']' is missing.");
        var (from, fields) = (Uses.Count, new List<(MToken Name, int From, int To)>());
        while (true)
        {
            Expect("=");
            var first = Uses.Count;
            Expression(depth + 1);
            fields.Add((name, first, Uses.Count));
            if (!Taken(","))
                break;
            name = FieldName();
        }
        Expect("]");
        Resolve(from, fields);
    }

    /// <summary>
    /// The name of a field, which may be of several words (Base Line): all up to an equals sign, a comma or the bracket.
    /// </summary>
    MToken FieldName()
    {
        var (first, count, last) = (Now, 0, Now);
        while (Now.Kind is MTokenKind.Name or MTokenKind.Keyword or MTokenKind.Literal)
        {
            last = Take();
            count++;
        }
        if (count == 0)
            throw new FormatException("The name of a field is missing.");
        return count == 1 ? first : first with { Length = last.End - first.Start, Value = text[first.Start..last.End] };
    }

    /// <summary>Whether an opening parenthesis begins the parameters of a function: its closing one is followed by => or by a type.</summary>
    bool BeginsFunction()
    {
        var depth = 0;
        for (var i = at; i < tokens.Count; i++)
        {
            if (tokens[i].Kind != MTokenKind.Sign)
                continue;
            if (tokens[i].Value is "(" or "[" or "{")
                depth++;
            else if (tokens[i].Value is ")" or "]" or "}" && --depth == 0)
            {
                var after = tokens[Math.Min(i + 1, tokens.Count - 1)];
                if (after.Is("=>"))
                    return true;
                if (!after.Is("as"))
                    return false;
                // (x) as number => x, but (x) as number alone is a value held to be of a type.
                i += 2;
                if (i < tokens.Count && tokens[i] is { Kind: MTokenKind.Name, Value: "nullable" })
                    i++;
                return i + 1 < tokens.Count && tokens[i + 1].Is("=>");
            }
        }
        return false;
    }

    void Function(int depth)
    {
        Expect("(");
        var parameters = new List<(MToken, int, int)>();
        while (!Now.Is(")"))
        {
            if (Now is { Kind: MTokenKind.Name, Value: "optional" } && Next.Kind == MTokenKind.Name)
                Take();
            if (Now.Kind != MTokenKind.Name)
                throw new FormatException("The name of a parameter is missing.");
            parameters.Add((Take(), -1, -1));
            if (Taken("as"))
                Primitive();
            if (!Taken(","))
                break;
        }
        Expect(")");
        if (Taken("as"))
            Primitive();
        Expect("=>");
        var from = Uses.Count;
        Expression(depth + 1);
        Resolve(from, parameters);
    }

    void Let(int depth, bool outer)
    {
        Expect("let");
        var (from, variables, places) = (Uses.Count, new List<(MToken, int, int)>(), new List<MVariable>());
        while (true)
        {
            if (Now.Kind != MTokenKind.Name)
                throw new FormatException("The name of a variable is missing.");
            var name = Take();
            Expect("=");
            var (first, start) = (Uses.Count, Now.Start);
            Expression(depth + 1);
            variables.Add((name, first, Uses.Count));
            places.Add(new MVariable(name, start, tokens[at - 1].End));
            if (!Taken(","))
                break;
        }
        Expect("in");
        var result = Now.Start;
        Expression(depth + 1);
        Resolve(from, variables);
        if (outer && Now.Kind == MTokenKind.End)
            (Variables, Result) = (places, (result, tokens[at - 1].End));
    }

    /// <summary>
    /// The names used since a place that are defined by the names given. In its own expression a name means what it means
    /// outside, unless an @ stands before it.
    /// </summary>
    void Resolve(int from, List<(MToken Name, int From, int To)> defined)
    {
        if (Uses.Count == from)
            return;
        var known = new Dictionary<string, (int Start, int From, int To)>(StringComparer.Ordinal);
        foreach (var (name, first, last) in defined)
            known.TryAdd(name.Value, (name.Start, first, last));
        for (var i = from; i < Uses.Count; i++)
        {
            var use = Uses[i];
            if (use.Declared != Outside || !known.TryGetValue(use.Token.Value, out var found) || !use.Inclusive && i >= found.From && i < found.To)
                continue;
            use.Declared = found.Start;
            Uses[i] = use;
        }
    }

    /// <summary>
    /// A type behind the word type: one of the language's own (number, table, nullable text), one of a list, a record, a
    /// table's rows or a function, or an expression that gives one (Int64.Type).
    /// </summary>
    void Type(int depth)
    {
        if (depth > Deepest)
            throw new FormatException("The type has too many levels.");
        while (Now is { Kind: MTokenKind.Name, Value: "nullable" })
            Take();
        if (Now.Is("{"))
        {
            Take();
            Type(depth + 1);
            Expect("}");
            return;
        }
        if (Now.Is("["))
        {
            Rows(depth);
            return;
        }
        if (Now is { Kind: MTokenKind.Name, Value: "table" })
        {
            Take();
            if (Now.Is("["))
                Rows(depth);
            else if (Now.Kind == MTokenKind.Name || Now.Is("(") || Now.Is("@"))
                Value(depth, false);
            return;
        }
        if (Now is { Kind: MTokenKind.Name, Value: "function" } && Next.Is("("))
        {
            Take();
            Take();
            while (!Now.Is(")"))
            {
                if (Now is { Kind: MTokenKind.Name, Value: "optional" } && Next.Kind == MTokenKind.Name)
                    Take();
                Take();
                if (Taken("as"))
                    Type(depth + 1);
                if (!Taken(","))
                    break;
            }
            Expect(")");
            Expect("as");
            Type(depth + 1);
            return;
        }
        if (Now.Kind == MTokenKind.Name && primitives.Contains(Now.Value) || Now.Kind == MTokenKind.Keyword && Now.Value is "null" or "type")
        {
            Take();
            return;
        }
        Value(depth, false);
    }

    static readonly HashSet<string> primitives =
    [
        "any", "anynonnull", "binary", "date", "datetime", "datetimezone", "duration", "function", "list", "logical", "none", "number", "record", "table",
        "text", "time",
    ];

    /// <summary>The fields of a record's type or a table's rows: [A = number, optional B = text, ...].</summary>
    void Rows(int depth)
    {
        Expect("[");
        if (Taken("]"))
            return;
        while (true)
        {
            if (Taken("..."))
                break;
            if (Now is { Kind: MTokenKind.Name, Value: "optional" } && Next.Kind is MTokenKind.Name or MTokenKind.Keyword)
                Take();
            FieldName();
            if (Taken("="))
                Type(depth + 1);
            if (!Taken(","))
                break;
        }
        Expect("]");
    }
}
