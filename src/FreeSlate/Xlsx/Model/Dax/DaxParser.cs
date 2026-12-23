using System.Globalization;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Reads formulas and queries. What binds most comes first: the power, the sign, multiplication and division, addition and subtraction, the
/// ampersand, the comparisons with IN, NOT, &amp;&amp;, ||. Operators of one rank work from left to right, only the power from right to left
/// (measured: 2^3^2 is 512). As files hold formulas: a comma between arguments, a point in numbers.
/// </summary>
sealed class DaxParser
{
    readonly string text;
    readonly List<Token> tokens;
    int at;

    /// <summary>How deep parentheses, functions and signs may nest: what is read is walked by code that calls itself.</summary>
    const int Deepest = 256;
    int depth;

    static readonly System.Buffers.SearchValues<char> plain = System.Buffers.SearchValues.Create("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_");

    DaxParser(string text)
    {
        this.text = text;
        tokens = DaxLexer.Read(text);
        tokens.RemoveAll(t => t.Kind is Lexeme.Space or Lexeme.Comment);
    }

    /// <summary>Reads the formula of a measure, a column or a table; an equals sign in front is passed over.</summary>
    public static Syntax Formula(string text)
    {
        var parser = new DaxParser(text);
        if (parser.Kind == Lexeme.Equal)
            parser.at++;
        var root = parser.Expression();
        parser.Finish();
        return root;
    }

    /// <summary>Reads a query: definitions and one or more tables to calculate.</summary>
    public static QuerySyntax Query(string text)
    {
        var parser = new DaxParser(text);
        var query = parser.WholeQuery();
        parser.Finish();
        return query;
    }

    Token Now => tokens[at];

    Lexeme Kind => tokens[at].Kind;

    Lexeme Following => at + 1 < tokens.Count ? tokens[at + 1].Kind : Lexeme.End;

    /// <summary>The end of the token before.</summary>
    int Behind => at == 0 ? 0 : tokens[at - 1].End;

    DaxWord Word => Kind == Lexeme.Word ? DaxWords.Of(Span(Now)) : DaxWord.None;

    ReadOnlySpan<char> Span(Token token) => text.AsSpan(token.Start, token.Length);

    string Text(Token token) => token.Kind == Lexeme.Word ? text.Substring(token.Start, token.Length) : DaxLexer.Inside(text, token);

    DaxException Wrong(string message) => new(DaxError.Syntax, message, Now.Start, Math.Max(Now.Length, Now.Start < text.Length ? 1 : 0));

    DaxException Unexpected() => Kind switch
    {
        Lexeme.End => Wrong("The formula ends too early."),
        Lexeme.Bad when text[Now.Start] is '"' or '\'' or '[' => Wrong($"The {(text[Now.Start] == '"' ? "text" : "name")} that begins here does not end."),
        Lexeme.Bad when text[Now.Start] == '/' => Wrong("The comment that begins here does not end."),
        _ => Wrong($"'{Span(Now)}' does not belong here."),
    };

    void Finish()
    {
        if (Kind != Lexeme.End)
            throw Unexpected();
    }

    Token Take(Lexeme kind, string what)
    {
        if (Kind != kind)
            throw Kind is Lexeme.End or Lexeme.Bad ? Unexpected() : Wrong($"{what} is missing before '{Span(Now)}'.");
        return tokens[at++];
    }

    void Take(DaxWord word)
    {
        if (Word != word)
            throw Wrong($"{word.ToString().ToUpperInvariant()} is missing.");
        at++;
    }

    bool Passed(Lexeme kind)
    {
        if (Kind != kind)
            return false;
        at++;
        return true;
    }

    bool Passed(DaxWord word)
    {
        if (Word != word)
            return false;
        at++;
        return true;
    }

    Syntax Expression()
    {
        if (++depth > Deepest)
            throw new DaxException(DaxError.Limit, "The formula nests too deeply.", Now.Start, Now.Length);
        try
        {
            return Word == DaxWord.Var ? Let() : Alternatives();
        }
        finally
        {
            depth--;
        }
    }

    /// <summary>VAR a = … VAR b = … RETURN ….</summary>
    LetSyntax Let()
    {
        var start = Now.Start;
        var variables = new List<VariableSyntax>();
        while (Word == DaxWord.Var)
            variables.Add(Variable());
        Take(DaxWord.Return);
        var body = Expression();
        return new LetSyntax(start, Behind, [.. variables], body);
    }

    VariableSyntax Variable()
    {
        var start = Now.Start;
        at++;
        var name = Take(Lexeme.Word, "The name of the variable");
        // Letters without accents, digits and underscores: "größe" is refused (measured), and so is a name with a point.
        if (Span(name).ContainsAnyExcept(plain))
            throw new DaxException(DaxError.Syntax, $"A variable cannot be called '{Span(name)}'.", name.Start, name.Length);
        Take(Lexeme.Equal, "'='");
        var value = Expression();
        return new VariableSyntax(start, Behind, Text(name), name.Start, value);
    }

    Syntax Alternatives()
    {
        var first = Conditions();
        return Kind == Lexeme.Or ? Chain(first, static kind => kind == Lexeme.Or ? Operator.Or : null, Conditions) : first;
    }

    Syntax Conditions()
    {
        var first = Negation();
        return Kind == Lexeme.And ? Chain(first, static kind => kind == Lexeme.And ? Operator.And : null, Negation) : first;
    }

    Syntax Negation()
    {
        if (Word != DaxWord.Not)
            return Comparison();
        var start = Now.Start;
        at++;
        if (++depth > Deepest)
            throw new DaxException(DaxError.Limit, "The formula nests too deeply.", start, 3);
        var operand = Negation();
        depth--;
        return new UnarySyntax(start, Behind, Operator.Not, operand);
    }

    Syntax Comparison()
    {
        var first = Joined();
        return Compares(Kind) != null || Word == DaxWord.In ? Chain(first, Compares, Joined) : first;
    }

    static Operator? Compares(Lexeme kind) => kind switch
    {
        Lexeme.Equal => Operator.Equal,
        Lexeme.StrictEqual => Operator.StrictEqual,
        Lexeme.NotEqual => Operator.NotEqual,
        Lexeme.Less => Operator.Less,
        Lexeme.LessEqual => Operator.LessEqual,
        Lexeme.Greater => Operator.Greater,
        Lexeme.GreaterEqual => Operator.GreaterEqual,
        _ => null,
    };

    Syntax Joined()
    {
        var first = Sum();
        return Kind == Lexeme.Join ? Chain(first, static kind => kind == Lexeme.Join ? Operator.Join : null, Sum) : first;
    }

    Syntax Sum()
    {
        var first = Product();
        return Kind is Lexeme.Plus or Lexeme.Minus
            ? Chain(first, static kind => kind == Lexeme.Plus ? Operator.Add : kind == Lexeme.Minus ? Operator.Subtract : null, Product)
            : first;
    }

    Syntax Product()
    {
        var first = Signed();
        return Kind is Lexeme.Times or Lexeme.Divide
            ? Chain(first, static kind => kind == Lexeme.Times ? Operator.Multiply : kind == Lexeme.Divide ? Operator.Divide : null, Signed)
            : first;
    }

    Syntax Chain(Syntax first, Func<Lexeme, Operator?> op, Func<Syntax> operand)
    {
        var rest = new List<(Operator, int, Syntax)>();
        while ((op(Kind) ?? (Word == DaxWord.In && op == Compares ? Operator.In : null)) is { } found)
        {
            var place = Now.Start;
            at++;
            rest.Add((found, place, operand()));
        }
        return new ChainSyntax(first.Start, Behind, first, [.. rest]);
    }

    /// <summary>Signs, which bind less than the power: -2^2 is -4.</summary>
    Syntax Signed()
    {
        if (Kind is not (Lexeme.Plus or Lexeme.Minus))
            return Power();
        var start = Now.Start;
        var op = Kind == Lexeme.Minus ? Operator.Minus : Operator.Plus;
        at++;
        if (++depth > Deepest)
            throw new DaxException(DaxError.Limit, "The formula nests too deeply.", start, 1);
        var operand = Signed();
        depth--;
        return new UnarySyntax(start, Behind, op, operand);
    }

    /// <summary>A power; what stands behind ^ may have a sign of its own (2^-1) and be a power itself.</summary>
    Syntax Power()
    {
        var first = Primary();
        if (Kind != Lexeme.Power)
            return first;
        var place = Now.Start;
        at++;
        if (++depth > Deepest)
            throw new DaxException(DaxError.Limit, "The formula nests too deeply.", place, 1);
        var exponent = Signed();
        depth--;
        return new ChainSyntax(first.Start, Behind, first, [(Operator.Power, place, exponent)]);
    }

    Syntax Primary()
    {
        var token = Now;
        switch (token.Kind)
        {
            case Lexeme.Number:
                at++;
                return new ConstantSyntax(token.Start, token.End, Number(token));
            case Lexeme.Text:
                at++;
                return new ConstantSyntax(token.Start, token.End, ModelValue.Of(DaxLexer.Inside(text, token)));
            case Lexeme.Date:
                at++;
                return new ConstantSyntax(token.Start, token.End, Date(token));
            case Lexeme.Parameter:
                at++;
                return new ParameterSyntax(token.Start, token.End, text[(token.Start + 1)..token.End]);
            case Lexeme.Bracketed:
                at++;
                return new NameSyntax(token.Start, token.End, null, Text(token), false);
            case Lexeme.Quoted:
                return Name();
            case Lexeme.OpenBrace:
                return Rows();
            case Lexeme.Open:
                return Parentheses();
            case Lexeme.Word:
                switch (Word)
                {
                    case DaxWord.True or DaxWord.False:
                        {
                            var value = ModelValue.Of(Word == DaxWord.True);
                            at++;
                            if (Kind == Lexeme.Open && Following == Lexeme.Close)
                                at += 2;
                            return new ConstantSyntax(token.Start, Behind, value);
                        }
                    case DaxWord.Not:
                        return Negation();
                    case DaxWord.Var:
                        // 1 + VAR a = 1 RETURN a (measured); all that follows belongs to it.
                        return Expression();
                    case DaxWord.Asc or DaxWord.Desc:
                        return Direction();
                    case DaxWord.Rows or DaxWord.Columns or DaxWord.RowPages when Following == Lexeme.Word && IsAxis(tokens[at + 1]):
                        return Axes();
                    case DaxWord.None or DaxWord.Function or >= DaxWord.With:
                        return Following == Lexeme.Open ? Call() : Name();
                    case DaxWord.Table or DaxWord.Column or DaxWord.Measure when Following is Lexeme.Comma or Lexeme.Close:
                        // NAMEOF(Sales[Qty], TABLE): there they say what is asked for.
                        return Name();
                }
                break;
        }
        throw Unexpected();
    }

    /// <summary>A number: a whole one of 64 bits where it is written without point and exponent and is not too large, else a decimal one.</summary>
    ModelValue Number(Token token)
    {
        var written = Span(token);
        if (written.IndexOfAny('.', 'e', 'E') < 0 && long.TryParse(written, NumberStyles.None, CultureInfo.InvariantCulture, out var whole))
            return ModelValue.Of(whole);
        var number = double.Parse(written, NumberStyles.Float, CultureInfo.InvariantCulture);
        if (!double.IsFinite(number))
            throw new DaxException(DaxError.Syntax, "The number is too large.", token.Start, token.Length);
        return ModelValue.Of(number);
    }

    ModelValue Date(Token token) =>
        DaxDates.Literal(DaxLexer.Inside(text, token)) is { } days ? ModelValue.OfDate(days)
            : throw new DaxException(DaxError.Syntax, "A date is written dt\"2024-01-31\" or dt\"2024-01-31T12:30:00\".", token.Start, token.Length);

    /// <summary>A table, a column of a table, or a variable.</summary>
    NameSyntax Name()
    {
        var token = Now;
        var name = Text(token);
        at++;
        if (Kind != Lexeme.Bracketed)
            return new NameSyntax(token.Start, token.End, name, null, token.Kind == Lexeme.Quoted);
        var column = Text(Now);
        at++;
        return NoWord(new NameSyntax(token.Start, Behind, name, column, token.Kind == Lexeme.Quoted), token);
    }

    /// <summary>Refuses a table's name that is a word of the language and stands without quotation marks (measured).</summary>
    NameSyntax NoWord(NameSyntax name, Token token) => name.Quoted || DaxWords.IsPlain(name.Table!, false) ? name
        : throw new DaxException(DaxError.Syntax, $"{name.Table} is a word of the language: the table is written '{name.Table}'.", token.Start, token.Length);

    /// <summary>( expression ), or several values that belong together: ( a, b ).</summary>
    Syntax Parentheses()
    {
        var start = Now.Start;
        at++;
        var first = Expression();
        if (Kind != Lexeme.Comma)
        {
            Take(Lexeme.Close, "')'");
            return first;
        }
        var items = new List<Syntax> { first };
        while (Passed(Lexeme.Comma))
            items.Add(Expression());
        Take(Lexeme.Close, "')'");
        return new TupleSyntax(start, Behind, [.. items]);
    }

    /// <summary>ASC or DESC among the arguments of a function; for the window functions with what becomes of blanks: DESC BLANKS LAST.</summary>
    NameSyntax Direction()
    {
        var start = Now;
        var word = Text(start);
        at++;
        if (Kind == Lexeme.Word && Span(Now).Equals("BLANKS", StringComparison.OrdinalIgnoreCase) && Following == Lexeme.Word)
        {
            word += " BLANKS " + Text(tokens[at + 1]);
            at += 2;
        }
        return new NameSyntax(start.Start, Behind, word, null, false);
    }

    bool IsAxis(Token token) => DaxWords.Of(Span(token)) is DaxWord.Rows or DaxWord.Columns or DaxWord.RowPages;

    /// <summary>Several axes of a visual one after the other: ROWS COLUMNS.</summary>
    NameSyntax Axes()
    {
        var start = Now.Start;
        var words = new List<string>();
        while (Kind == Lexeme.Word && IsAxis(Now))
            words.Add(Text(tokens[at++]));
        return new NameSyntax(start, Behind, string.Join(' ', words), null, false);
    }

    RowsSyntax Rows()
    {
        var start = Now.Start;
        at++;
        var rows = new List<Syntax>();
        // Braces with nothing between them can be read, and fail when they are calculated (measured).
        if (Kind != Lexeme.CloseBrace)
        {
            do
                rows.Add(Expression());
            while (Passed(Lexeme.Comma));
        }
        Take(Lexeme.CloseBrace, "'}'");
        return new RowsSyntax(start, Behind, [.. rows]);
    }

    CallSyntax Call()
    {
        var name = Now;
        at += 2;
        var arguments = new List<Syntax?>();
        if (!Passed(Lexeme.Close))
        {
            while (true)
            {
                arguments.Add(Kind is Lexeme.Comma or Lexeme.Close ? null : Expression());
                if (Passed(Lexeme.Close))
                    break;
                Take(Lexeme.Comma, "A comma or ')'");
            }
        }
        return new CallSyntax(name.Start, Behind, Text(name), name.Length, [.. arguments]);
    }

    QuerySyntax WholeQuery()
    {
        var start = Now.Start;
        var definitions = new List<DefinitionSyntax>();
        if (Passed(DaxWord.Define))
        {
            while (Word is DaxWord.Measure or DaxWord.Column or DaxWord.Table or DaxWord.Var or DaxWord.Function)
                definitions.Add(Definition());
            if (definitions.Count == 0)
                throw Wrong("DEFINE needs a measure, a column, a table, a variable or a function.");
        }
        var evaluations = new List<EvaluateSyntax>();
        do
        {
            evaluations.Add(Evaluation());
            // A semicolon may end the query (measured).
            if (Kind == Lexeme.Semicolon && Following == Lexeme.End)
                at++;
        }
        while (Kind != Lexeme.End);
        return new QuerySyntax(start, Behind, [.. definitions], [.. evaluations]);
    }

    DefinitionSyntax Definition()
    {
        var start = Now.Start;
        var kind = Word;
        switch (kind)
        {
            case DaxWord.Var:
                {
                    var variable = Variable();
                    return new SharedVariableSyntax(start, Behind, variable);
                }
            case DaxWord.Function:
                return Function();
        }
        at++;
        if (Kind is not (Lexeme.Word or Lexeme.Quoted))
            throw Kind is Lexeme.End or Lexeme.Bad ? Unexpected() : Wrong("The name of a table is missing.");
        var first = Now;
        var name = NoWord(Name(), first);
        if (name.Column == null != (kind == DaxWord.Table))
            throw new DaxException(DaxError.Syntax, kind == DaxWord.Table ? "A table has a name without brackets." : "The name is written Table[Name].", name.Start, name.Length);
        Take(Lexeme.Equal, "'='");
        var value = Expression();
        var shape = kind == DaxWord.Table && Word == DaxWord.With ? Shape() : null;
        return new ObjectSyntax(start, Behind, kind, name, value) { Shape = shape };
    }

    FunctionSyntax Function()
    {
        var start = Now.Start;
        at++;
        var name = Text(Take(Lexeme.Word, "The name of the function"));
        Take(Lexeme.Equal, "'='");
        Take(Lexeme.Open, "'('");
        var parameters = new List<ParameterDefinition>();
        if (!Passed(Lexeme.Close))
        {
            do
            {
                var parameter = Text(Take(Lexeme.Word, "The name of a parameter"));
                var hints = new List<string>();
                if (Passed(Lexeme.Colon))
                {
                    while (Kind == Lexeme.Word)
                        hints.Add(Text(tokens[at++]));
                }
                parameters.Add(new ParameterDefinition(parameter, [.. hints], Passed(Lexeme.Equal) ? Expression() : null));
            }
            while (Passed(Lexeme.Comma));
            Take(Lexeme.Close, "')'");
        }
        Take(Lexeme.Arrow, "'=>'");
        var body = Expression();
        return new FunctionSyntax(start, Behind, name, [.. parameters], body);
    }

    /// <summary>
    /// WITH VISUAL SHAPE AXIS ROWS GROUP … TOTAL … ORDER BY … AXIS COLUMNS … DENSIFY "…": which columns of a table stand on the axes of a
    /// visual, for the visual calculations among the query's columns.
    /// </summary>
    ShapeSyntax Shape()
    {
        var start = Now.Start;
        at++;
        Take(DaxWord.Visual);
        Take(DaxWord.Shape);
        var axes = new List<AxisSyntax>();
        while (Passed(DaxWord.Axis))
        {
            if (!IsAxis(Now))
                throw Wrong("ROWS, COLUMNS or ROWPAGES is missing.");
            var name = Text(tokens[at++]).ToUpperInvariant();
            var groups = new List<AxisGroup>();
            while (Passed(DaxWord.Group))
            {
                var columns = new List<NameSyntax>();
                do
                    columns.Add(Column());
                while (Passed(Lexeme.Comma));
                groups.Add(new AxisGroup(columns, Passed(DaxWord.Total) ? Column() : null));
            }
            axes.Add(new AxisSyntax(name, groups, OrderBy()));
        }
        if (axes.Count == 0)
            throw Wrong("AXIS is missing.");
        string? densify = null;
        if (Passed(DaxWord.Densify))
            densify = Text(Take(Lexeme.Text, "The name of the column that tells added rows"));
        return new ShapeSyntax(start, Behind, axes, densify);
    }

    NameSyntax Column()
    {
        if (Kind == Lexeme.Bracketed)
        {
            var token = tokens[at++];
            return new NameSyntax(token.Start, token.End, null, Text(token), false);
        }
        if (Kind is Lexeme.Word or Lexeme.Quoted && Following == Lexeme.Bracketed)
            return Name();
        throw Wrong("The name of a column is missing.");
    }

    OrderSyntax[] OrderBy()
    {
        if (!Passed(DaxWord.Order))
            return [];
        Take(DaxWord.By);
        var keys = new List<OrderSyntax>();
        do
        {
            var key = Expression();
            var descending = Word == DaxWord.Desc;
            if (descending || Word == DaxWord.Asc)
                at++;
            keys.Add(new OrderSyntax(key, descending));
        }
        while (Passed(Lexeme.Comma));
        return [.. keys];
    }

    EvaluateSyntax Evaluation()
    {
        var start = Now.Start;
        Take(DaxWord.Evaluate);
        var table = Expression();
        var order = OrderBy();
        var startAt = new List<Syntax>();
        if (Word == DaxWord.Start)
        {
            if (order.Length == 0)
                throw Wrong("START AT needs an ORDER BY before it.");
            at++;
            Take(DaxWord.At);
            do
                startAt.Add(Expression());
            while (Passed(Lexeme.Comma));
            if (startAt.Count > order.Length)
                throw new DaxException(DaxError.Syntax, "START AT has more values than ORDER BY has keys.", startAt[order.Length].Start, startAt[order.Length].Length);
        }
        return new EvaluateSyntax(start, Behind, table, order, [.. startAt]);
    }
}
