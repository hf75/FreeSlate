namespace FreeSlate.Mashup.Syntax;

/// <summary>
/// Reads the tokens of a text as expressions and sections, by the grammar of the language's specification ("Power Query
/// M language specification", consolidated grammar) and with what Excel takes beyond it. Stops at the first place that
/// does not fit.
/// </summary>
sealed class MashupParser
{
    readonly MashupLexer lexer;
    readonly string text;
    int depth;

    /// <summary>
    /// How deep expressions may be nested in each other. No formula anybody writes comes near; a text made to exhaust the
    /// stack does.
    /// </summary>
    const int Deepest = 4000;

    MashupParser(string text)
    {
        this.text = text;
        lexer = new MashupLexer(text);
        lexer.Read();
    }

    /// <summary>A text as one expression.</summary>
    public static MashupExpression ReadExpression(string text)
    {
        var parser = new MashupParser(text);
        var expression = parser.Expression();
        parser.Expect(Token.End, "The expression ends here, and something follows it.");
        return expression;
    }

    /// <summary>A text as a section document or as one expression, whichever it is.</summary>
    public static MashupNode ReadDocument(string text)
    {
        var parser = new MashupParser(text);
        if (parser.StartsSection())
            return parser.Section();
        var expression = parser.Expression();
        parser.Expect(Token.End, "The expression ends here, and something follows it.");
        return expression;
    }

    /// <summary>Whether a text begins as a section document does, whatever follows.</summary>
    public static bool IsSection(string text)
    {
        try
        {
            return new MashupParser(text).StartsSection();
        }
        catch (MashupSyntaxException)
        {
            return false;
        }
    }

    MashupSyntaxException Wrong(string message) => new(text, lexer.Start, lexer.End, message);

    Token Kind => lexer.Kind;

    void Expect(Token kind, string message)
    {
        if (Kind != kind)
            throw Wrong(message);
    }

    /// <summary>Goes over a token that has to be there; gives its end.</summary>
    int Take(Token kind, string message)
    {
        Expect(kind, message);
        var end = lexer.End;
        lexer.Read();
        return end;
    }

    bool TakeIf(Token kind)
    {
        if (Kind != kind)
            return false;
        lexer.Read();
        return true;
    }

    /// <summary>Goes over a comma, behind which something has to follow: where the closing sign stands there, it is the comma that is wrong.</summary>
    bool TakeComma(Token close)
    {
        if (Kind != Token.Comma)
            return false;
        var (start, end) = (lexer.Start, lexer.End);
        lexer.Read();
        return Kind != close ? true : throw new MashupSyntaxException(text, start, end, "Nothing follows the comma.");
    }

    /// <summary>A name that is used once in its section, its record, its let or its list of parameters.</summary>
    void Once(HashSet<string> names, NameNode name)
    {
        if (!names.Add(name.Name))
            throw new MashupSyntaxException(text, name.Start, name.End, $"The name \"{name.Name}\" is there twice.");
    }

    static T At<T>(T node, int start, int end) where T : MashupNode
    {
        (node.Start, node.End) = (start, end);
        return node;
    }

    // --- Sections -------------------------------------------------------------------------------------------------

    /// <summary>Whether the document is a section: the word stands first, or behind a record of attributes.</summary>
    bool StartsSection()
    {
        if (Kind == Token.Section)
            return true;
        if (Kind != Token.OpenBracket)
            return false;
        var back = lexer.Start;
        try
        {
            Primary();
            return Kind == Token.Section;
        }
        catch (MashupSyntaxException)
        {
            return false;
        }
        finally
        {
            Back(back);
        }
    }

    void Back(int position)
    {
        lexer.Position = position;
        lexer.Read();
    }

    SectionNode Section()
    {
        var start = lexer.Start;
        var attributes = Attributes();
        Take(Token.Section, "A section begins with the word section.");
        var name = Kind == Token.Name ? Name() : null;
        var end = Take(Token.Semicolon, "A semicolon follows the name of a section.");
        var members = new List<SectionMember>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        while (Kind != Token.End)
        {
            var from = lexer.Start;
            var given = Attributes();
            var shared = TakeIf(Token.Shared);
            var member = Name();
            Once(names, member);
            Take(Token.Equal, "An equal sign follows the name of a member.");
            var value = Expression();
            end = Take(Token.Semicolon, "A semicolon ends the member of a section.");
            members.Add(At(new SectionMember(given, shared, member, value), from, end));
        }
        return At(new SectionNode(attributes, name, members), start, end);
    }

    RecordExpression? Attributes() =>
        Kind != Token.OpenBracket ? null : Primary() as RecordExpression ?? throw Wrong("A record of attributes stands before a section or a member.");

    NameNode Name()
    {
        Expect(Token.Name, "A name is missing here.");
        var name = At(new NameNode(lexer.Text, lexer.Quoted), lexer.Start, lexer.End);
        lexer.Read();
        return name;
    }

    // --- Expressions ----------------------------------------------------------------------------------------------

    MashupExpression Expression()
    {
        if (++depth > Deepest)
            throw Wrong("The expressions are nested too deeply.");
        try
        {
            // Nested thousands deep the reading goes on with a stack of its own (or ends where there is none).
            return DeepStack.IsLow ? DeepStack.Go(ExpressionHere, () => Wrong("The expressions are nested too deeply.")) : ExpressionHere();
        }
        finally
        {
            depth--;
        }
    }

    MashupExpression ExpressionHere()
    {
        var start = lexer.Start;
        switch (Kind)
        {
            case Token.Let:
                return Let();
            case Token.If:
            {
                lexer.Read();
                var condition = Expression();
                Take(Token.Then, "The word then is missing here.");
                var then = Expression();
                Take(Token.Else, "The word else is missing here.");
                var other = Expression();
                return At(new IfExpression(condition, then, other), start, other.End);
            }
            case Token.Each:
            {
                lexer.Read();
                var body = Expression();
                return At(new EachExpression(body), start, body.End);
            }
            case Token.Error:
            {
                lexer.Read();
                var value = Expression();
                return At(new ErrorExpression(value), start, value.End);
            }
            case Token.Try:
                return Try();
            case Token.OpenParen when StartsFunction():
                return Function();
            default:
                return Coalesce();
        }
    }

    LetExpression Let()
    {
        var start = lexer.Start;
        lexer.Read();
        var steps = new List<NamedExpression>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        // Excel takes a let without steps.
        if (Kind != Token.In)
        {
            do
            {
                var name = Name();
                Once(names, name);
                Take(Token.Equal, "An equal sign follows the name of a step.");
                var value = Expression();
                steps.Add(At(new NamedExpression(name, value), name.Start, value.End));
            }
            while (TakeComma(Token.In));
        }
        Take(Token.In, "A comma or the word in is missing here.");
        var result = Expression();
        return At(new LetExpression(steps, result), start, result.End);
    }

    TryExpression Try()
    {
        var start = lexer.Start;
        lexer.Read();
        var value = Expression();
        if (TakeIf(Token.Otherwise))
        {
            var otherwise = Expression();
            return At(new TryExpression(value, otherwise, null), start, otherwise.End);
        }
        // The word catch is one only here.
        if (Kind == Token.Name && lexer is { Text: "catch", Quoted: false })
        {
            lexer.Read();
            if (Kind != Token.OpenParen || !StartsFunction())
                throw Wrong("A function of its own follows the word catch.");
            var handler = Function();
            // Excel marks what comes behind such a function.
            if (handler.Parameters.Count > 1 || handler.Result != null || handler.Parameters.Any(p => p.Type != null || p.IsOptional))
                throw Wrong("The function after the word catch has one parameter without a type, or none.");
            return At(new TryExpression(value, null, handler), start, handler.End);
        }
        return At(new TryExpression(value, null, null), start, value.End);
    }

    /// <summary>
    /// Whether the parenthesis that opens here begins a function and no expression: what stands behind the one that closes
    /// it tells, an arrow or "as", a type and an arrow.
    /// </summary>
    bool StartsFunction()
    {
        var back = lexer.Start;
        if (!(closed ??= Parentheses()).TryGetValue(back, out var close))
            return false;
        try
        {
            Back(close + 1);
            if (Kind != Token.As)
                return Kind == Token.Arrow;
            lexer.Read();
            while (Kind == Token.Name && lexer is { Text: "nullable", Quoted: false })
                lexer.Read();
            if (Kind is not (Token.Name or Token.Null or Token.Type))
                return false;
            lexer.Read();
            return Kind == Token.Arrow;
        }
        catch (MashupSyntaxException)
        {
            return false;
        }
        finally
        {
            Back(back);
        }
    }

    Dictionary<int, int>? closed;

    /// <summary>Where each parenthesis of the text is closed that is; those in texts and comments do not count.</summary>
    Dictionary<int, int> Parentheses()
    {
        var places = new Dictionary<int, int>();
        var open = new Stack<int>();
        for (var i = 0; i < text.Length; i++)
        {
            switch (text[i])
            {
                case '(':
                    open.Push(i);
                    break;
                case ')' when open.TryPop(out var start):
                    places[start] = i;
                    break;
                case '"':
                    // A quote written twice ends one text and begins the next: that comes to the same here.
                    i = text.IndexOf('"', i + 1);
                    if (i < 0)
                        return places;
                    break;
                case '/' when i + 1 < text.Length && text[i + 1] == '/':
                    while (i + 1 < text.Length && !MashupLexer.IsNewLine(text[i + 1]))
                        i++;
                    break;
                case '/' when i + 1 < text.Length && text[i + 1] == '*':
                    i = text.IndexOf("*/", i + 2, StringComparison.Ordinal) + 1;
                    if (i <= 0)
                        return places;
                    break;
            }
        }
        return places;
    }

    FunctionExpression Function()
    {
        var start = lexer.Start;
        lexer.Read();
        var parameters = Parameters(false);
        Take(Token.CloseParen, "A comma or a closing parenthesis is missing here.");
        var result = TakeIf(Token.As) ? SimpleType() : null;
        Take(Token.Arrow, "The arrow => is missing before the body of the function.");
        var body = Expression();
        return At(new FunctionExpression(parameters, result, body), start, body.End);
    }

    /// <summary>The parameters of a function or of its type, up to the closing parenthesis.</summary>
    List<ParameterNode> Parameters(bool ofType)
    {
        var parameters = new List<ParameterNode>();
        if (Kind == Token.CloseParen)
            return parameters;
        var names = new HashSet<string>(StringComparer.Ordinal);
        do
        {
            var start = lexer.Start;
            // The word is one of the language here, never a name.
            var optional = Kind == Token.Name && lexer is { Text: "optional", Quoted: false };
            if (optional)
                lexer.Read();
            var name = Name();
            if (!optional && parameters.Count > 0 && parameters[^1].IsOptional)
                throw new MashupSyntaxException(text, name.Start, name.End, "A parameter that has to be given stands before the optional ones.");
            Once(names, name);
            TypeNode? type = null;
            if (ofType)
            {
                Take(Token.As, "The word as and a type are missing here.");
                type = Type();
            }
            else if (TakeIf(Token.As))
                type = SimpleType();
            parameters.Add(At(new ParameterNode(name, type, optional), start, type?.End ?? name.End));
        }
        while (TakeComma(Token.CloseParen));
        return parameters;
    }

    // --- Operators, from the weakest to the strongest -------------------------------------------------------------

    MashupExpression Joined(MashupExpression left, MashupOperator op, MashupExpression right) =>
        At(new BinaryExpression(left, op, right), left.Start, right.End);

    MashupExpression Coalesce()
    {
        var left = Or();
        while (TakeIf(Token.Coalesce))
            left = Joined(left, MashupOperator.Coalesce, Or());
        return left;
    }

    MashupExpression Or()
    {
        var left = And();
        while (TakeIf(Token.Or))
            left = Joined(left, MashupOperator.Or, And());
        return left;
    }

    MashupExpression And()
    {
        var left = Is();
        while (TakeIf(Token.And))
            left = Joined(left, MashupOperator.And, Is());
        return left;
    }

    MashupExpression Is()
    {
        var left = As();
        while (TakeIf(Token.Is))
        {
            var type = SimpleType();
            left = At(new TypeTestExpression(left, type, false), left.Start, type.End);
        }
        return left;
    }

    MashupExpression As()
    {
        var left = Equality();
        while (TakeIf(Token.As))
        {
            var type = SimpleType();
            left = At(new TypeTestExpression(left, type, true), left.Start, type.End);
        }
        return left;
    }

    MashupExpression Equality()
    {
        var left = Relation();
        while (Kind is Token.Equal or Token.NotEqual)
        {
            var op = Kind == Token.Equal ? MashupOperator.Equal : MashupOperator.NotEqual;
            lexer.Read();
            left = Joined(left, op, Relation());
        }
        return left;
    }

    MashupExpression Relation()
    {
        var left = Sum();
        while (Kind is Token.Less or Token.LessOrEqual or Token.Greater or Token.GreaterOrEqual)
        {
            var op = Kind switch
            {
                Token.Less => MashupOperator.Less,
                Token.LessOrEqual => MashupOperator.LessOrEqual,
                Token.Greater => MashupOperator.Greater,
                _ => MashupOperator.GreaterOrEqual,
            };
            lexer.Read();
            left = Joined(left, op, Sum());
        }
        return left;
    }

    MashupExpression Sum()
    {
        var left = Product();
        while (Kind is Token.Plus or Token.Minus or Token.Ampersand)
        {
            var op = Kind switch { Token.Plus => MashupOperator.Add, Token.Minus => MashupOperator.Subtract, _ => MashupOperator.Combine };
            lexer.Read();
            left = Joined(left, op, Product());
        }
        return left;
    }

    MashupExpression Product()
    {
        var left = Metadata();
        while (Kind is Token.Star or Token.Slash)
        {
            var op = Kind == Token.Star ? MashupOperator.Multiply : MashupOperator.Divide;
            lexer.Read();
            left = Joined(left, op, Metadata());
        }
        return left;
    }

    MashupExpression Metadata()
    {
        var left = Unary();
        while (TakeIf(Token.Meta))
            left = Joined(left, MashupOperator.Meta, Unary());
        return left;
    }

    MashupExpression Unary()
    {
        // Signs in a row are gone over in a loop and applied from the last to the first.
        Stack<(MashupOperator Operator, int Start)>? signs = null;
        while (Kind is Token.Plus or Token.Minus or Token.Not)
        {
            (signs ??= new()).Push((Kind switch { Token.Plus => MashupOperator.Plus, Token.Minus => MashupOperator.Minus, _ => MashupOperator.Not }, lexer.Start));
            lexer.Read();
        }
        MashupExpression operand;
        if (Kind == Token.Type)
        {
            var start = lexer.Start;
            lexer.Read();
            var type = Type(false);
            operand = At(new TypeExpression(type), start, type.End);
        }
        else
            operand = Primary();
        while (signs != null && signs.TryPop(out var sign))
            operand = At(new UnaryExpression(sign.Operator, operand), sign.Start, operand.End);
        return operand;
    }

    // --- What needs no operator -----------------------------------------------------------------------------------

    MashupExpression Primary()
    {
        var start = lexer.Start;
        var end = lexer.End;
        MashupExpression left;
        switch (Kind)
        {
            case Token.Number:
                left = At(new LiteralExpression(lexer.Number), start, end);
                lexer.Read();
                break;
            case Token.Text:
                left = At(new LiteralExpression(MText.Of(lexer.Text)), start, end);
                lexer.Read();
                break;
            case Token.Verbatim:
                left = At(new VerbatimExpression(lexer.Text), start, end);
                lexer.Read();
                break;
            case Token.True:
            case Token.False:
            case Token.Null:
            case Token.Infinity:
            case Token.NaN:
                left = At(new LiteralExpression(Kind switch
                {
                    Token.True => MLogical.True,
                    Token.False => MLogical.False,
                    Token.Null => MNull.Value,
                    Token.Infinity => MNumber.Of(double.PositiveInfinity),
                    _ => MNumber.Of(double.NaN),
                }), start, end);
                lexer.Read();
                break;
            case Token.Intrinsic:
                left = At(new NameExpression(lexer.Text, false, false), start, end);
                lexer.Read();
                break;
            case Token.At:
            {
                lexer.Read();
                var name = Name();
                left = At(new NameExpression(name.Name, true, name.Quoted), start, name.End);
                break;
            }
            case Token.Name:
            {
                var name = Name();
                if (TakeIf(Token.Bang))
                {
                    var member = Name();
                    left = At(new SectionNameExpression(name, member), start, member.End);
                }
                else
                    left = At(new NameExpression(name.Name, false, name.Quoted), start, name.End);
                break;
            }
            case Token.OpenParen:
            {
                lexer.Read();
                var value = Expression();
                end = Take(Token.CloseParen, "A closing parenthesis is missing here.");
                left = At(new ParenthesizedExpression(value), start, end);
                break;
            }
            case Token.OpenBrace:
                left = List();
                break;
            case Token.OpenBracket:
                left = Bracket(null);
                break;
            case Token.Ellipsis:
                left = At(new MissingExpression(), start, end);
                lexer.Read();
                break;
            default:
                throw Wrong("A value is missing here.");
        }
        while (true)
        {
            switch (Kind)
            {
                case Token.OpenParen:
                {
                    lexer.Read();
                    var arguments = new List<MashupExpression>();
                    if (Kind != Token.CloseParen)
                    {
                        do
                            arguments.Add(Expression());
                        while (TakeComma(Token.CloseParen));
                    }
                    end = Take(Token.CloseParen, "A comma or a closing parenthesis is missing here.");
                    left = At(new CallExpression(left, arguments), start, end);
                    break;
                }
                case Token.OpenBrace:
                {
                    lexer.Read();
                    var selector = Expression();
                    end = Take(Token.CloseBrace, "A closing brace is missing here.");
                    var optional = Optional(ref end);
                    left = At(new ItemExpression(left, selector, optional), start, end);
                    break;
                }
                case Token.OpenBracket:
                    left = Bracket(left);
                    break;
                default:
                    return left;
            }
        }
    }

    /// <summary>The question mark behind a selection: "x{0}?".</summary>
    bool Optional(ref int end)
    {
        if (Kind != Token.Question)
            return false;
        end = lexer.End;
        lexer.Read();
        return true;
    }

    ListExpression List()
    {
        var start = lexer.Start;
        lexer.Read();
        var items = new List<ListItemNode>();
        if (Kind != Token.CloseBrace)
        {
            do
            {
                var value = Expression();
                var to = TakeIf(Token.DotDot) ? Expression() : null;
                items.Add(At(new ListItemNode(value, to), value.Start, (to ?? value).End));
            }
            while (TakeComma(Token.CloseBrace));
        }
        var end = Take(Token.CloseBrace, "A comma or a closing brace is missing here.");
        return At(new ListExpression(items), start, end);
    }

    /// <summary>What an opening bracket begins: a record, a field ([a]) or some fields ([[a],[b]]), behind a value or alone.</summary>
    MashupExpression Bracket(MashupExpression? target)
    {
        var start = target?.Start ?? lexer.Start;
        if (FieldNameHere() is { } name)
        {
            if (Kind == Token.CloseBracket)
            {
                var end = lexer.End;
                lexer.Read();
                var optional = Optional(ref end);
                return At(new FieldExpression(target, name, optional), start, end);
            }
            if (target != null)
                throw Wrong("A closing bracket is missing here.");
            return Record(start, name);
        }
        if (Kind == Token.OpenBracket)
        {
            var fields = new List<NameNode>();
            do
            {
                Expect(Token.OpenBracket, "A field in brackets is missing here.");
                fields.Add(FieldName());
                Take(Token.CloseBracket, "A closing bracket is missing here.");
            }
            while (TakeComma(Token.CloseBracket));
            var end = Take(Token.CloseBracket, "A comma or a closing bracket is missing here.");
            var optional = Optional(ref end);
            return At(new FieldsExpression(target, fields, optional), start, end);
        }
        if (Kind == Token.CloseBracket && target == null)
        {
            var end = lexer.End;
            lexer.Read();
            return At(new RecordExpression([]), start, end);
        }
        throw Wrong("The name of a field is missing here.");
    }

    /// <summary>
    /// The name of a field behind the token read last; null where none stands, with the token that does stand there read.
    /// What else follows than a sign that may stand behind a name is no part of one: then Excel reads the text the
    /// ordinary way, and marks the first token.
    /// </summary>
    NameNode? FieldNameHere()
    {
        // The names of fields have rules of their own, so the text is looked at before it is cut into tokens.
        var back = lexer.Position = lexer.End;
        if (!lexer.ReadFieldName())
        {
            lexer.Read();
            return null;
        }
        var name = At(new NameNode(lexer.Text, lexer.Quoted), lexer.Start, lexer.End);
        try
        {
            lexer.Read();
        }
        catch (MashupSyntaxException) when (!name.Quoted)
        {
            Back(back);
            throw Wrong("The name of a field is missing here; one that is no plain words stands in quotes, #\"…\".");
        }
        if (Kind is Token.Equal or Token.CloseBracket or Token.Comma)
            return name;
        Back(back);
        throw Wrong("The name of a field is missing here; one that is no plain words stands in quotes, #\"…\".");
    }

    NameNode FieldName() => FieldNameHere() ?? throw Wrong("The name of a field is missing here.");

    RecordExpression Record(int start, NameNode first)
    {
        var fields = new List<NamedExpression>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        var name = first;
        while (true)
        {
            Once(names, name);
            Take(Token.Equal, "An equal sign follows the name of a field.");
            var value = Expression();
            fields.Add(At(new NamedExpression(name, value), name.Start, value.End));
            if (Kind != Token.Comma)
                break;
            var comma = (lexer.Start, lexer.End);
            if (FieldNameHere() is not { } next)
                throw Kind == Token.CloseBracket ? new MashupSyntaxException(text, comma.Start, comma.End, "Nothing follows the comma.") : Wrong("The name of a field is missing here.");
            name = next;
        }
        var end = Take(Token.CloseBracket, "A comma or a closing bracket is missing here.");
        return At(new RecordExpression(fields), start, end);
    }

    // --- Types ----------------------------------------------------------------------------------------------------

    /// <summary>A type of the language's own words, nullable or not, which is all that "is", "as" and parameters take.</summary>
    TypeNode SimpleType()
    {
        var start = lexer.Start;
        if (Kind == Token.Name && lexer is { Text: "nullable", Quoted: false })
        {
            lexer.Read();
            var inner = Word();
            return At(new NullableTypeNode(inner), start, inner.End);
        }
        return Word();

        TypeNode Word()
        {
            if (PrimitiveType() is not { } type)
                throw Wrong("The name of a simple type is missing here, such as number or nullable text.");
            var (from, end) = (lexer.Start, lexer.End);
            lexer.Read();
            return At(new PrimitiveTypeNode(type), from, end);
        }
    }

    /// <summary>The type the token names, null where it is none of the language's words.</summary>
    MType? PrimitiveType() => Kind switch
    {
        Token.Null => MType.Null,
        Token.Type => MType.TypeType,
        Token.Name when !lexer.Quoted => MType.OfWord(lexer.Text),
        _ => null,
    };

    /// <summary>
    /// A type in the way the language writes them. Behind the word type itself this has to be one of its words or
    /// brackets; within these, and after nullable and table, any expression may give the type (measured: type Int64.Type
    /// is none, type {Int64.Type} is).
    /// </summary>
    TypeNode Type(bool given = true)
    {
        if (++depth > Deepest)
            throw Wrong("The types are nested too deeply.");
        try
        {
            return DeepStack.IsLow ? DeepStack.Go(() => TypeHere(given), () => Wrong("The types are nested too deeply.")) : TypeHere(given);
        }
        finally
        {
            depth--;
        }
    }

    TypeNode TypeHere(bool given)
    {
        var start = lexer.Start;
        var end = lexer.End;
        switch (Kind)
        {
            case Token.OpenBrace:
            {
                lexer.Read();
                var item = Type();
                end = Take(Token.CloseBrace, "A closing brace is missing here.");
                return At(new ListTypeNode(item), start, end);
            }
            case Token.OpenBracket:
                return RecordType();
            case Token.Name when lexer is { Text: "nullable", Quoted: false }:
            {
                lexer.Read();
                var inner = Type();
                return At(new NullableTypeNode(inner), start, inner.End);
            }
            case Token.Name when lexer is { Text: "table", Quoted: false }:
                lexer.Read();
                if (Kind == Token.OpenBracket)
                {
                    var row = RecordType();
                    return At(new TableTypeNode(row), start, row.End);
                }
                if (Kind is Token.OpenParen or Token.Name or Token.At)
                {
                    var row = Primary();
                    return At(new TableTypeNode(At(new ExpressionTypeNode(row), row.Start, row.End)), start, row.End);
                }
                return At(new PrimitiveTypeNode(MType.Table), start, end);
            case Token.Name when lexer is { Text: "function", Quoted: false }:
                lexer.Read();
                if (Kind == Token.OpenParen)
                {
                    lexer.Read();
                    var parameters = Parameters(true);
                    Take(Token.CloseParen, "A comma or a closing parenthesis is missing here.");
                    Take(Token.As, "The word as and the type of the results are missing here.");
                    var result = Type();
                    return At(new FunctionTypeNode(parameters, result), start, result.End);
                }
                return At(new PrimitiveTypeNode(MType.Function), start, end);
        }
        if (PrimitiveType() is { } type)
        {
            lexer.Read();
            return At(new PrimitiveTypeNode(type), start, end);
        }
        if (!given)
            throw Wrong("A type is missing here: a word such as number, or brackets around the types of parts.");
        var value = Primary();
        return At(new ExpressionTypeNode(value), start, value.End);
    }

    RecordTypeNode RecordType()
    {
        var start = lexer.Start;
        var fields = new List<FieldTypeNode>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        var open = false;
        lexer.Position = lexer.End;
        while (true)
        {
            var from = lexer.Position;
            if (!lexer.ReadFieldName())
            {
                lexer.Read();
                if (Kind == Token.Ellipsis)
                {
                    open = true;
                    lexer.Read();
                }
                else if (fields.Count > 0 || Kind != Token.CloseBracket)
                    throw Wrong("The name of a field is missing here.");
                break;
            }
            var name = At(new NameNode(lexer.Text, lexer.Quoted), lexer.Start, lexer.End);
            var optional = false;
            // "optional" in front is a word of the language, never the name or its beginning.
            if (!lexer.Quoted && name.Name.StartsWith("optional", StringComparison.Ordinal) && (name.Name.Length == "optional".Length || name.Name["optional".Length] == ' '))
            {
                optional = true;
                lexer.Position = name.Start + "optional".Length;
                if (!lexer.ReadFieldName())
                {
                    lexer.Read();
                    throw Wrong("The name of the optional field is missing here.");
                }
                name = At(new NameNode(lexer.Text, lexer.Quoted), lexer.Start, lexer.End);
            }
            Once(names, name);
            lexer.Read();
            var type = TakeIf(Token.Equal) ? Type() : null;
            fields.Add(At(new FieldTypeNode(name, type, optional), optional ? from : name.Start, type?.End ?? name.End));
            if (Kind != Token.Comma)
                break;
            lexer.Position = lexer.End;
        }
        var end = Take(Token.CloseBracket, "A comma or a closing bracket is missing here.");
        return At(new RecordTypeNode(fields, open), start, end);
    }
}
