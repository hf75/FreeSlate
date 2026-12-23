namespace FreeSlate.Vba.Syntax;

sealed partial class VbaParser
{
    /// <summary>How strongly operators bind (5.6.9.1), Imp the weakest.</summary>
    static (Operator Operator, int Strength) Binary(VbaToken token)
    {
        if (token.Kind == VbaTokenKind.Sign)
        {
            return token.Suffix switch
            {
                '^' => (Operator.Power, 13), '*' => (Operator.Multiply, 11), '/' => (Operator.Divide, 11), '\\' => (Operator.IntegerDivide, 10), '+' => (Operator.Add, 8), '-' => (Operator.Subtract, 8),
                '&' => (Operator.Concatenate, 7), '=' or '≠' or '<' or '>' or '≤' or '≥' => (Comparison(token), 6), _ => (Operator.None, 0),
            };
        }
        if (token.Kind != VbaTokenKind.Keyword)
            return (Operator.None, 0);
        return token.Word switch
        {
            VbaWord.Mod => (Operator.Modulo, 9), VbaWord.Like => (Operator.Like, 6), VbaWord.Is => (Operator.Is, 6), VbaWord.And => (Operator.And, 4), VbaWord.Or => (Operator.Or, 3), VbaWord.Xor => (Operator.Xor, 2),
            VbaWord.Eqv => (Operator.Eqv, 1), VbaWord.Imp => (Operator.Imp, 0), _ => (Operator.None, 0),
        };
    }

    const int NotStrength = 5, SignStrength = 12;

    static Operator Comparison(VbaToken token) => token.Kind != VbaTokenKind.Sign ? Operator.None : token.Suffix switch
    {
        '=' => Operator.Equal, '≠' => Operator.NotEqual, '<' => Operator.Less, '>' => Operator.Greater, '≤' => Operator.LessOrEqual, '≥' => Operator.GreaterOrEqual, _ => Operator.None,
    };

    Expression ReadExpression() => ReadExpression(0);

    /// <summary>One more expression inside another: too many are refused, before the stack ends.</summary>
    void Nest()
    {
        if (++depth > MostInExpression || !System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
            throw Unexpected(VbaErrorCode.TooComplex);
    }

    Expression ReadExpression(int strength)
    {
        Nest();
        var left = ReadOperand();
        while (true)
        {
            var (op, binds) = Binary(Current);
            if (op == Operator.None || binds < strength)
                break;
            at++;
            // Operators of one strength go from left to right, "^" too.
            left = new BinaryExpression(op, left, ReadExpression(binds + 1));
        }
        depth--;
        return left;
    }

    /// <summary>A value with what stands before it: a sign, Not, New, TypeOf, AddressOf.</summary>
    Expression ReadOperand()
    {
        var token = Current;
        switch (token.Kind)
        {
            case VbaTokenKind.Sign when token.Suffix is '-' or '+':
                at++;
                // "-2 ^ 2" is -(2 ^ 2), "-a * b" is (-a) * b.
                var operand = ReadExpression(SignStrength);
                return new UnaryExpression(token.Start, operand.End, token.Suffix == '-' ? Operator.Negate : Operator.Plus, operand);
            case VbaTokenKind.Keyword when token.Word == VbaWord.Not:
                at++;
                var condition = ReadExpression(NotStrength);
                return new UnaryExpression(token.Start, condition.End, Operator.Not, condition);
            case VbaTokenKind.Keyword when token.Word == VbaWord.New:
                at++;
                var made = ReadType();
                // "New Long" and "New Object" are no expressions.
                if (made.Word != VbaWord.None)
                    throw new Refused(VbaErrorCode.Syntax, token.Start, LastEnd, null);
                return new NewExpression(token.Start, LastEnd, made);
            case VbaTokenKind.Keyword when token.Word == VbaWord.TypeOf:
                at++;
                var tested = ReadPostfix();
                Need(VbaWord.Is);
                var type = ReadType();
                if (tested is LiteralExpression or ParenthesizedExpression || type.Word is not (VbaWord.None or VbaWord.Object))
                    throw new Refused(VbaErrorCode.Syntax, token.Start, LastEnd, null);
                return new TypeOfExpression(token.Start, LastEnd, tested, type);
        }
        return ReadPostfix();
    }

    Expression ReadPostfix() => ReadPostfix(out _, out _);

    /// <summary>
    /// A value with members and arguments behind it: "a.b(1)!c". Tells where the last parenthesis opened that ends it, and what stood
    /// before: a call without parentheses may begin its first argument there.
    /// </summary>
    Expression ReadPostfix(out int lastParenthesis, out Expression? beforeParenthesis)
    {
        (lastParenthesis, beforeParenthesis) = (-1, null);
        var begins = isStatement;
        isStatement = false;
        var value = ReadPrimary();
        // Only names have members and arguments: "(New Thing).Number" is no expression.
        while (value is not (ParenthesizedExpression or LiteralExpression))
        {
            var token = Current;
            // Behind an object's Print stands what is printed, whatever it is.
            if (begins && value is MemberExpression { Bang: false, Target: not null } && tokens[at - 1].Word == VbaWord.Print)
                break;
            if (token.Is('('))
            {
                (lastParenthesis, beforeParenthesis) = (at, value);
                // "a.Line (1, 2)-(3, 4)" is a statement of its own.
                if (begins && value is MemberExpression { Bang: false, Target: not null } && AtDrawing(out _))
                    break;
                at++;
                Nest();
                readsInput = value is NameExpression && tokens[at - 2] is { Kind: VbaTokenKind.Keyword, Word: VbaWord.Input or VbaWord.InputB };
                var arguments = ReadArguments();
                depth--;
                // The functions that are words of the language have parentheses and nothing behind them: "Len(a).b" is no expression, only "Array(1)(0)" is one.
                var ends = value is NameExpression && tokens[lastParenthesis - 1] is { Kind: VbaTokenKind.Keyword, Word: var function } && function != VbaWord.Array && IsFunctionWord(function);
                // LBound and UBound take an array with a name and a dimension, no more and no less; no function that is a word is given a procedure.
                // The others take one value without a name.
                if (ends && (tokens[lastParenthesis - 1].Word is VbaWord.LBound or VbaWord.UBound ? !IsArrayAsked(arguments) : arguments is not [{ Name: null, Value: not (null or AddressOfExpression) }] && tokens[lastParenthesis - 1].Word != VbaWord.CDec))
                    throw new Refused(VbaErrorCode.Syntax, value.Start, LastEnd, null);
                value = new IndexExpression(value.Start, LastEnd, value, arguments);
                if (ends)
                    break;
            }
            else if ((token.Is('.') || token.Is('!')) && !token.Spaced)
            {
                at++;
                var name = Current;
                if (name.Kind is not (VbaTokenKind.Name or VbaTokenKind.Keyword or VbaTokenKind.Bracketed))
                    throw Unexpected(VbaErrorCode.ExpectedName);
                at++;
                value = new MemberExpression(value.Start, LastEnd, value, name.Kind == VbaTokenKind.Bracketed ? (string)name.Value! : TextOf(name), name.Suffix, token.Is('!'), name.Start) { Bracketed = name.Kind == VbaTokenKind.Bracketed };
                (lastParenthesis, beforeParenthesis) = (-1, null);
            }
            else
                break;
        }
        return value;
    }

    static bool IsArrayAsked(List<Argument> arguments) => arguments is [{ Name: null, Value: NameExpression or MemberExpression or IndexExpression }] or [{ Name: null, Value: NameExpression or MemberExpression or IndexExpression }, { Name: null, Value: not null }];

    /// <summary>The words that stand for a value or a function, though no name of a program's own.</summary>
    static bool IsOperandWord(VbaWord word) => IsFunctionWord(word) || word is VbaWord.Date or VbaWord.String or VbaWord.Input or VbaWord.InputB or VbaWord.DoEvents
        or VbaWord.Me or VbaWord.True or VbaWord.False or VbaWord.Nothing or VbaWord.Empty or VbaWord.Null or VbaWord.Seek or VbaWord.Scale;

    /// <summary>The functions whose names are words of the language.</summary>
    internal static bool IsFunctionWord(VbaWord word) => word is VbaWord.Abs or VbaWord.Array or VbaWord.CBool or VbaWord.CByte or VbaWord.CCur or VbaWord.CDate or VbaWord.CDbl or VbaWord.CDec or VbaWord.CInt or VbaWord.CLng
        or VbaWord.CLngLng or VbaWord.CLngPtr or VbaWord.CSng or VbaWord.CStr or VbaWord.CVar or VbaWord.CVErr or VbaWord.Fix or VbaWord.Int or VbaWord.LBound or VbaWord.Len or VbaWord.LenB or VbaWord.Sgn or VbaWord.UBound;

    Expression ReadPrimary()
    {
        var token = Current;
        switch (token.Kind)
        {
            case VbaTokenKind.Name:
                at++;
                return new NameExpression(token.Start, token.End, TextOf(token), token.Suffix);
            case VbaTokenKind.Bracketed:
                at++;
                return new NameExpression(token.Start, token.End, (string)token.Value!, '\0', bracketed: true);
            case VbaTokenKind.Number or VbaTokenKind.Date:
                at++;
                return new LiteralExpression(token.Start, token.End, (VbaValue)token.Value!);
            case VbaTokenKind.Text:
                at++;
                return new LiteralExpression(token.Start, token.End, VbaValue.Text((string)token.Value!));
            case VbaTokenKind.Sign when token.Suffix == '(':
                at++;
                var inner = ReadExpression();
                Need(')');
                return new ParenthesizedExpression(token.Start, LastEnd, inner);
            case VbaTokenKind.Sign when token.Suffix is '.' or '!':
                // A member of what the With block around it names.
                at++;
                var member = Current;
                if (member.Kind is not (VbaTokenKind.Name or VbaTokenKind.Keyword or VbaTokenKind.Bracketed))
                    throw Unexpected(VbaErrorCode.ExpectedName);
                at++;
                return new MemberExpression(token.Start, LastEnd, null, member.Kind == VbaTokenKind.Bracketed ? (string)member.Value! : TextOf(member), member.Suffix, token.Suffix == '!', member.Start) { Bracketed = member.Kind == VbaTokenKind.Bracketed };
            case VbaTokenKind.Keyword:
                switch (token.Word)
                {
                    case VbaWord.True or VbaWord.False:
                        at++;
                        return new LiteralExpression(token.Start, token.End, VbaValue.Boolean(token.Word == VbaWord.True));
                    case VbaWord.Nothing:
                        at++;
                        return new LiteralExpression(token.Start, token.End, VbaValue.Nothing);
                    case VbaWord.Empty:
                        at++;
                        return new LiteralExpression(token.Start, token.End, VbaValue.Empty);
                    case VbaWord.Null:
                        at++;
                        return new LiteralExpression(token.Start, token.End, VbaValue.Null);
                    case VbaWord.Me:
                        at++;
                        return new MeExpression(token.Start, token.End);
                    case var word when IsOperandWord(word):
                        at++;
                        // Array is nothing without what it is made of, nor are the others that take a value.
                        if ((IsFunctionWord(word) && word != VbaWord.CDec || word is VbaWord.String or VbaWord.Input or VbaWord.InputB) && !Current.Is('('))
                            throw Unexpected(VbaErrorCode.Expected, "(");
                        return new NameExpression(token.Start, token.End, TextOf(token), token.Suffix);
                }
                break;
        }
        throw Unexpected(AtEnd || token.Kind == VbaTokenKind.Keyword || token.Kind == VbaTokenKind.Sign ? VbaErrorCode.ExpectedExpression : VbaErrorCode.Syntax);
    }

    /// <summary>The arguments in parentheses, the opening one already taken.</summary>
    List<Argument> ReadArguments()
    {
        if (Try(')'))
            return [];
        var arguments = ReadArgumentList();
        Need(')');
        return arguments;
    }

    /// <summary>Arguments with commas between: each a value, nothing, or "name:=value"; behind one with a name all have names.</summary>
    List<Argument> ReadArgumentList()
    {
        var arguments = new List<Argument>();
        var named = false;
        var isInput = readsInput;
        readsInput = false;
        do
        {
            if (Current.Is(','))
            {
                // Left out: "Show , 2". The last one cannot be: "Show 1," is no statement.
                if (named)
                    throw Unexpected(VbaErrorCode.InvalidArgumentSyntax);
                arguments.Add(new Argument(null));
                continue;
            }
            if (Current.Kind is VbaTokenKind.Name or VbaTokenKind.Keyword && Next.Is('←'))
            {
                var name = Take();
                at++;
                named = true;
                arguments.Add(new Argument(ReadArgumentValue(out var byValue), TextOf(name), byValue, name.Start));
                continue;
            }
            if (named)
                throw Unexpected(VbaErrorCode.InvalidArgumentSyntax);
            // "Input(5, #1)": the number of a file may have its sign here too, and nothing follows it.
            if (isInput && arguments.Count == 1)
                Try('#');
            arguments.Add(new Argument(ReadArgumentValue(out var plain), null, plain));
            if (isInput && arguments.Count == 2 && Current.Is(','))
                throw Unexpected(VbaErrorCode.Expected, ")");
        }
        while (Try(','));
        return arguments;
    }

    /// <summary>Whether the arguments of the function Input are read.</summary>
    bool readsInput;

    Expression ReadArgumentValue(out bool byValue)
    {
        byValue = Try(VbaWord.ByVal);
        // The address of a procedure can be given to another and used nowhere else.
        if (Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.AddressOf })
        {
            var start = Take().Start;
            var procedure = ReadPostfix();
            return new AddressOfExpression(start, LastEnd, procedure);
        }
        var value = ReadExpression();
        // "ReDim a(1 To 5)": bounds, which are read once more as such.
        if (readsBounds && Try(VbaWord.To))
            ReadExpression();
        return value;
    }

    /// <summary>Whether the variables of a ReDim are read.</summary>
    bool readsBounds;
}
