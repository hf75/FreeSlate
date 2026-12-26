namespace FreeSlate.Vba.Syntax;

sealed partial class VbaParser
{
    /// <summary>The blocks open here, the innermost last: what a closing word closes.</summary>
    readonly List<VbaWord> open = [];

    /// <summary>The variables a Next names beyond its own loop's ("Next j, i"): they close the loops around it.</summary>
    Queue<Expression>? pendingNext;

    /// <summary>How many If statements of one line stand around what is read: each is a block that ends with the line.</summary>
    int lineIfs;

    /// <summary>Whether the block just read lacks its end, which is noted: what stands here belongs to the blocks around it.</summary>
    bool unclosed;

    /// <summary>Whether the statement read begins its line, a label aside: an If without anything behind Then has to.</summary>
    bool beginsLine;

    ProcedureDeclaration? current;

    Block ReadProcedureBody(ProcedureDeclaration procedure)
    {
        current = procedure;
        open.Clear();
        (pendingNext, lineIfs, unclosed) = (null, 0, false);
        var body = ReadBlock();
        current = null;
        return body;
    }

    /// <summary>Statements typed alone, without a procedure around them.</summary>
    Block ReadBody()
    {
        var body = ReadBlock();
        if (!AtFileEnd)
            Note(VbaErrorCode.Syntax, Current.Start, Current.End);
        return body;
    }

    /// <summary>
    /// The statements up to a word that closes a block or begins its next part (End If, Else, Case, Next, Loop, Wend, End Sub …),
    /// which is left to whoever asked. One that closes no block open here is an error and skipped.
    /// </summary>
    Block ReadBlock()
    {
        var statements = new List<Statement>();
        if (onlyHead && lineIfs == 0)
            return new Block(statements);
        var lineStart = BeginsLine;
        // In an If of one line the block ends with the line, and what is wrong in it is wrong with the whole line.
        var (first, inLine) = (lineStart, lineIfs > 0);
        while (!AtFileEnd && pendingNext == null)
        {
            try
            {
                if (AtEnd)
                {
                    if (inLine && AtLineEnd)
                        break;
                    first = lineStart = AtLineEnd;
                    at++;
                    continue;
                }
                if (lineStart && ReadLabel() is { } label)
                {
                    statements.Add(label);
                    lineStart = false;
                    continue;
                }
                lineStart = false;
                if (Closes(out var closed, out var error))
                {
                    if (closed == VbaWord.None || open.Contains(closed))
                        break;
                    var start = Current.Start;
                    var end = Next.Kind is VbaTokenKind.Keyword or VbaTokenKind.Name && Current.Word is VbaWord.End or VbaWord.Case ? Next.End : Current.End;
                    if (marks == null)
                        throw new Refused(error, start, end, null);
                    Note(error, start, end);
                    ReadCloser();
                    continue;
                }
                if (current != null && StartsProcedure())
                    break;
                (beginsLine, first) = (first, false);
                var statement = ReadStatement();
                statements.Add(statement);
                if (pendingNext != null)
                    break;
                if (unclosed)
                    unclosed = false;
                else if (!AtEnd)
                {
                    // Behind a block's end and behind a line's If nothing but the end of the statement can stand. What is no statement as a
                    // whole is not looked at any further; the statements of a block are.
                    if (!statement.Blocks.Any())
                        statements.RemoveAt(statements.Count - 1);
                    throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
                }
            }
            catch (Refused refused) when (!inLine)
            {
                Note(refused);
                SkipLine(inProcedure: current != null);
                unclosed = false;
                first = lineStart = true;
            }
        }
        return new Block(statements);
    }

    /// <summary>Whether the word here closes a block or begins its next part: which kind of block, and what is wrong where none is open.</summary>
    bool Closes(out VbaWord closed, out VbaErrorCode error)
    {
        (closed, error) = Current.Kind != VbaTokenKind.Keyword ? (VbaWord.None, VbaErrorCode.None) : Current.Word switch
        {
            VbaWord.End => Next.Kind == VbaTokenKind.EndOfLine ? (VbaWord.None, VbaErrorCode.None) : Next.Word switch
            {
                VbaWord.If => (VbaWord.If, VbaErrorCode.EndIfWithoutBlockIf),
                VbaWord.Select => (VbaWord.Select, VbaErrorCode.EndSelectWithoutSelect),
                VbaWord.With => (VbaWord.With, VbaErrorCode.EndWithWithoutWith),
                VbaWord.Sub or VbaWord.Function or VbaWord.Property => (VbaWord.None, VbaErrorCode.OnlyCommentsAfterEnd),
                VbaWord.Type or VbaWord.Enum => (VbaWord.Type, VbaErrorCode.InvalidInsideProcedure),
                _ => (VbaWord.None, VbaErrorCode.None),
            },
            VbaWord.EndIf => (VbaWord.If, VbaErrorCode.EndIfWithoutBlockIf),
            VbaWord.Else or VbaWord.ElseIf => (VbaWord.If, VbaErrorCode.ElseWithoutIf),
            VbaWord.Case => (VbaWord.Select, Next.Word == VbaWord.Else ? VbaErrorCode.CaseElseWithoutSelect : VbaErrorCode.CaseWithoutSelect),
            VbaWord.Next => (VbaWord.For, VbaErrorCode.NextWithoutFor),
            // "Loop = 5" ends nothing: it cannot be read.
            VbaWord.Loop when open.Contains(VbaWord.Do) || EndsStatement(Next) || Next.Word is VbaWord.While or VbaWord.Until => (VbaWord.Do, VbaErrorCode.LoopWithoutDo),
            VbaWord.Wend when open.Contains(VbaWord.While) || EndsStatement(Next) => (VbaWord.While, VbaErrorCode.WendWithoutWhile),
            _ => (VbaWord.None, VbaErrorCode.None),
        };
        return error != VbaErrorCode.None;

        static bool EndsStatement(VbaToken token) => token.Kind == VbaTokenKind.EndOfLine || token.Is(':') || token.Is(VbaWord.Else);
    }

    /// <summary>For an editor, which shows lines that cannot be read: the rest of a line that closes a block nobody has begun yet.</summary>
    void ReadCloser()
    {
        switch (Take().Word)
        {
            case VbaWord.End:
                at++;
                break;
            case VbaWord.Next when !AtEnd:
                do
                    ReadPostfix();
                while (Try(','));
                break;
            case VbaWord.Loop when Try(VbaWord.While) || Try(VbaWord.Until):
                ReadExpression();
                break;
            case VbaWord.Case when !Try(VbaWord.Else):
                do
                    ReadCaseTest();
                while (Try(','));
                break;
            case VbaWord.ElseIf:
                ReadExpression();
                Need(VbaWord.Then);
                return;
            case VbaWord.Else:
                if (!AtEnd)
                    Insert(":");
                return;
        }
        if (!AtEnd)
            throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
    }

    /// <summary>Whether a procedure begins here, inside another: that one lacks its end.</summary>
    bool StartsProcedure()
    {
        if (Current.Kind != VbaTokenKind.Keyword)
            return false;
        for (var i = at; i < tokens.Count && i < at + 4; i++)
        {
            switch (tokens[i].Word)
            {
                case VbaWord.Private or VbaWord.Public or VbaWord.Friend or VbaWord.Static:
                    continue;
                case VbaWord.Sub or VbaWord.Function when tokens[i].Kind == VbaTokenKind.Keyword:
                    return true;
                case VbaWord.Property:
                    return tokens[i + 1].Word is VbaWord.Get or VbaWord.Let or VbaWord.Set;
                default:
                    return false;
            }
        }
        return false;
    }

    /// <summary>Whether the block just read is closed by the word here; else it lacks its end.</summary>
    bool Closed(VbaWord block, VbaErrorCode missing, int start, int headEnd)
    {
        if (onlyHead && lineIfs == 0)
        {
            unclosed = true;
            return false;
        }
        var closes = Closes(out var closed, out var error) && !AtFileEnd;
        if (closes && closed == block)
            return true;
        // A word that closes a block around this one: Office says what that word lacks, "Next without For" for a For around an If
        // without its End If; at the end of the procedure it says what the block lacks.
        if (closes && closed != VbaWord.None)
        {
            var end = Next.Kind is VbaTokenKind.Keyword && Current.Word == VbaWord.End ? Next.End : Current.End;
            if (lineIfs > 0)
                throw new Refused(error, Current.Start, end, null);
            Note(error, Current.Start, end);
        }
        // An If of one line has its End If at the end of the line: "If a Then Do" is an End If without If for Office (measured).
        else if (lineIfs > 0)
            throw new Refused(VbaErrorCode.EndIfWithoutBlockIf, start, headEnd, null);
        else
            Note(missing, start, headEnd, foundAt: Current.Start);
        unclosed = true;
        return false;
    }

    /// <summary>"GoTo" and "GoSub", also in two words as Basic had them: Office's editor makes one of them.</summary>
    bool TryGo(out JumpKind kind)
    {
        var token = Current;
        kind = JumpKind.GoTo;
        if (token.Kind == VbaTokenKind.Keyword && token.Word is VbaWord.GoTo or VbaWord.GoSub)
        {
            kind = token.Word == VbaWord.GoTo ? JumpKind.GoTo : JumpKind.GoSub;
            at++;
            return true;
        }
        if (token is not { Kind: VbaTokenKind.Name, Length: 2 } || !text.AsSpan(token.Start, 2).Equals("Go", StringComparison.OrdinalIgnoreCase) || Next is not { Kind: VbaTokenKind.Keyword, Word: VbaWord.To or VbaWord.Sub })
            return false;
        kind = Next.Word == VbaWord.To ? JumpKind.GoTo : JumpKind.GoSub;
        if (marks != null)
        {
            marks.Instead[token.Start] = kind == JumpKind.GoTo ? "GoTo" : "GoSub";
            marks.Dropped.Add(Next.Start);
        }
        at += 2;
        return true;
    }

    /// <summary>A line's number or a name with a colon at the beginning of a line.</summary>
    LabelStatement? ReadLabel()
    {
        var token = Current;
        if (token.Kind == VbaTokenKind.Number && text.AsSpan(token.Start, token.Length).IndexOfAnyExceptInRange('0', '9') < 0)
        {
            marks?.Labels.Add(token.Start);
            at++;
            Try(':');
            return new LabelStatement(token.Start, token.End, Number(text.AsSpan(token.Start, token.Length)), true);
        }
        if (token.Kind == VbaTokenKind.Name && token.Suffix == '\0' && Next.Is(':'))
        {
            marks?.Labels.Add(token.Start);
            marks?.Declared.Add(token.Start);
            at += 2;
            return new LabelStatement(token.Start, token.End, TextOf(token), false);
        }
        return null;
    }

    /// <summary>The number of a line as its name: "010" is line 10.</summary>
    static string Number(ReadOnlySpan<char> digits)
    {
        digits = digits.TrimStart('0');
        return digits.Length == 0 ? "0" : digits.ToString();
    }

    string TakeLabel()
    {
        var token = Current;
        if (token.Kind == VbaTokenKind.Number && text.AsSpan(token.Start, token.Length).IndexOfAnyExceptInRange('0', '9') < 0)
        {
            at++;
            return Number(text.AsSpan(token.Start, token.Length));
        }
        return TakeName(VbaErrorCode.Expected, isUse: true).Name;
    }

    Statement Enter(Func<Statement> read, VbaWord block)
    {
        if (open.Count >= MostNested || !System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
            throw Unexpected(VbaErrorCode.TooComplex);
        open.Add(block);
        try
        {
            return read();
        }
        finally
        {
            open.RemoveAt(open.Count - 1);
        }
    }

    Statement ReadStatement()
    {
        var token = Current;
        var start = token.Start;
        if (TryGo(out var jump))
            return new JumpStatement(start, LastEnd, jump, TakeLabel()) { End = LastEnd };
        if (token.Kind == VbaTokenKind.Name)
        {
            switch (token.Word)
            {
                case VbaWord.Mid or VbaWord.MidB when Next.Is('(') && token.Suffix is '\0' or '$' && BehindParentheses(at + 1).Is('='):
                    return ReadMid(start, token.Word == VbaWord.MidB);
                case VbaWord.Line when Next is { Kind: VbaTokenKind.Keyword, Word: VbaWord.Input }:
                    Mark();
                    at++;
                    Mark();
                    at++;
                    var file = ReadFileNumber(needsSign: true);
                    Need(',');
                    return new FileStatement(start, LastEnd, FileKind.LineInput, file, [ReadTarget()]) { End = LastEnd };
                case VbaWord.Line when Next.Is('(') && BehindParentheses(at + 1).Is('-') || Next.Word == VbaWord.Step || Next.Is('-') && tokens[at + 2].Is('('):
                    Mark();
                    at++;
                    return ReadDrawing(start, null, token.Word);
                case VbaWord.Width when Next.Is('#') || Next.Kind is VbaTokenKind.Number or VbaTokenKind.Text or VbaTokenKind.Name:
                    at++;
                    return ReadFile(start, FileKind.Width);
                case VbaWord.Name when StartsOperand(Next) && !Next.Is('(') && !(Next.Is('.') && !Next.Spaced) || Next.Is('(') && Is(BehindParentheses(at + 1), VbaWord.As):
                    Mark();
                    at++;
                    var from = ReadExpression();
                    Need(VbaWord.As);
                    return new FileStatement(start, LastEnd, FileKind.Rename, from, [ReadExpression()]) { End = LastEnd };
                case VbaWord.Error when Next.Kind == VbaTokenKind.EndOfLine || Next.Is(':'):
                    at++;
                    throw Unexpected(VbaErrorCode.ExpectedExpression);
                case VbaWord.Error when StartsOperand(Next):
                    Mark();
                    at++;
                    var number = ReadExpression();
                    return new ErrorStatement(start, LastEnd, number);
            }
            return ReadAssignmentOrCall(start);
        }
        if (token.Kind is VbaTokenKind.Bracketed || token.Is('.') || token.Is('!'))
            return ReadAssignmentOrCall(start);
        if (token.Is('?'))
        {
            at++;
            return ReadPrintItems(start, null, false, isPlain: true);
        }
        if (token.Kind != VbaTokenKind.Keyword)
            throw Unexpected(VbaErrorCode.Syntax);
        switch (token.Word)
        {
            case VbaWord.If:
                return ReadIf(start);
            case VbaWord.For:
                return Enter(() => ReadFor(start), VbaWord.For);
            case VbaWord.Do:
                return Enter(() => ReadDo(start), VbaWord.Do);
            case VbaWord.While:
                return Enter(() => ReadWhile(start), VbaWord.While);
            case VbaWord.Select:
                return Enter(() => ReadSelect(start), VbaWord.Select);
            case VbaWord.With:
                return Enter(() => ReadWith(start), VbaWord.With);
            case VbaWord.Set:
            {
                at++;
                var target = ReadPostfix();
                RefuseDrawing(target, false);
                Need('=');
                return new AssignStatement(start, LastEnd, target, ReadExpression(), true) { End = LastEnd };
            }
            case VbaWord.Let:
            {
                at++;
                var target = ReadTarget();
                RefuseDrawing(target, false);
                Need('=');
                return new AssignStatement(start, LastEnd, target, ReadExpression(), false) { End = LastEnd };
            }
            case VbaWord.LSet or VbaWord.RSet:
            {
                at++;
                var target = ReadPostfix();
                Need('=');
                return new AlignStatement(start, LastEnd, target, ReadExpression(), token.Word == VbaWord.RSet) { End = LastEnd };
            }
            case VbaWord.Call:
                return ReadCall(start);
            case VbaWord.Dim:
                at++;
                return new LocalStatement(ReadVariables(start, Access.Default, false, isLocal: true));
            case VbaWord.Static:
                at++;
                return new LocalStatement(ReadVariables(start, Access.Default, true, isLocal: true));
            case VbaWord.Const:
                at++;
                return new LocalConstantStatement(ReadConstants(start, Access.Default));
            case VbaWord.ReDim:
                return ReadReDim(start);
            case VbaWord.Erase:
            {
                at++;
                var variables = new List<Expression>();
                do
                    variables.Add(ReadPostfix());
                while (Try(','));
                return new EraseStatement(start, LastEnd, variables);
            }
            case VbaWord.On:
                return ReadOn(start);
            case VbaWord.Resume:
                at++;
                if (AtEnd || IsWord(VbaWord.Else))
                    return new ResumeStatement(start, LastEnd, false, null);
                if (Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.Next })
                    return new ResumeStatement(start, Take().End, true, null);
                var label = TakeLabel();
                return new ResumeStatement(start, LastEnd, false, label == "0" ? null : label);
            case VbaWord.Return:
                at++;
                return new PlainStatement(start, LastEnd, PlainKind.Return);
            case VbaWord.Stop:
                at++;
                return new PlainStatement(start, LastEnd, PlainKind.Stop);
            case VbaWord.End:
                at++;
                return new PlainStatement(start, LastEnd, PlainKind.End);
            case VbaWord.Exit:
                return ReadExit(start);
            case VbaWord.RaiseEvent when !isStandard:
            {
                at++;
                var (name, _, _, _) = TakeName(isUse: true);
                var first = at;
                var arguments = Try('(') ? ReadArguments() : [];
                if (at == first + 2)
                    DropParentheses();
                // An event's arguments have no names.
                if (arguments.Find(a => a.Name != null) is { } named)
                    throw new Refused(VbaErrorCode.Syntax, named.NameStart, named.Value!.End, null);
                return new RaiseEventStatement(start, LastEnd, name, arguments);
            }
            case VbaWord.Debug:
                return ReadDebug(start);
            case VbaWord.Print or VbaWord.Write:
            {
                at++;
                // "Print 5" is for forms and the immediate window: a program without either learns so when it is compiled.
                if (!Current.Is('#') && token.Word == VbaWord.Print)
                    return ReadPrintItems(start, null, false, isPlain: true);
                var file = ReadFileNumber(needsSign: true);
                Need(',');
                return ReadPrintItems(start, file, token.Word == VbaWord.Write);
            }
            case VbaWord.Open:
                return ReadOpen(start);
            case VbaWord.Close:
            {
                at++;
                var files = new List<Expression>();
                if (!AtEnd && !IsWord(VbaWord.Else))
                {
                    do
                        files.Add(ReadFileNumber());
                    while (Try(','));
                }
                return new CloseStatement(start, LastEnd, files);
            }
            case VbaWord.Seek when !Next.Is('(') || Next.Is('#'):
                Mark();
                at++;
                return ReadFile(start, FileKind.Seek);
            case VbaWord.Get:
                at++;
                return ReadFile(start, FileKind.Get);
            case VbaWord.Put:
                at++;
                return ReadFile(start, FileKind.Put);
            case VbaWord.Lock or VbaWord.Unlock:
                at++;
                return ReadLock(start, token.Word == VbaWord.Lock ? FileKind.Lock : FileKind.Unlock);
            case VbaWord.Input:
            {
                Mark();
                at++;
                var file = ReadFileNumber(needsSign: true);
                var variables = new List<Expression?>();
                while (Try(','))
                    variables.Add(ReadTarget());
                if (variables.Count == 0)
                    throw Unexpected(VbaErrorCode.Expected, ",");
                return new FileStatement(start, LastEnd, FileKind.Input, file, variables);
            }
            case VbaWord.Attribute:
                var attribute = ReadAttribute();
                current?.Attributes.Add(attribute);
                return new EmptyStatement(start, LastEnd);
            case VbaWord.PSet or VbaWord.Circle or VbaWord.Scale:
                at++;
                return ReadDrawing(start, null, token.Word);
            case VbaWord.Me or VbaWord.Date or VbaWord.String or VbaWord.DoEvents or VbaWord.CDec or VbaWord.Int or VbaWord.Fix or VbaWord.Seek or VbaWord.Tab:
                return ReadAssignmentOrCall(start);
            case VbaWord.Private or VbaWord.Public or VbaWord.Friend or VbaWord.Global:
                throw Unexpected(VbaErrorCode.InvalidAttribute);
            case VbaWord.Enum or VbaWord.Type when current != null:
            {
                // The whole block is wrong here, not each of its lines.
                at++;
                var declared = module.Declarations.Count;
                var end = Current.End;
                if (token.Word == VbaWord.Type)
                    ReadTypeBlock(start, Access.Default);
                else
                    ReadEnumBlock(start, Access.Default);
                module.Declarations.RemoveRange(declared, module.Declarations.Count - declared);
                throw new Refused(VbaErrorCode.InvalidInsideProcedure, start, end, null);
            }
            case VbaWord.Declare when current != null:
                // Office's editor finds this one outside of the procedure: none of the module's run then.
                Note(VbaErrorCode.OnlyCommentsAfterEnd, start, token.End, ofModule: true);
                throw Unexpected(VbaErrorCode.InvalidInsideProcedure);
            case VbaWord.Option or VbaWord.Declare or VbaWord.Enum or VbaWord.Type or VbaWord.Implements or VbaWord.Event or VbaWord.DefBool or VbaWord.DefByte or VbaWord.DefCur or VbaWord.DefDate or VbaWord.DefDbl
                or VbaWord.DefInt or VbaWord.DefLng or VbaWord.DefObj or VbaWord.DefSng or VbaWord.DefStr or VbaWord.DefVar:
                throw Unexpected(VbaErrorCode.InvalidInsideProcedure);
        }
        throw Unexpected(VbaErrorCode.Syntax);
    }

    /// <summary>The token behind the closing parenthesis of the one opened here.</summary>
    VbaToken BehindParentheses(int from)
    {
        var level = 0;
        for (var i = from; i < tokens.Count && tokens[i].Kind != VbaTokenKind.EndOfLine; i++)
        {
            if (tokens[i].Is('('))
                level++;
            else if (tokens[i].Is(')') && --level == 0)
                return tokens[i + 1];
        }
        return tokens[^1];
    }

    /// <summary>Whether a value can begin with a token.</summary>
    static bool StartsOperand(VbaToken token) => token.Kind switch
    {
        VbaTokenKind.Name or VbaTokenKind.Number or VbaTokenKind.Text or VbaTokenKind.Date or VbaTokenKind.Bracketed => true,
        VbaTokenKind.Keyword => IsOperandWord(token.Word) || token.Word is VbaWord.New or VbaWord.Not or VbaWord.TypeOf or VbaWord.AddressOf,
        VbaTokenKind.Sign => token.Suffix is '(' or '-' or '+' or '.' or '!',
        _ => false,
    };

    /// <summary>
    /// "a = b", or a call without parentheses around its arguments: "Show (x), y". Parentheses behind a procedure's name belong to
    /// its first argument, those behind an array's to the variable; what follows them tells which it is.
    /// </summary>
    Statement ReadAssignmentOrCall(int start)
    {
        isStatement = true;
        var target = ReadPostfix(out var lastParenthesis, out var beforeParenthesis);
        if (target is MemberExpression { Bang: false } drawn)
        {
            if (drawn.Target != null && AtDrawing(out var method))
                return ReadDrawing(start, drawn, method);
            // Nothing can be called Print but what prints, and all behind it is printed: "o.Print(5) = 6" compares. ".Print 5" behind With is a call like any other.
            if (drawn.Target != null && tokens[at - 1].Word == VbaWord.Print)
            {
                marks?.Words.Add(tokens[at - 1].Start);
                if (Current.Is('='))
                    throw Unexpected(VbaErrorCode.Syntax);
                marks?.Arguments.Add(Current.Start);
                return new CallStatement(start, LastEnd, target, AtEnd || IsWord(VbaWord.Else) ? [] : ReadArgumentList(), false);
            }
        }
        if (Try('='))
            return new AssignStatement(start, LastEnd, target, ReadExpression(), false) { End = LastEnd };
        if (lastParenthesis >= 0)
        {
            // "Show(1, 2)" as a statement is an assignment without its other half, and so is "Show()".
            if (AtEnd && target is IndexExpression { Arguments.Count: not 1 })
                throw Unexpected(VbaErrorCode.Expected, "=");
            // "Show (1)(2)" reads as no call at all.
            if (beforeParenthesis is IndexExpression)
                throw new Refused(VbaErrorCode.Syntax, tokens[lastParenthesis].Start, LastEnd, null);
            at = lastParenthesis;
            target = beforeParenthesis!;
        }
        if (target is LiteralExpression)
            throw new Refused(VbaErrorCode.Syntax, target.Start, target.End, null);
        marks?.Arguments.Add(Current.Start);
        var arguments = AtEnd || IsWord(VbaWord.Else) ? [] : ReadArgumentList();
        return new CallStatement(start, LastEnd, target, arguments, false);
    }

    /// <summary>What a value is read into: something with a name, whatever that turns out to be.</summary>
    Expression ReadTarget()
    {
        var target = ReadPostfix();
        return target is LiteralExpression or ParenthesizedExpression ? throw new Refused(VbaErrorCode.Syntax, target.Start, target.End, null) : target;
    }

    /// <summary>What draws has a way of its own to be written, behind Let, Set and Call too: "Let o.Scale = 5" and "Call o.Line(5)" are none (measured).</summary>
    static void RefuseDrawing(Expression target, bool isCall)
    {
        var word = (target is IndexExpression index ? index.Target : target) is MemberExpression { Bang: false, Target: not null } member ? VbaWords.Find(member.Name) : VbaWord.None;
        if (word is VbaWord.PSet or VbaWord.Circle || word == VbaWord.Scale && !(isCall && target is MemberExpression) || word == VbaWord.Line && isCall && target is IndexExpression)
            throw new Refused(VbaErrorCode.Syntax, target.Start, target.End, null);
    }

    /// <summary>Whether a member of an object is read that begins a statement: behind some names stands more than arguments then, see <see cref="ReadDrawing"/>.</summary>
    bool isStatement;

    /// <summary>
    /// Whether the member just read is one of Basic's methods for printing and drawing with a list of its own behind it: "a.Print 5; 6", "a.Line (1, 2)-(3, 4)", "a.Circle (1, 2), 3". A statement
    /// that begins with an object's Circle, PSet or Scale can be nothing else: "a.Scale = 5" is none, "a.Line = 5" is one (measured).
    /// </summary>
    bool AtDrawing(out VbaWord method)
    {
        method = tokens[at - 1].Word;
        return method switch
        {
            VbaWord.Print => HasSemicolon(),
            VbaWord.PSet or VbaWord.Circle or VbaWord.Scale => !Current.Is('.') && !Current.Is('!'),
            VbaWord.Line => !Current.Is('.') && !Current.Is('!') && !Current.Is('='),
            _ => false,
        };

        bool HasSemicolon()
        {
            for (var i = at; tokens[i].Kind != VbaTokenKind.EndOfLine && !tokens[i].Is(':'); i++)
            {
                if (tokens[i].Is(';'))
                    return true;
            }
            return false;
        }
    }

    /// <summary>
    /// The methods of forms and reports that Basic has a way of its own to write for: points in parentheses, Step before those that count from the last one, a line and a scale from one point to
    /// another. They are calls with the numbers one after the other; objects of Office that know them are Access's reports. Without an object they mean nothing (measured).
    /// </summary>
    Statement ReadDrawing(int start, MemberExpression? target, VbaWord method)
    {
        var arguments = new List<Argument>();
        marks?.Words.Add(tokens[at - 1].Start);
        marks?.Arguments.Add(Current.Start);
        if (method == VbaWord.Print)
        {
            var printed = ReadPrintItems(start, null, false);
            foreach (var item in printed.Items)
            {
                if (item.Value != null)
                    arguments.Add(new Argument(item.Value));
            }
            return new CallStatement(start, LastEnd, target!, arguments, false) { IsDrawing = true, HasSigns = true };
        }
        if (method == VbaWord.Scale && AtEnd)
            return new CallStatement(start, LastEnd, (Expression?)target ?? new NameExpression(start, LastEnd, VbaWords.Text(method), '\0'), arguments, false) { IsDrawing = true };
        if (!Current.Is('-'))
            ReadPoint();
        if (method is VbaWord.Line or VbaWord.Scale)
        {
            // It joins two points and stands without blanks there.
            marks?.Joins.Add(Current.Start);
            Need('-');
            ReadPoint();
        }
        while (Try(','))
        {
            // "Line (1, 2)-(3, 4), , B": B draws a box and BF fills it.
            if (method == VbaWord.Line && Current is { Kind: VbaTokenKind.Name } sign && TextOf(sign) is var letters && (letters.Equals("B", StringComparison.OrdinalIgnoreCase) || letters.Equals("BF", StringComparison.OrdinalIgnoreCase)))
            {
                marks?.Instead.Add(sign.Start, letters.ToUpperInvariant());
                at++;
                arguments.Add(new Argument(new LiteralExpression(sign.Start, sign.End, VbaValue.Text(letters.ToUpperInvariant()))));
            }
            else
                arguments.Add(new Argument(Current.Is(',') || AtEnd ? null : ReadExpression()));
        }
        return new CallStatement(start, LastEnd, (Expression?)target ?? new NameExpression(start, LastEnd, VbaWords.Text(method), '\0'), arguments, false) { IsDrawing = true };

        void ReadPoint()
        {
            Try(VbaWord.Step);
            Need('(');
            arguments.Add(new Argument(ReadExpression()));
            Need(',');
            arguments.Add(new Argument(ReadExpression()));
            Need(')');
        }
    }

    Statement ReadCall(int start)
    {
        at++;
        // The functions that are words of the language give a value and do nothing.
        if (Current.Kind == VbaTokenKind.Keyword && IsFunctionWord(Current.Word) && Current.Word != VbaWord.CDec)
            throw Unexpected(VbaErrorCode.Syntax);
        var target = ReadPostfix();
        if (target is IndexExpression { Target: IndexExpression })
            throw new Refused(VbaErrorCode.Syntax, target.Start, target.End, null);
        RefuseDrawing(target, true);
        // "Call Show()" is written without the parentheses.
        if (target is IndexExpression { Arguments.Count: 0 })
            DropParentheses();
        return target is IndexExpression index
            ? new CallStatement(start, LastEnd, index.Target, index.Arguments, true)
            : new CallStatement(start, LastEnd, target, [], true);
    }

    void DropParentheses()
    {
        marks?.Dropped.Add(tokens[at - 1].Start);
        marks?.Dropped.Add(tokens[at - 2].Start);
    }

    MidStatement ReadMid(int start, bool bytes)
    {
        Mark();
        at += 2;
        var target = ReadPostfix();
        Need(',');
        var from = ReadExpression();
        var length = Try(',') ? ReadExpression() : null;
        Need(')');
        Need('=');
        var value = ReadExpression();
        return new MidStatement(start, LastEnd, target, from, length, value, bytes);
    }

    ReDimStatement ReadReDim(int start)
    {
        at++;
        var preserve = Try(VbaWord.Preserve);
        var variables = new List<Declarator>();
        do
        {
            // The variable may be more than a name: "ReDim a.b(5)", "ReDim .b(5)", "ReDim c(1).d(5)".
            var variableStart = Current.Start;
            int parenthesis;
            Expression? before;
            readsBounds = true;
            try
            {
                ReadPostfix(out parenthesis, out before);
            }
            finally
            {
                readsBounds = false;
            }
            if (parenthesis < 0)
                throw Unexpected(VbaErrorCode.Expected, "(");
            if (before is IndexExpression)
                throw new Refused(VbaErrorCode.Syntax, before.Start, LastEnd, null);
            at = parenthesis;
            var bounds = ReadBounds();
            if (bounds.Count == 0)
                throw new Refused(VbaErrorCode.ExpectedExpression, LastEnd - 1, LastEnd, null);
            var type = Try(VbaWord.As) ? ReadType(allowLength: true) : null;
            var name = before as NameExpression;
            variables.Add(new Declarator(variableStart, LastEnd, name?.Name ?? "", name?.Suffix ?? '\0') { NameEnd = before!.End, Bounds = bounds, Type = type, Target = before });
        }
        while (Try(','));
        return new ReDimStatement(start, LastEnd, preserve, variables);
    }

    Statement ReadExit(int start)
    {
        at++;
        var token = Current;
        var kind = token.Word switch
        {
            VbaWord.For => PlainKind.ExitFor, VbaWord.Do => PlainKind.ExitDo, VbaWord.Sub => PlainKind.ExitSub, VbaWord.Function => PlainKind.ExitFunction, VbaWord.Property => PlainKind.ExitProperty,
            _ => throw Unexpected(VbaErrorCode.Expected, "Do, For, Function, Property, Sub"),
        };
        at++;
        return new PlainStatement(start, LastEnd, kind);
    }

    Statement ReadOn(int start)
    {
        at++;
        if (Current is { Word: VbaWord.Error, Suffix: '\0' } && !Next.Is('('))
        {
            Mark();
            at++;
            if (Try(VbaWord.Resume))
            {
                Need(VbaWord.Next);
                return new OnErrorStatement(start, LastEnd, OnErrorKind.ResumeNext);
            }
            if (!TryGo(out var jump) || jump != JumpKind.GoTo)
                throw Unexpected(VbaErrorCode.Expected, "GoTo, Resume");
            if (Current.Is('-') && Next.Kind == VbaTokenKind.Number && text.AsSpan(Next.Start, Next.Length) is "1")
            {
                at += 2;
                return new OnErrorStatement(start, LastEnd, OnErrorKind.Clear);
            }
            var label = TakeLabel();
            return label == "0" ? new OnErrorStatement(start, LastEnd, OnErrorKind.Off) : new OnErrorStatement(start, LastEnd, OnErrorKind.GoTo, label);
        }
        var selector = ReadExpression();
        if (!TryGo(out var kind))
            throw Unexpected(VbaErrorCode.Expected, "GoTo, GoSub");
        var labels = new List<string>();
        do
            labels.Add(TakeLabel());
        while (Try(','));
        return new OnJumpStatement(start, LastEnd, kind, selector, labels);
    }

    // ---- Blocks

    Statement ReadIf(int start)
    {
        var canBeBlock = beginsLine;
        at++;
        var condition = ReadExpression();
        var goes = Current;
        if (goes.Word == VbaWord.GoTo || goes.Kind == VbaTokenKind.Name)
            Insert("Then");
        if (TryGo(out var kind))
        {
            // "If a GoTo 10": the old way to write "If a Then GoTo 10".
            var jump = new JumpStatement(goes.Start, LastEnd, kind, TakeLabel()) { End = LastEnd };
            return new IfStatement(start, LastEnd, [new IfClause(start, condition, new Block([jump])) { ConditionEnd = condition.End }], true);
        }
        Need(VbaWord.Then);
        if (!AtLineEnd)
            return Enter(() => ReadLineIf(start, condition), VbaWord.If);
        var headEnd = LastEnd;
        if (!canBeBlock)
            throw new Refused(VbaErrorCode.Syntax, start, headEnd, null);
        return Enter(() =>
        {
            var clauses = new List<IfClause>();
            var (clauseStart, clauseEnd, test) = (start, headEnd, (Expression?)condition);
            while (true)
            {
                var body = ReadBlock();
                clauses.Add(new IfClause(clauseStart, test, body) { ConditionEnd = clauseEnd });
                if (!Closed(VbaWord.If, VbaErrorCode.BlockIfWithoutEndIf, start, headEnd))
                    return new IfStatement(start, LastEnd, clauses, false) { FootStart = Current.Start };
                var foot = Current;
                if (foot.Word == VbaWord.EndIf)
                {
                    at++;
                    return new IfStatement(start, LastEnd, clauses, false) { FootStart = foot.Start };
                }
                if (foot.Word == VbaWord.End)
                {
                    at += 2;
                    return new IfStatement(start, LastEnd, clauses, false) { FootStart = foot.Start };
                }
                at++;
                clauseStart = foot.Start;
                if (clauses[^1].Condition == null)
                    Note(VbaErrorCode.ElseWithoutIf, foot.Start, foot.End);
                if (foot.Word == VbaWord.ElseIf)
                {
                    try
                    {
                        test = ReadExpression();
                        Need(VbaWord.Then);
                    }
                    catch (Refused refused)
                    {
                        Note(refused);
                        SkipLine();
                        test = new LiteralExpression(foot.Start, foot.End, VbaValue.Boolean(false));
                    }
                }
                else
                {
                    test = null;
                    // A block's Else stands alone: what follows it is a statement of its own.
                    if (!AtEnd)
                        Insert(":");
                }
                clauseEnd = LastEnd;
            }
        }, VbaWord.If);
    }

    /// <summary>
    /// "If a Then b: c Else d" in one line; numbers instead of statements are lines to go to. It is a block whose end is the line's: in
    /// "If a Then If b Then c Else d" the Else is the inner one's, and another behind it the outer one's, though not right behind the first (measured).
    /// </summary>
    Statement ReadLineIf(int start, Expression condition)
    {
        var clauses = new List<IfClause>();
        var headEnd = LastEnd;
        lineIfs++;
        try
        {
            clauses.Add(new IfClause(start, condition, ReadLineStatements()) { ConditionEnd = headEnd });
            if (IsWord(VbaWord.Else))
            {
                // "If a Then b: Else c" is written without the colon.
                if (tokens[at - 1].Is(':'))
                    marks?.Dropped.Add(tokens[at - 1].Start);
                var clause = Take();
                clauses.Add(new IfClause(clause.Start, null, ReadLineStatements()) { ConditionEnd = clause.End });
            }
            if (IsWord(VbaWord.Else) && (tokens[at - 1].Word == VbaWord.Else || lineIfs == 1))
                throw Unexpected(tokens[at - 1].Word == VbaWord.Else ? VbaErrorCode.ElseWithoutIf : VbaErrorCode.Syntax);
        }
        finally
        {
            lineIfs--;
        }
        return new IfStatement(start, LastEnd, clauses, true) { FootStart = LastEnd };
    }

    Block ReadLineStatements()
    {
        var statements = new List<Statement>();
        while (!AtLineEnd)
        {
            if (Try(':'))
                continue;
            if (IsWord(VbaWord.Else))
                break;
            if (statements.Count == 0 && Current.Kind == VbaTokenKind.Number)
            {
                var start = Current.Start;
                Insert("GoTo");
                statements.Add(new JumpStatement(start, Current.End, JumpKind.GoTo, TakeLabel()));
            }
            else
            {
                if (Closes(out _, out var error))
                    throw new Refused(error, Current.Start, Next.Kind is VbaTokenKind.Keyword ? Next.End : Current.End, null);
                beginsLine = false;
                statements.Add(ReadStatement());
            }
            if (!AtEnd && !IsWord(VbaWord.Else))
                throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
        }
        return new Block(statements);
    }

    Statement ReadFor(int start)
    {
        at++;
        if (Try(VbaWord.Each))
        {
            var item = ReadPostfix();
            Need(VbaWord.In);
            var group = ReadExpression();
            // "In New Collection", "In 5" and "In Nothing" are no statements: a group has a name or is what a member or a function gives.
            if (group is not (NameExpression or MemberExpression or IndexExpression or MeExpression))
                throw new Refused(VbaErrorCode.Syntax, group.Start, group.End, null);
            NeedEnd();
            var headEnd = LastEnd;
            var body = ReadBlock();
            var each = new ForEachStatement(start, LastEnd, item, group, body);
            (each.NextVariable, each.FootStart, each.FootEnd) = ReadNext(start, headEnd);
            each.End = LastEnd;
            return each;
        }
        else
        {
            var variable = ReadPostfix();
            Need('=');
            var from = ReadExpression();
            Need(VbaWord.To);
            var to = ReadExpression();
            var step = Current.Word == VbaWord.Step ? ReadStep() : null;
            NeedEnd();
            var headEnd = LastEnd;
            var body = ReadBlock();
            var loop = new ForStatement(start, headEnd, variable, from, to, step, body);
            (loop.NextVariable, loop.FootStart, loop.FootEnd) = ReadNext(start, headEnd);
            loop.End = LastEnd;
            return loop;
        }

        Expression ReadStep()
        {
            Mark();
            at++;
            return ReadExpression();
        }
    }

    /// <summary>The Next of a loop, with the variable it names; "Next j, i" ends the loops around it too.</summary>
    (Expression? Variable, int Start, int End) ReadNext(int start, int headEnd)
    {
        if (pendingNext != null)
        {
            var next = pendingNext.Dequeue();
            if (pendingNext.Count == 0)
                pendingNext = null;
            else
                CheckPending();
            return (next, next.Start, next.End);
        }
        if (!Closed(VbaWord.For, VbaErrorCode.ForWithoutNext, start, headEnd))
            return (null, Current.Start, Current.Start);
        var foot = Take();
        if (AtEnd)
            return (null, foot.Start, foot.End);
        var variable = ReadPostfix();
        var end = LastEnd;
        while (Try(','))
            (pendingNext ??= new Queue<Expression>()).Enqueue(ReadPostfix());
        CheckPending();
        return (variable, foot.Start, end);

        // The block around this loop has to be the loop the next variable ends.
        void CheckPending()
        {
            if (pendingNext == null || open.Count > 1 && open[^2] == VbaWord.For)
                return;
            var next = pendingNext.Peek();
            pendingNext = null;
            if (lineIfs > 0)
                throw new Refused(VbaErrorCode.NextWithoutFor, next.Start, next.End, null);
            Note(VbaErrorCode.NextWithoutFor, next.Start, next.End);
        }
    }

    Statement ReadDo(int start)
    {
        at++;
        Expression? condition = null;
        var until = false;
        if (Current.Word is VbaWord.While or VbaWord.Until && !AtEnd)
        {
            until = Take().Word == VbaWord.Until;
            condition = ReadExpression();
        }
        NeedEnd();
        var headEnd = LastEnd;
        var body = ReadBlock();
        if (!Closed(VbaWord.Do, VbaErrorCode.DoWithoutLoop, start, headEnd))
            return new DoStatement(start, LastEnd, condition, until, false, false, body) { FootStart = Current.Start };
        var foot = Take();
        if (AtEnd)
            return new DoStatement(start, LastEnd, condition, until, false, false, body) { FootStart = foot.Start };
        if (Current.Word is not (VbaWord.While or VbaWord.Until))
            throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
        // A loop has one condition: with another at its end Office finds no Do for the Loop.
        if (condition != null)
            Note(VbaErrorCode.LoopWithoutDo, foot.Start, foot.End);
        until = Take().Word == VbaWord.Until;
        condition = ReadExpression();
        return new DoStatement(start, LastEnd, condition, until, true, false, body) { FootStart = foot.Start };
    }

    Statement ReadWhile(int start)
    {
        at++;
        var condition = ReadExpression();
        NeedEnd();
        var headEnd = LastEnd;
        var body = ReadBlock();
        var foot = Current.Start;
        if (Closed(VbaWord.While, VbaErrorCode.WhileWithoutWend, start, headEnd))
            at++;
        return new DoStatement(start, LastEnd, condition, false, false, true, body) { FootStart = foot };
    }

    Statement ReadWith(int start)
    {
        at++;
        var target = Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.New } ? ReadExpression() : ReadPostfix();
        NeedEnd();
        var headEnd = LastEnd;
        var body = ReadBlock();
        var foot = Current.Start;
        if (Closed(VbaWord.With, VbaErrorCode.WithWithoutEndWith, start, headEnd))
            at += 2;
        return new WithStatement(start, LastEnd, target, body) { FootStart = foot };
    }

    Statement ReadSelect(int start)
    {
        at++;
        Need(VbaWord.Case);
        var value = ReadExpression();
        NeedEnd();
        var headEnd = LastEnd;
        var cases = new List<CaseClause>();
        // Between the head and the first Case only declarations and comments may stand.
        var before = ReadBlock();
        if (before.Statements.Find(s => s is not (LocalStatement or LocalConstantStatement or EmptyStatement)) is { } first)
            Note(VbaErrorCode.StatementBeforeCase, first.Start, first.End);
        while (true)
        {
            if (!Closed(VbaWord.Select, VbaErrorCode.SelectWithoutEndSelect, start, headEnd))
                return new SelectStatement(start, LastEnd, value, before, cases) { FootStart = Current.Start };
            var foot = Current;
            if (foot.Word == VbaWord.End)
            {
                at += 2;
                return new SelectStatement(start, LastEnd, value, before, cases) { FootStart = foot.Start };
            }
            // Behind Case Else nothing but the end can stand.
            if (cases.Count > 0 && cases[^1].Tests == null)
                Note(VbaErrorCode.CaseWithoutSelect, foot.Start, foot.End);
            at++;
            List<CaseTest>? tests = null;
            try
            {
                if (!Try(VbaWord.Else))
                {
                    tests = [];
                    do
                        tests.Add(ReadCaseTest());
                    while (Try(','));
                }
                NeedEnd();
            }
            catch (Refused refused)
            {
                Note(refused);
                SkipLine();
            }
            var caseEnd = LastEnd;
            cases.Add(new CaseClause(foot.Start, caseEnd, tests, ReadBlock()));
        }
    }

    CaseTest ReadCaseTest()
    {
        var said = Try(VbaWord.Is);
        if (said || Current.Kind == VbaTokenKind.Sign && Current.Suffix is '=' or '≠' or '<' or '>' or '≤' or '≥')
        {
            var comparison = Comparison(Current);
            if (comparison == Operator.None)
                throw Unexpected(VbaErrorCode.Expected, "< <= = >= > <>");
            if (!said)
                Insert("Is");
            at++;
            return new CaseTest(ReadExpression(), null, comparison);
        }
        var value = ReadExpression();
        return new CaseTest(value, Try(VbaWord.To) ? ReadExpression() : null, Operator.Equal);
    }

    // ---- Files and printing

    /// <summary>The number of an open file, with "#" before it or, where the statement can do without, without.</summary>
    Expression ReadFileNumber(bool needsSign = false)
    {
        if (!Try('#') && needsSign)
            throw Unexpected(VbaErrorCode.Expected, "#");
        return ReadExpression();
    }

    FileStatement ReadFile(int start, FileKind kind)
    {
        var file = ReadFileNumber(needsSign: kind == FileKind.Width);
        var arguments = new List<Expression?>();
        if (kind is FileKind.Get or FileKind.Put)
        {
            Need(',');
            arguments.Add(Current.Is(',') ? null : ReadExpression());
            Need(',');
            arguments.Add(ReadExpression());
        }
        else
        {
            Need(',');
            arguments.Add(ReadExpression());
        }
        return new FileStatement(start, LastEnd, kind, file, arguments);
    }

    /// <summary>Lock #1; Lock #1, 5; Lock #1, 1 To 5; Lock #1, To 5.</summary>
    FileStatement ReadLock(int start, FileKind kind)
    {
        var file = ReadFileNumber();
        var arguments = new List<Expression?>();
        if (Try(','))
        {
            arguments.Add(IsWord(VbaWord.To) ? null : ReadExpression());
            if (Try(VbaWord.To))
                arguments.Add(ReadExpression());
        }
        return new FileStatement(start, LastEnd, kind, file, arguments);
    }

    OpenStatement ReadOpen(int start)
    {
        at++;
        var path = ReadExpression();
        var (mode, access, locks) = (VbaWord.Random, VbaFileAccess.None, VbaFileAccess.None);
        if (Try(VbaWord.For))
        {
            if (Current.Word is not (VbaWord.Append or VbaWord.Binary or VbaWord.Input or VbaWord.Output or VbaWord.Random))
                throw Unexpected(VbaErrorCode.Expected, "Append, Binary, Input, Output, Random");
            Mark();
            mode = Take().Word;
        }
        else
            Insert("For Random");
        if (Current.Word == VbaWord.Access && Current.Kind == VbaTokenKind.Name)
        {
            Mark();
            at++;
            access = ReadAccess();
            if (access == VbaFileAccess.None)
                throw Unexpected(VbaErrorCode.Expected, "Read, Write");
            // A file for Output is not read, one for Input not written.
            if (mode == VbaWord.Output && access == VbaFileAccess.Read || mode == VbaWord.Input && access == VbaFileAccess.Write)
                throw new Refused(VbaErrorCode.Syntax, start, LastEnd, null);
        }
        if (!Try(VbaWord.Shared))
        {
            if (Try(VbaWord.Lock))
                locks = ReadAccess();
            else if (Current.Word is VbaWord.Read or VbaWord.Write)
                locks = ReadAccess();
        }
        Need(VbaWord.As);
        // "As#1" is written "As 1" (measured).
        if (Current.Is('#') && !Current.Spaced)
            marks?.Dropped.Add(Current.Start);
        var file = ReadFileNumber();
        Expression? length = null;
        if (Current.Word == VbaWord.Len)
        {
            at++;
            Need('=');
            length = ReadExpression();
        }
        return new OpenStatement(start, LastEnd, path, file) { Mode = mode, Access = access, Lock = locks, Length = length };

        VbaFileAccess ReadAccess()
        {
            var read = Try(VbaWord.Read) ? VbaFileAccess.Read : VbaFileAccess.None;
            return read | (Try(VbaWord.Write) ? VbaFileAccess.Write : VbaFileAccess.None);
        }
    }

    Statement ReadDebug(int start)
    {
        at++;
        // "Debug . Print a" is none.
        if (Current.Spaced)
            throw Unexpected(VbaErrorCode.Syntax);
        Need('.');
        Mark();
        var token = Current;
        if (token.Word == VbaWord.Print)
        {
            at++;
            return ReadPrintItems(start, null, false);
        }
        if (token.Word == VbaWord.Assert)
        {
            at++;
            var condition = ReadExpression();
            return new AssertStatement(start, LastEnd, condition);
        }
        throw Unexpected(VbaErrorCode.Expected, "Assert, Print");
    }

    /// <summary>What Print writes: values with ";", "," or nothing between them, Spc(n) and Tab(n); Write takes the same.</summary>
    PrintStatement ReadPrintItems(int start, Expression? file, bool isWrite, bool isPlain = false)
    {
        var items = new List<PrintItem>();
        marks?.Arguments.Add(Current.Start);
        while (!AtEnd && !IsWord(VbaWord.Else))
        {
            if (Current.Is(';') || Current.Is(','))
            {
                var sign = Take().Suffix;
                if (items.Count > 0 && items[^1].Sign == '\0')
                    items[^1].Sign = sign;
                else
                    items.Add(new PrintItem(PrintItemKind.Nothing, null, sign));
                continue;
            }
            if (items.Count > 0 && items[^1].Sign == '\0')
                Insert(";");
            if (Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.Spc })
            {
                at++;
                Need('(');
                items.Add(new PrintItem(PrintItemKind.Spc, ReadExpression(), '\0'));
                Need(')');
            }
            else if (Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.Tab })
            {
                at++;
                Expression? column = null;
                if (Try('('))
                {
                    column = ReadExpression();
                    Need(')');
                }
                items.Add(new PrintItem(PrintItemKind.Tab, column, '\0'));
            }
            else
                items.Add(new PrintItem(PrintItemKind.Value, ReadExpression(), '\0'));
        }
        return new PrintStatement(start, LastEnd, file, items, isWrite) { IsPlain = isPlain };
    }
}
