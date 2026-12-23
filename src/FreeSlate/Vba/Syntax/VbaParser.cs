namespace FreeSlate.Vba.Syntax;

/// <summary>
/// Reads a module into its syntax tree ([MS-VBAL] 5). What is no statement is noted as an error and skipped to the end of its line,
/// so that every error of a module is found at once.
/// </summary>
sealed partial class VbaParser
{
    /// <summary>How deep blocks and expressions may stand in each other: a text is data, and nobody writes that.</summary>
    const int MostNested = 200;

    readonly string name, text;
    readonly ModuleSyntax module;
    readonly List<VbaToken> tokens = [];
    readonly Dictionary<string, string> names = new(StringComparer.Ordinal);
    int at, depth;

    /// <summary>What is wrong in the statement being read: it is given up, the next line goes on.</summary>
    sealed class Refused(VbaErrorCode code, int start, int end, string? detail) : Exception
    {
        public (VbaErrorCode Code, int Start, int End, string? Detail) What { get; } = (code, start, end, detail);
    }

    VbaParser(string name, string text, List<VbaToken> all, List<int> lineStarts)
    {
        (this.name, this.text) = (name, text);
        module = new ModuleSyntax { Text = text, Tokens = all, LineStarts = lineStarts };
    }

    /// <summary>Reads a module; the constants are those of conditional compilation set for the project ("Trial = 1 : Level = 2").</summary>
    public static ModuleSyntax Read(string name, string text, string constants = "")
    {
        var (all, lineStarts) = VbaLexer.Read(text);
        var parser = new VbaParser(name, text, all, lineStarts);
        new Conditional(parser, constants).Run();
        parser.ReadModule();
        return parser.module;
    }

    /// <summary>
    /// Reads statements that stand alone, as typed into the immediate window, or, with <paramref name="expression"/>, an expression
    /// ("? a" prints one).
    /// </summary>
    public static (Block Body, Expression? Value, ModuleSyntax Module) ReadLine(string text, bool expression)
    {
        var (all, lineStarts) = VbaLexer.Read(text);
        var parser = new VbaParser("", text, all, lineStarts);
        parser.tokens.AddRange(all.Where(t => t.Kind != VbaTokenKind.Comment));
        if (!expression)
            return (parser.ReadBody(), null, parser.module);
        try
        {
            var value = parser.ReadExpression();
            if (parser.Current.Kind != VbaTokenKind.EndOfLine)
                throw parser.Unexpected(VbaErrorCode.ExpectedEndOfStatement);
            return (new Block([]), value, parser.module);
        }
        catch (Refused refused)
        {
            parser.Note(refused);
            return (new Block([]), null, parser.module);
        }
    }

    // ---- Tokens

    VbaToken Current => tokens[at];

    VbaToken Next => tokens[Math.Min(at + 1, tokens.Count - 1)];

    bool AtLineEnd => Current.Kind == VbaTokenKind.EndOfLine;

    /// <summary>Whether the statement ends here: at the end of the line or a colon.</summary>
    bool AtEnd => Current.Kind == VbaTokenKind.EndOfLine || Current.Is(':');

    bool AtFileEnd => Current.Kind == VbaTokenKind.EndOfLine && at == tokens.Count - 1;

    /// <summary>The end of the last token taken.</summary>
    int LastEnd => at > 0 ? tokens[at - 1].End : 0;

    bool IsWord(VbaWord word) => Is(Current, word);

    static bool Is(VbaToken token, VbaWord word) => token.Word == word && token.Kind is VbaTokenKind.Keyword or VbaTokenKind.Name;

    VbaToken Take() => tokens[at++];

    bool Try(VbaWord word)
    {
        if (!IsWord(word))
            return false;
        at++;
        return true;
    }

    bool Try(char sign)
    {
        if (!Current.Is(sign))
            return false;
        at++;
        return true;
    }

    void Need(VbaWord word)
    {
        if (!Try(word))
            throw Unexpected(VbaErrorCode.Expected, VbaWords.Text(word));
    }

    void Need(char sign)
    {
        if (!Try(sign))
            throw Unexpected(VbaErrorCode.Expected, sign.ToString());
    }

    /// <summary>The error for a token that cannot stand here; one that is wrong in itself says what is wrong with it.</summary>
    Refused Unexpected(VbaErrorCode code, string? detail = null)
    {
        var token = Current;
        return token.Kind == VbaTokenKind.Bad ? new Refused((VbaErrorCode)token.Value!, token.Start, token.End, null) : new Refused(code, token.Start, Math.Max(token.End, token.Start), detail);
    }

    void Note(Refused refused) => Note(refused.What.Code, refused.What.Start, refused.What.End, refused.What.Detail);

    internal void Note(VbaErrorCode code, int start, int end, string? detail = null) => module.Errors.Add(Error(module, name, code, start, end, detail));

    internal static VbaCompileError Error(ModuleSyntax module, string name, VbaErrorCode code, int start, int end, string? detail)
    {
        // An error at the end of a line marks the last character before it.
        start = Math.Min(start, module.Text.Length);
        if (end <= start)
            (start, end) = start > 0 && (start == module.Text.Length || module.Text[start] is '\r' or '\n') && module.Text[start - 1] is not ('\r' or '\n') ? (start - 1, start) : (start, Math.Min(start + 1, module.Text.Length));
        var line = module.LineOf(start);
        return new VbaCompileError(name, code, VbaMessages.Of(code, detail), start, end - start, line, start - module.LineStarts[line]);
    }

    /// <summary>Goes on behind the end of the line.</summary>
    void SkipLine()
    {
        depth = 0;
        while (!AtLineEnd)
            at++;
        if (at < tokens.Count - 1)
            at++;
    }

    /// <summary>The statement has to end here.</summary>
    void NeedEnd()
    {
        if (!AtEnd)
            throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
    }

    void NeedLineEnd()
    {
        if (!AtLineEnd)
            throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
    }

    /// <summary>The text of a name without the sign of its type, each text once in memory.</summary>
    string TextOf(VbaToken token)
    {
        var span = text.AsSpan(token.Start, token.Length - (token.Suffix == '\0' ? 0 : 1));
        if (names.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(span, out var known))
            return known;
        var made = span.ToString();
        return names[made] = made;
    }

    /// <summary>Takes a name a program gives itself: no word of the language, or one in brackets.</summary>
    (string Name, char Suffix, int Start, int End) TakeName(VbaErrorCode otherwise = VbaErrorCode.ExpectedName)
    {
        var token = Current;
        if (token.Kind == VbaTokenKind.Bracketed)
        {
            at++;
            return ((string)token.Value!, '\0', token.Start, token.End);
        }
        if (token.Kind != VbaTokenKind.Name)
            throw Unexpected(otherwise);
        at++;
        return (TextOf(token), token.Suffix, token.Start, token.End);
    }

    // ---- The module

    void ReadModule()
    {
        while (!AtFileEnd)
        {
            try
            {
                if (AtEnd)
                    at++;
                else
                    ReadDeclaration();
            }
            catch (Refused refused)
            {
                Note(refused);
                SkipLine();
            }
        }
    }

    void Declared(Declaration declaration)
    {
        NeedEnd();
        if (module.Procedures.Count > 0 && declaration is not AttributeDeclaration)
            Note(VbaErrorCode.OnlyCommentsAfterEnd, declaration.Start, declaration.End);
        module.Declarations.Add(declaration);
    }

    void ReadDeclaration()
    {
        var token = Current;
        var start = token.Start;
        switch (token.Kind == VbaTokenKind.Keyword || token.Word == VbaWord.Attribute ? token.Word : VbaWord.None)
        {
            case VbaWord.Option:
                at++;
                Declared(ReadOption(start));
                return;
            case VbaWord.Attribute:
                Declared(ReadAttribute());
                return;
            case VbaWord.DefBool or VbaWord.DefByte or VbaWord.DefCur or VbaWord.DefDate or VbaWord.DefDbl or VbaWord.DefDec or VbaWord.DefInt or VbaWord.DefLng or VbaWord.DefLngLng
                or VbaWord.DefLngPtr or VbaWord.DefObj or VbaWord.DefSng or VbaWord.DefStr or VbaWord.DefVar:
                at++;
                Declared(ReadDef(start, token.Word));
                return;
            case VbaWord.Implements:
                at++;
                var type = ReadType();
                Declared(new ImplementsDeclaration(start, LastEnd, type));
                return;
        }
        var access = Access.Default;
        if (token.Kind == VbaTokenKind.Keyword)
        {
            access = token.Word switch
            {
                VbaWord.Private => Access.Private, VbaWord.Public => Access.Public, VbaWord.Global => Access.Global, VbaWord.Friend => Access.Friend, _ => Access.Default,
            };
            if (access != Access.Default)
                at++;
        }
        var isStatic = Try(VbaWord.Static);
        token = Current;
        switch (token.Word)
        {
            case VbaWord.Sub or VbaWord.Function when token.Kind == VbaTokenKind.Keyword:
                ReadProcedure(start, access, isStatic);
                return;
            case VbaWord.Property when Next.Word is VbaWord.Get or VbaWord.Let or VbaWord.Set && Next.Kind == VbaTokenKind.Keyword:
                ReadProcedure(start, access, isStatic);
                return;
            case VbaWord.Dim when access == Access.Default && !isStatic:
                at++;
                Declared(ReadVariables(start, access, false));
                return;
            case VbaWord.Const:
                at++;
                Declared(ReadConstants(start, access));
                return;
            case VbaWord.Type when token.Kind == VbaTokenKind.Keyword:
                at++;
                ReadTypeBlock(start, access);
                return;
            case VbaWord.Enum when token.Kind == VbaTokenKind.Keyword:
                at++;
                ReadEnumBlock(start, access);
                return;
            case VbaWord.Declare when token.Kind == VbaTokenKind.Keyword:
                at++;
                Declared(ReadDeclare(start, access));
                return;
            case VbaWord.Event when token.Kind == VbaTokenKind.Keyword:
                at++;
                var (name, _, _, _) = TakeName();
                Declared(new EventDeclaration(start, LastEnd, access, name, ReadParameters()));
                return;
            default:
                if (access != Access.Default || isStatic)
                {
                    if (isStatic && access == Access.Default)
                        throw new Refused(VbaErrorCode.InvalidOutsideProcedure, start, LastEnd, null);
                    Declared(ReadVariables(start, access, isStatic));
                    return;
                }
                throw Outside(token);
        }
    }

    /// <summary>What stands outside of all procedures and is no declaration: a statement that belongs into one, or nothing the language has.</summary>
    Refused Outside(VbaToken token)
    {
        if (token.Kind == VbaTokenKind.Bad)
            return Unexpected(VbaErrorCode.Syntax);
        var start = token.Start;
        if (token.Is(VbaWord.End) && Next.Word is VbaWord.Sub or VbaWord.Function or VbaWord.Property)
            return new Refused(VbaErrorCode.OnlyCommentsAfterEnd, start, Next.End, null);
        // A statement that can be read is one that stands in the wrong place, any other line is an error of its own.
        var before = module.Errors.Count;
        var from = at;
        try
        {
            ReadStatement();
        }
        catch (Refused refused)
        {
            return refused;
        }
        if (module.Errors.Count > before)
            module.Errors.RemoveRange(before, module.Errors.Count - before);
        var end = Math.Max(LastEnd, start);
        at = from;
        return new Refused(VbaErrorCode.InvalidOutsideProcedure, start, end, null);
    }

    OptionDeclaration ReadOption(int start)
    {
        var token = Take();
        switch (token.Word)
        {
            case VbaWord.Explicit:
                return new OptionDeclaration(start, LastEnd, VbaWord.Explicit);
            case VbaWord.Base:
                if (Current.Kind == VbaTokenKind.Number && Current.Value is VbaValue { Kind: VbaKind.Integer } number && number.ToInt32() is 0 or 1)
                    return new OptionDeclaration(start, Take().End, VbaWord.Base, number: ((VbaValue)tokens[at - 1].Value!).ToInt32());
                throw Unexpected(VbaErrorCode.Expected, "0, 1");
            case VbaWord.Compare:
                if (Current.Word is VbaWord.Binary or VbaWord.Text or VbaWord.Database)
                    return new OptionDeclaration(start, Take().End, VbaWord.Compare, tokens[at - 1].Word);
                throw Unexpected(VbaErrorCode.Expected, "Text, Binary");
            case VbaWord.Private when IsWord(VbaWord.Module):
                return new OptionDeclaration(start, Take().End, VbaWord.Private);
        }
        at--;
        throw Unexpected(VbaErrorCode.Expected, "Base, Compare, Explicit, Private");
    }

    AttributeDeclaration ReadAttribute()
    {
        var start = Take().Start;
        var (name, _, _, _) = TakeName();
        string? target = null;
        if (Try('.'))
            (target, (name, _, _, _)) = (name, TakeName());
        Need('=');
        var values = new List<VbaValue>();
        do
        {
            var negative = Try('-');
            var token = Current;
            switch (token.Kind)
            {
                case VbaTokenKind.Number or VbaTokenKind.Text or VbaTokenKind.Date:
                    var value = token.Kind == VbaTokenKind.Text ? VbaValue.Text((string)token.Value!) : (VbaValue)token.Value!;
                    values.Add(negative ? VbaValue.Double(-value.ToDouble()) : value);
                    break;
                case VbaTokenKind.Keyword when token.Word is VbaWord.True or VbaWord.False:
                    values.Add(VbaValue.Boolean(token.Word == VbaWord.True));
                    break;
                default:
                    throw Unexpected(VbaErrorCode.ParameterlessAttribute);
            }
            at++;
        }
        while (Try(','));
        return new AttributeDeclaration(start, LastEnd, target, name, values);
    }

    DefDeclaration ReadDef(int start, VbaWord word)
    {
        var letters = new List<(char, char)>();
        do
        {
            var from = Letter();
            letters.Add((from, Try('-') ? Letter() : from));
        }
        while (Try(','));
        return new DefDeclaration(start, LastEnd, word, letters);

        char Letter()
        {
            var token = Current;
            if (token.Kind is not (VbaTokenKind.Name or VbaTokenKind.Keyword) || token.Length != 1 || !char.IsAsciiLetter(text[token.Start]))
                throw Unexpected(VbaErrorCode.Expected, "A-Z");
            at++;
            return char.ToUpperInvariant(text[token.Start]);
        }
    }

    VariableDeclaration ReadVariables(int start, Access access, bool isStatic)
    {
        var variables = new List<Declarator>();
        do
        {
            var withEvents = Current is { Kind: VbaTokenKind.Keyword, Word: VbaWord.WithEvents };
            if (withEvents)
                at++;
            variables.Add(ReadVariable(withEvents));
        }
        while (Try(','));
        return new VariableDeclaration(start, LastEnd, access, variables, isStatic);
    }

    Declarator ReadVariable(bool withEvents = false)
    {
        var (name, suffix, start, nameEnd) = TakeName();
        var bounds = Current.Is('(') ? ReadBounds() : null;
        var type = Try(VbaWord.As) ? ReadType(allowNew: true, allowLength: true) : null;
        if (type != null && suffix != '\0')
            throw new Refused(VbaErrorCode.InvalidTypeCharacter, start, nameEnd, null);
        return new Declarator(start, LastEnd, name, suffix) { NameEnd = nameEnd, Bounds = bounds, Type = type, WithEvents = withEvents };
    }

    /// <summary>The bounds of an array in parentheses: none ("()"), "5", "1 To 5", several with commas.</summary>
    List<Bounds> ReadBounds()
    {
        Need('(');
        var bounds = new List<Bounds>();
        if (Try(')'))
            return bounds;
        do
        {
            var first = ReadExpression();
            bounds.Add(Try(VbaWord.To) ? new Bounds(first, ReadExpression()) : new Bounds(null, first));
        }
        while (Try(','));
        Need(')');
        return bounds;
    }

    ConstantDeclaration ReadConstants(int start, Access access)
    {
        var constants = new List<Declarator>();
        do
        {
            var (name, suffix, nameStart, nameEnd) = TakeName();
            var type = Try(VbaWord.As) ? ReadType(allowLength: true) : null;
            if (type != null && suffix != '\0')
                throw new Refused(VbaErrorCode.InvalidTypeCharacter, nameStart, nameEnd, null);
            if (!Current.Is('='))
                throw Unexpected(VbaErrorCode.Expected, "=");
            at++;
            constants.Add(new Declarator(nameStart, LastEnd, name, suffix) { NameEnd = nameEnd, Type = type, Value = ReadExpression() });
        }
        while (Try(','));
        return new ConstantDeclaration(start, LastEnd, access, constants);
    }

    /// <summary>The name of a type behind As, Is, New or Implements.</summary>
    TypeReference ReadType(bool allowNew = false, bool allowLength = false)
    {
        var start = Current.Start;
        var isNew = allowNew && Try(VbaWord.New);
        var token = Current;
        if (token.Kind == VbaTokenKind.Keyword && token.Word is VbaWord.Boolean or VbaWord.Byte or VbaWord.Currency or VbaWord.Date or VbaWord.Double or VbaWord.Integer or VbaWord.Long
            or VbaWord.LongLong or VbaWord.LongPtr or VbaWord.Single or VbaWord.String or VbaWord.Variant or VbaWord.Any or VbaWord.Decimal)
        {
            at++;
            Expression? length = null;
            if (token.Word == VbaWord.String && Current.Is('*'))
            {
                if (!allowLength)
                    throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
                at++;
                length = ReadPostfix();
            }
            return new TypeReference(start, LastEnd, null, VbaWords.Text(token.Word)) { IsNew = isNew, Word = token.Word, Length = length };
        }
        var (name, suffix, _, _) = TakeName(VbaErrorCode.Expected);
        if (suffix != '\0')
            throw new Refused(VbaErrorCode.Syntax, token.Start, token.End, null);
        string? library = null, project = null;
        while (Try('.'))
        {
            if (project != null)
                throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
            (project, library, name) = (library, name, TakeName().Name);
        }
        return new TypeReference(start, LastEnd, library, name) { IsNew = isNew, Project = project, Word = library == null && token.Word == VbaWord.Object ? VbaWord.Object : VbaWord.None };
    }

    void ReadTypeBlock(int start, Access access)
    {
        var (name, _, _, _) = TakeName();
        var headEnd = LastEnd;
        NeedEnd();
        var fields = new List<Declarator>();
        while (true)
        {
            try
            {
                if (AtFileEnd)
                {
                    Note(VbaErrorCode.TypeWithoutEnd, start, headEnd);
                    break;
                }
                if (AtEnd)
                    at++;
                else if (IsWord(VbaWord.End) && Next.Word == VbaWord.Type)
                {
                    at += 2;
                    break;
                }
                else if (Current.Kind == VbaTokenKind.Keyword && Next.Kind is VbaTokenKind.Keyword or VbaTokenKind.Name && Current.Word is VbaWord.Sub or VbaWord.Function or VbaWord.Public or VbaWord.Private or VbaWord.End)
                {
                    Note(VbaErrorCode.TypeWithoutEnd, start, headEnd);
                    break;
                }
                else
                {
                    // A word of the language can be a field's name.
                    var token = Current;
                    if (token.Kind == VbaTokenKind.Keyword)
                        tokens[at] = new VbaToken(VbaTokenKind.Name, token.Start, token.Length, token.Word, token.Suffix, token.Value, token.Spaced);
                    var field = ReadVariable();
                    if (field.Type == null)
                        throw new Refused(VbaErrorCode.InvalidInsideType, field.Start, field.End, null);
                    NeedEnd();
                    fields.Add(field);
                }
            }
            catch (Refused refused)
            {
                Note(refused);
                SkipLine();
            }
        }
        if (fields.Count == 0)
            Note(VbaErrorCode.EmptyType, start, headEnd);
        Declared(new TypeDeclaration(start, LastEnd, access, name, fields));
    }

    void ReadEnumBlock(int start, Access access)
    {
        var (name, _, _, _) = TakeName();
        var headEnd = LastEnd;
        NeedEnd();
        var members = new List<Declarator>();
        while (true)
        {
            try
            {
                if (AtFileEnd)
                {
                    Note(VbaErrorCode.EnumWithoutEnd, start, headEnd);
                    break;
                }
                if (AtEnd)
                    at++;
                else if (IsWord(VbaWord.End) && Next.Word == VbaWord.Enum)
                {
                    at += 2;
                    break;
                }
                else if (Current.Kind == VbaTokenKind.Keyword)
                {
                    if (Current.Word is not (VbaWord.Sub or VbaWord.Function or VbaWord.Public or VbaWord.Private or VbaWord.End))
                        throw Unexpected(VbaErrorCode.InvalidInsideEnum);
                    Note(VbaErrorCode.EnumWithoutEnd, start, headEnd);
                    break;
                }
                else
                {
                    var (member, suffix, memberStart, memberEnd) = TakeName();
                    if (suffix != '\0')
                        throw new Refused(VbaErrorCode.InvalidInsideEnum, memberStart, memberEnd, null);
                    var value = Try('=') ? ReadExpression() : null;
                    NeedEnd();
                    members.Add(new Declarator(memberStart, LastEnd, member, '\0') { NameEnd = memberEnd, Value = value });
                }
            }
            catch (Refused refused)
            {
                Note(refused);
                SkipLine();
            }
        }
        if (members.Count == 0)
            Note(VbaErrorCode.EmptyEnum, start, headEnd);
        Declared(new EnumDeclaration(start, LastEnd, access, name, members));
    }

    DeclareDeclaration ReadDeclare(int start, Access access)
    {
        var safe = Try(VbaWord.PtrSafe);
        var isFunction = IsWord(VbaWord.Function);
        if (!isFunction && !IsWord(VbaWord.Sub))
            throw Unexpected(VbaErrorCode.Expected, "Function, Sub");
        at++;
        var (name, suffix, _, _) = TakeName();
        var cdecl = Try(VbaWord.CDecl);
        Need(VbaWord.Lib);
        var library = TakeText();
        var alias = Try(VbaWord.Alias) ? TakeText() : null;
        var parameters = ReadParameters();
        var type = isFunction && Try(VbaWord.As) ? ReadType() : null;
        if (type != null && Try('('))
        {
            Need(')');
            type.IsArray = true;
        }
        return new DeclareDeclaration(start, LastEnd, access, name, isFunction) { Suffix = suffix, IsPtrSafe = safe, IsCDecl = cdecl, Library = library, Alias = alias, Parameters = parameters, Type = type };
    }

    string TakeText()
    {
        if (Current.Kind != VbaTokenKind.Text)
            throw Unexpected(VbaErrorCode.Expected, "a text");
        return (string)Take().Value!;
    }

    List<Parameter> ReadParameters()
    {
        var parameters = new List<Parameter>();
        if (!Try('('))
            return parameters;
        if (Try(')'))
            return parameters;
        do
        {
            var start = Current.Start;
            var optional = Try(VbaWord.Optional);
            var (byValue, byReference) = (false, false);
            var paramArray = false;
            if (Try(VbaWord.ByVal))
                byValue = true;
            else if (Try(VbaWord.ByRef))
                byReference = true;
            if (Try(VbaWord.ParamArray))
                paramArray = true;
            var (name, suffix, nameStart, nameEnd) = TakeName();
            var isArray = false;
            if (Try('('))
            {
                Need(')');
                isArray = true;
            }
            var type = Try(VbaWord.As) ? ReadType() : null;
            if (type != null && suffix != '\0')
                throw new Refused(VbaErrorCode.InvalidTypeCharacter, nameStart, nameEnd, null);
            Expression? value = null;
            if (Current.Is('='))
            {
                if (!optional)
                    throw Unexpected(VbaErrorCode.Expected, "a comma or )");
                at++;
                value = ReadExpression();
            }
            parameters.Add(new Parameter(start, LastEnd, name, suffix)
            {
                IsOptional = optional, ByValue = byValue, SaysByRef = byReference, IsParamArray = paramArray, IsArray = isArray, Type = type, Default = value,
            });
        }
        while (Try(','));
        Need(')');
        return parameters;
    }

    void ReadProcedure(int start, Access access, bool isStatic)
    {
        var word = Take().Word;
        var kind = word == VbaWord.Sub ? ProcedureKind.Sub : word == VbaWord.Function ? ProcedureKind.Function : Take().Word switch
        {
            VbaWord.Get => ProcedureKind.PropertyGet, VbaWord.Let => ProcedureKind.PropertyLet, _ => ProcedureKind.PropertySet,
        };
        var closing = word;
        ProcedureDeclaration procedure;
        try
        {
            var (name, suffix, nameStart, _) = TakeName();
            var parameters = ReadParameters();
            // "Sub A() Static" says the same as "Static Sub A()".
            TypeReference? type = null;
            if (kind is ProcedureKind.Function or ProcedureKind.PropertyGet && Try(VbaWord.As))
            {
                type = ReadType();
                if (suffix != '\0')
                    throw new Refused(VbaErrorCode.InvalidTypeCharacter, nameStart, nameStart + name.Length + 1, null);
                if (Try('('))
                {
                    Need(')');
                    type.IsArray = true;
                }
            }
            isStatic |= Try(VbaWord.Static);
            procedure = new ProcedureDeclaration(start, LastEnd, access, kind, name) { Suffix = suffix, IsStatic = isStatic, Parameters = parameters, Type = type, HeadEnd = LastEnd, NameStart = nameStart };
            NeedEnd();
        }
        catch (Refused refused)
        {
            // The body is read all the same: its errors count too, and its end belongs to it.
            Note(refused);
            SkipLine();
            procedure = new ProcedureDeclaration(start, LastEnd, access, kind, "") { HeadEnd = LastEnd };
        }
        procedure.Body = ReadProcedureBody(procedure);
        procedure.FootStart = Current.Start;
        if (IsWord(VbaWord.End) && Next.Word is VbaWord.Sub or VbaWord.Function or VbaWord.Property)
        {
            if (Next.Word != closing)
                Note(closing switch { VbaWord.Sub => VbaErrorCode.ExpectedEndSub, VbaWord.Function => VbaErrorCode.ExpectedEndFunction, _ => VbaErrorCode.ExpectedEndProperty }, Current.Start, Next.End);
            at += 2;
        }
        else
            Note(closing switch { VbaWord.Sub => VbaErrorCode.ExpectedEndSub, VbaWord.Function => VbaErrorCode.ExpectedEndFunction, _ => VbaErrorCode.ExpectedEndProperty }, procedure.Start, procedure.HeadEnd);
        procedure.End = LastEnd;
        module.Procedures.Add(procedure);
        if (!AtEnd)
            throw Unexpected(VbaErrorCode.ExpectedEndOfStatement);
    }
}
