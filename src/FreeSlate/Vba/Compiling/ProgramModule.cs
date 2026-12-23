using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>
/// A module of a program that is to run: its names with what they stand for, and, for a module of which there is one, the values of its
/// variables. A class module is a type of objects too.
/// </summary>
sealed partial class ProgramModule : IObjectType
{
    public ProgramModule(Program program, VbaModule source, ModuleSyntax syntax)
    {
        (Program, Source, Syntax, Name, text) = (program, source, syntax, source.Name, source.Code);
        Errors.AddRange(syntax.Errors.Where(e => OwnerOf(e) == null));
    }

    /// <summary>
    /// The procedure an error belongs to, which is refused when it is called, while the module's others run: the one in whose body it stands, or behind which.
    /// (Measured: a function runs though "x = 5" stands behind another one; behind itself it stops it.)
    /// </summary>
    ProcedureDeclaration? OwnerOf(VbaCompileError error)
    {
        var procedures = Syntax.Procedures;
        var next = error.IsOfModule ? 0 : procedures.FindIndex(p => p.Start > error.FoundAt);
        var before = next < 0 ? procedures.Count - 1 : next - 1;
        if (before >= 0 && error.FoundAt >= procedures[before].HeadEnd)
            return procedures[before];
        // Where the next procedure begins it shows that this one has no end.
        return before > 0 && !error.IsOfModule && error.FoundAt <= procedures[before - 1].End ? procedures[before - 1] : null;
    }

    readonly string text;

    /// <summary>Whether the module still has the name and the text it was read with: it keeps one text until somebody gives it another.</summary>
    public bool IsCurrent => ReferenceEquals(text, Source.Code) && Name == Source.Name;

    public Program Program { get; }
    public VbaModule Source { get; }
    public ModuleSyntax Syntax { get; }
    public string Name { get; }

    DataType? IObjectType.DataType { get; set; }

    /// <summary>A class of which programs make objects: a class module or a form.</summary>
    public bool IsClass => Source.Kind is VbaModuleKind.Class or VbaModuleKind.Form;

    /// <summary>The code behind something of the host's there is one of: the workbook, a sheet.</summary>
    public bool IsDocument => Source.Kind == VbaModuleKind.Document;

    public bool IsStandard => Source.Kind == VbaModuleKind.Standard;

    /// <summary>For a document or a form: the type of the host's object, whose members are the module's too.</summary>
    public VbaType? BaseType { get; set; }

    /// <summary>For a document: the object.</summary>
    public VbaObject? Host { get; set; }

    /// <summary>For a form: how an object of the host's is made for each of the program's.</summary>
    public Func<VbaMachine, VbaObject>? CreateBase { get; set; }

    // ---- Options

    public bool IsExplicit { get; private set; }
    public int LowerBound { get; private set; }
    public bool ComparesText { get; private set; }
    public bool IsPrivate { get; private set; }

    /// <summary>The types of names that say none, by their first letter (DefInt A-Z).</summary>
    readonly DataType?[] letters = new DataType?[26];

    // ---- Names

    public Dictionary<string, Symbol> Names { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The user-defined types: a constant or a variable can have the name of one, an enumeration cannot.</summary>
    public Dictionary<string, TypeSymbol> Types { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The events the class raises: they do not get in the way of a procedure or a variable of the same name.</summary>
    public Dictionary<string, EventSymbol> Events { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The names that members of several enumerations have: alone they mean nothing, behind their enumeration's name they do.</summary>
    public HashSet<string> Doubled { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What a name is as a type: a user-defined one or an enumeration.</summary>
    public Symbol? FindType(string name) => Types.TryGetValue(name, out var type) ? type : Names.GetValueOrDefault(name) as EnumSymbol;

    /// <summary>What is wrong with its declarations; while a procedure is compiled, what is wrong with that one.</summary>
    public List<VbaCompileError> Errors { get; private set; } = [];

    /// <summary>
    /// The other modules its declarations name something of, with where they do first; while a procedure is compiled, those that one needs. What is wrong with their declarations is wrong here too.
    /// </summary>
    public Dictionary<ProgramModule, int> Uses { get; private set; } = [];

    /// <summary>Where the statement stands that is being compiled.</summary>
    public int At { get; set; }

    public void Use(ProgramModule? other)
    {
        if (other != null && other != this)
            Uses.TryAdd(other, At);
    }

    /// <summary>Everything that is wrong, the procedures compiled so far included, in the order of the text.</summary>
    public IReadOnlyList<VbaCompileError> AllErrors => [.. Errors.Concat(Procedures.SelectMany(p => p.Errors)).OrderBy(e => e.Start)];

    /// <summary>Does something whose errors are a procedure's own.</summary>
    public void For(Procedure procedure, Action<Procedure> compile)
    {
        var (own, uses) = (Errors, Uses);
        (Errors, Uses) = (procedure.Errors, procedure.Uses);
        try
        {
            compile(procedure);
        }
        finally
        {
            (Errors, Uses) = (own, uses);
        }
    }

    /// <summary>The variables of the module or of each of its objects, those that procedures keep (Static) among them.</summary>
    public List<VariableSymbol> Variables { get; } = [];

    /// <summary>The values of the variables, of a module there is one of. The array stays the same: code names it.</summary>
    public VbaValue[] Values { get; private set; } = [];

    /// <summary>What the variables hold at first.</summary>
    public VbaValue[] Initial { get; private set; } = [];

    public List<Procedure> Procedures { get; } = [];

    public List<(TypeReference Syntax, IObjectType Type)> Implemented { get; } = [];

    /// <summary>For each interface the class implements, by the interface's procedure the one of this class.</summary>
    public Dictionary<IObjectType, Dictionary<Procedure, Procedure>> Maps { get; } = [];

    public Procedure? Initialize { get; private set; }
    public Procedure? Terminate { get; private set; }

    /// <summary>The member meant where an object stands for a value, and the one For Each asks (Attribute VB_UserMemId = 0 and -4).</summary>
    public ProcedureGroup? DefaultMember { get; private set; }
    public VariableSymbol? DefaultVariable { get; private set; }
    public ProcedureGroup? Enumerator { get; private set; }

    /// <summary>For a class with a default instance: the object that carries its name, once it was needed.</summary>
    public VbaInstance? DefaultInstance { get; set; }

    /// <summary>Whether the types of what its procedures keep between their calls are known: each object has them from its beginning.</summary>
    public bool KnowsStatics { get; set; }

    /// <summary>Whether the interfaces it implements were looked at.</summary>
    public bool IsChecked { get; set; }

    public void Note(VbaErrorCode code, int start, int end, string? detail = null) => Errors.Add(VbaParser.Error(Syntax, Name, code, start, end, detail));

    public void Note(VbaErrorCode code, Node node, string? detail = null) => Note(code, node.Start, node.End, detail);

    // ---- Declaring

    /// <summary>Gives every name of the module its symbol; types are looked up afterwards, when all modules have theirs.</summary>
    public void Declare()
    {
        var seen = new HashSet<VbaWord>();
        var isFirst = true;
        foreach (var declaration in Syntax.Declarations)
        {
            if (declaration is DefDeclaration && !isFirst)
                Note(VbaErrorCode.DefTypeAfterDeclarations, declaration);
            isFirst &= declaration is OptionDeclaration or DefDeclaration or AttributeDeclaration;
            switch (declaration)
            {
                case OptionDeclaration option:
                    if (!seen.Add(option.Option))
                        Note(VbaErrorCode.DuplicateOption, option);
                    if (option.Option == VbaWord.Private && !IsStandard)
                        Note(VbaErrorCode.NotInObjectModule, option);
                    IsExplicit |= option.Option == VbaWord.Explicit;
                    IsPrivate |= option.Option == VbaWord.Private;
                    if (option.Option == VbaWord.Base)
                        LowerBound = option.Number;
                    if (option.Option == VbaWord.Compare)
                        ComparesText = option.Compare != VbaWord.Binary;
                    break;
                case DefDeclaration def:
                    DeclareLetters(def);
                    break;
                case VariableDeclaration variables:
                    foreach (var variable in variables.Variables)
                        DeclareVariable(variable, variables.Access);
                    break;
                case ConstantDeclaration constants:
                    foreach (var constant in constants.Constants)
                        Declare(new ConstantSymbol(constant.Name, Visible(constants.Access, Access.Private), constant));
                    if (!IsStandard && constants.Access is Access.Public or Access.Global)
                        Note(VbaErrorCode.InvalidPublicMember, constants);
                    break;
                case EnumDeclaration enumeration:
                    DeclareEnum(enumeration);
                    break;
                case TypeDeclaration type:
                    if (!IsStandard && type.Access != Access.Private)
                        Note(VbaErrorCode.InvalidPublicMember, type);
                    var record = new TypeSymbol(type.Name, Visible(type.Access, Access.Public), type, new RecordType(type.Name, Name)) { Module = this };
                    if (Names.GetValueOrDefault(type.Name) is EnumSymbol || !Types.TryAdd(type.Name, record))
                        Note(VbaErrorCode.AmbiguousName, type.NameStart, type.NameStart + type.Name.Length, type.Name);
                    break;
                case EventDeclaration raised:
                    if (IsStandard)
                        Note(VbaErrorCode.OnlyInObjectModule, raised);
                    if (raised.Name.Contains('_'))
                        Note(VbaErrorCode.InvalidEventName, raised.NameStart, raised.NameStart + raised.Name.Length, raised.Name);
                    if (!Events.TryAdd(raised.Name, new EventSymbol(raised.Name, raised) { Module = this }))
                        Note(VbaErrorCode.AmbiguousName, raised.NameStart, raised.NameStart + raised.Name.Length, raised.Name);
                    break;
                case DeclareDeclaration declare:
                    if (!IsStandard && declare.Access is not Access.Private)
                        Note(VbaErrorCode.InvalidPublicMember, declare);
                    Declare(new DeclareSymbol(declare.Name, Visible(declare.Access, Access.Public), declare));
                    break;
                case ImplementsDeclaration when !IsClass && !IsDocument:
                    Note(VbaErrorCode.OnlyInObjectModule, declaration);
                    break;
            }
        }
        foreach (var procedure in Syntax.Procedures)
            DeclareProcedure(procedure);
        foreach (var error in Errors.Where(e => !e.IsSyntax).ToArray())
        {
            if (OwnerOf(error) is { } owner && error.Start >= owner.End)
            {
                Errors.Remove(error);
                Procedures.Find(p => p.Syntax == owner)!.Errors.Add(error);
            }
        }
        // A public variable can stand for the object too.
        foreach (var variable in Variables)
        {
            if (variable.Syntax != null && (Syntax.Declarations.Exists(d => d is AttributeDeclaration { Name: "VB_VarUserMemId", Target: { } target, Values: [var number, ..] } && target.Equals(variable.Name, StringComparison.OrdinalIgnoreCase) && number.ToDouble() == 0)
                || Source.Members.Any(m => m.IsDefault && m.Name.Equals(variable.Name, StringComparison.OrdinalIgnoreCase))))
                DefaultVariable = variable;
        }
    }

    static Access Visible(Access access, Access otherwise) => access switch { Access.Default => otherwise, Access.Global => Access.Public, _ => access };

    void Declare(Symbol symbol)
    {
        symbol.Module = this;
        if (!Names.TryAdd(symbol.Name, symbol))
            Note(VbaErrorCode.AmbiguousName, symbol.Start, symbol.Start + symbol.Name.Length, symbol.Name);
    }

    void DeclareLetters(DefDeclaration def)
    {
        var type = DataType.Of(def.Word switch
        {
            VbaWord.DefBool => VbaKind.Boolean, VbaWord.DefByte => VbaKind.Byte, VbaWord.DefCur => VbaKind.Currency, VbaWord.DefDate => VbaKind.Date, VbaWord.DefDbl => VbaKind.Double, VbaWord.DefInt => VbaKind.Integer,
            VbaWord.DefLng => VbaKind.Long, VbaWord.DefLngLng or VbaWord.DefLngPtr => VbaKind.LongLong, VbaWord.DefObj => VbaKind.Object, VbaWord.DefSng => VbaKind.Single, VbaWord.DefStr => VbaKind.String, _ => VbaKind.Variant,
        });
        // One statement may name a letter twice ("DefInt A-C, B"), two may not.
        var before = (DataType?[])letters.Clone();
        var isDouble = false;
        foreach (var (from, to) in def.Letters)
        {
            for (var letter = (char)Math.Min(from, to); letter <= Math.Max(from, to); letter++)
            {
                isDouble |= before[letter - 'A'] != null;
                letters[letter - 'A'] = type;
            }
        }
        if (isDouble)
            Note(VbaErrorCode.DuplicateDefType, def);
    }

    /// <summary>The type of a name that says none: a Variant, or what Def… names for its first letter.</summary>
    public DataType Untyped(string name) => name.Length > 0 && char.IsAsciiLetter(name[0]) && letters[char.ToUpperInvariant(name[0]) - 'A'] is { } type ? type : DataType.Variant;

    void DeclareVariable(Declarator variable, Access access)
    {
        if (variable.WithEvents && IsStandard)
            Note(VbaErrorCode.OnlyInObjectModule, variable);
        if (!IsStandard && (access == Access.Global || access == Access.Public && (variable.Bounds != null || variable.Type?.Length != null)))
            Note(VbaErrorCode.InvalidPublicMember, variable);
        var symbol = new VariableSymbol(variable.Name, Visible(access, Access.Private), DataType.Variant, IsClass ? Storage.Field : Storage.Module, Variables.Count, variable.Start, variable.End) { Syntax = variable, WithEvents = variable.WithEvents };
        Declare(symbol);
        Variables.Add(symbol);
    }

    /// <summary>The variables procedures keep between their calls (Static), by their declarations: they live with the module's.</summary>
    public Dictionary<Declarator, VariableSymbol> Statics { get; } = [];

    void DeclareStatics(Procedure procedure, Block block, bool all)
    {
        foreach (var statement in block.Statements)
        {
            if (statement is LocalStatement local && (all || local.Declaration.IsStatic))
            {
                foreach (var variable in local.Declaration.Variables)
                {
                    var symbol = new VariableSymbol(variable.Name, Access.Private, DataType.Variant, IsClass ? Storage.Field : Storage.Module, Variables.Count, variable.Start, variable.End) { Module = this, StaticIn = procedure };
                    Variables.Add(symbol);
                    Statics.Add(variable, symbol);
                }
            }
            foreach (var inner in statement.Blocks)
                DeclareStatics(procedure, inner, all);
        }
    }

    /// <summary>The type of a static variable, known when its procedure is compiled.</summary>
    public void BindStatic(VariableSymbol variable, DataType type)
    {
        variable.Type = type;
        Initial[variable.Index] = type.Initial;
        Values[variable.Index] = type.Initial;
    }

    void DeclareEnum(EnumDeclaration syntax)
    {
        var access = Visible(syntax.Access, Access.Public);
        var symbol = new EnumSymbol(syntax.Name, access, syntax);
        if (Types.ContainsKey(syntax.Name))
            Note(VbaErrorCode.AmbiguousName, syntax.NameStart, syntax.NameStart + syntax.Name.Length, syntax.Name);
        Declare(symbol);
        ConstantSymbol? before = null;
        foreach (var member in syntax.Members)
        {
            var constant = new ConstantSymbol(member.Name, access, member) { Enum = symbol, Before = before, Type = DataType.Long };
            if (Names.GetValueOrDefault(member.Name) is ConstantSymbol { Enum: { } other } && other != symbol)
            {
                constant.Module = this;
                Doubled.Add(member.Name);
            }
            else
                Declare(constant);
            symbol.Members.Add(constant);
            before = constant;
        }
    }

    void DeclareProcedure(ProcedureDeclaration syntax)
    {
        if (syntax.Name.Length == 0)
            return;
        var access = Visible(syntax.Access, Access.Public);
        var procedure = new Procedure { Name = syntax.Name, Module = this, Kind = syntax.Kind, Syntax = syntax, Access = access };
        procedure.Errors.AddRange(Syntax.Errors.Where(e => OwnerOf(e) == syntax));
        Procedures.Add(procedure);
        DeclareStatics(procedure, syntax.Body, syntax.IsStatic);
        var isProperty = syntax.Kind is ProcedureKind.PropertyGet or ProcedureKind.PropertyLet or ProcedureKind.PropertySet;
        if (Names.TryGetValue(syntax.Name, out var there))
        {
            if (!isProperty || there is not ProcedureGroup { IsProperty: true } property || !Put(property, procedure))
                Note(VbaErrorCode.AmbiguousName, syntax.NameStart, syntax.NameStart + syntax.Name.Length, syntax.Name);
            else
                Attributes(property, syntax);
            return;
        }
        var group = new ProcedureGroup(syntax.Name, access, syntax.NameStart, syntax.NameStart + syntax.Name.Length);
        Put(group, procedure);
        Declare(group);
        Attributes(group, syntax);
        if (IsStandard || syntax.Parameters.Count > 0 || syntax.Kind != ProcedureKind.Sub)
            return;
        // A class's own events: called when an object is made and when the last reference to it goes. A form's are named like it.
        if (syntax.Name.Equals("Class_Initialize", StringComparison.OrdinalIgnoreCase) || Source.Kind == VbaModuleKind.Form && syntax.Name.Equals("UserForm_Initialize", StringComparison.OrdinalIgnoreCase))
            Initialize = procedure;
        else if (syntax.Name.Equals("Class_Terminate", StringComparison.OrdinalIgnoreCase) || Source.Kind == VbaModuleKind.Form && syntax.Name.Equals("UserForm_Terminate", StringComparison.OrdinalIgnoreCase))
            Terminate = procedure;
    }

    /// <summary>The default member and the enumerator: attributes say so, those in the text or those that came with the module's file.</summary>
    void Attributes(ProcedureGroup group, ProcedureDeclaration syntax)
    {
        double? number = Source.Members.FirstOrDefault(m => m.Name.Equals(syntax.Name, StringComparison.OrdinalIgnoreCase))?.DispatchId;
        foreach (var attribute in syntax.Attributes)
        {
            if (attribute.Name.Equals("VB_UserMemId", StringComparison.OrdinalIgnoreCase) && attribute.Values.Count > 0)
                number = attribute.Values[0].ToDouble();
        }
        if (number == 0)
            DefaultMember = group;
        else if (number == -4)
            Enumerator = group;
    }

    static bool Put(ProcedureGroup group, Procedure procedure)
    {
        switch (procedure.Kind)
        {
            case ProcedureKind.PropertyGet when group.Get == null:
                group.Get = procedure;
                return true;
            case ProcedureKind.PropertyLet when group.Let == null:
                group.Let = procedure;
                return true;
            case ProcedureKind.PropertySet when group.Set == null:
                group.Set = procedure;
                return true;
            case ProcedureKind.Sub or ProcedureKind.Function:
                group.Call = procedure;
                return true;
            default:
                return false;
        }
    }

    // ---- Binding

    /// <summary>Looks up the types that declarations name and works out constants, when all modules have declared their names.</summary>
    public void Bind()
    {
        foreach (var type in Types.Values)
            Bind(type);
        foreach (var symbol in Names.Values.ToList())
        {
            switch (symbol)
            {
                case ConstantSymbol constant:
                    Program.Evaluate(constant);
                    break;
                case DeclareSymbol declare:
                    declare.Parameters = BindParameters(declare.Syntax.Parameters);
                    declare.Result = declare.Syntax.IsFunction ? TypeOf(declare.Name, declare.Syntax.Suffix, declare.Syntax.Type, null, declare.Syntax) : DataType.Empty;
                    declare.Declaration = new VbaDeclaration(declare.Syntax.Alias ?? declare.Name, declare.Syntax.Library, declare.Parameters, declare.Syntax.IsFunction, declare.Syntax.IsFunction ? declare.Result.Name : "");
                    break;
            }
        }
        foreach (var variable in Variables)
        {
            if (variable.Syntax is not { } syntax)
                continue;
            variable.Type = TypeOf(syntax.Name, syntax.Suffix, syntax.Type, syntax.Bounds, syntax);
            if (variable.WithEvents && IsClass | IsDocument)
            {
                if (variable.Type.IsNew)
                    Note(VbaErrorCode.NewInvalid, syntax.Type!);
                else if (variable.Type.Class == this)
                    Note(VbaErrorCode.WithEventsType, syntax);
                else if (variable.Type.Class is VbaType { RaisedEvents.Count: 0 } or ProgramModule { Events.Count: 0 })
                    Note(VbaErrorCode.NoEvents, syntax, variable.Type.Name);
            }
            if (!IsStandard && variable.Access == Access.Public && variable.Type.IsRecord)
                Note(VbaErrorCode.InvalidPublicMember, syntax);
            else if (!IsStandard && variable.Access == Access.Public)
                CheckPublic(syntax.Type);
        }
        foreach (var raised in Events.Values)
            raised.Parameters = BindParameters(raised.Syntax.Parameters);
        foreach (var declaration in Syntax.Declarations)
        {
            if (declaration is ImplementsDeclaration implements && !IsStandard)
            {
                var type = Program.FindType(implements.Type, this);
                // An unknown name is noted already.
                if (type.IsVariant)
                    continue;
                if (type.Class is not ProgramModule contract || contract == this)
                    Note(VbaErrorCode.InvalidImplements, implements.Type);
                else if (Implemented.Exists(i => i.Type == contract))
                    Note(VbaErrorCode.AmbiguousName, implements.Type, contract.Name);
                else
                    Implemented.Add((implements.Type, contract));
            }
        }
        foreach (var procedure in Procedures)
        {
            var syntax = procedure.Syntax!;
            procedure.Parameters = BindParameters(syntax.Parameters);
            procedure.Result = procedure.IsFunction ? TypeOf(syntax.Name, syntax.Suffix, syntax.Type, null, syntax) : DataType.Empty;
            procedure.Required = procedure.Parameters.TakeWhile(p => !p.IsOptional && !p.IsParamArray).Count();
            if (IsStandard || procedure.Access != Access.Public)
                continue;
            foreach (var parameter in syntax.Parameters)
                CheckPublic(parameter.Type);
            CheckPublic(syntax.Type);
        }
        foreach (var symbol in Names.Values)
        {
            if (symbol is ProcedureGroup { IsProperty: true } property)
                CheckProperty(property);
        }
        Initial = [.. Variables.Select(v => v.Type.Initial)];
        Values = [.. Initial];
    }

    /// <summary>What a class shows can have no type that only the class knows. (What its friends see may.)</summary>
    void CheckPublic(TypeReference? type)
    {
        if (type is { Word: VbaWord.None, Library: null } && FindType(type.Name) is { Access: Access.Private })
            Note(VbaErrorCode.PrivateTypeInPublic, type, type.Name);
    }

    /// <summary>
    /// The procedures of a property fit together: Let and Set have the parameters of Get, their names included, and one more for the value, which for Let has the type Get gives and for Set is an
    /// object or a Variant.
    /// </summary>
    void CheckProperty(ProcedureGroup property)
    {
        Check(property.Let, property.Get);
        Check(property.Set, property.Get ?? property.Let);

        void Check(Procedure? setter, Procedure? first)
        {
            if (setter == null || setter.Parameters.Length == 0)
                return;
            var value = setter.Parameters[^1].Type;
            var isSame = setter.Kind == ProcedureKind.PropertyLet || value.IsVariant || value.IsObject;
            if (first != null)
            {
                var asked = first.Kind == ProcedureKind.PropertyGet ? first.Parameters : first.Parameters.AsSpan(0, Math.Max(0, first.Parameters.Length - 1)).ToArray();
                isSame &= VbaParameter.AreSame(setter.Parameters.AsSpan(0, setter.Parameters.Length - 1).ToArray(), asked, withNames: true);
                if (setter.Kind == ProcedureKind.PropertyLet && first.Kind == ProcedureKind.PropertyGet)
                    isSame &= VbaParameter.IsSame(value, first.Result);
            }
            if (!isSame)
                Note(VbaErrorCode.PropertiesDiffer, setter.Syntax!.Start, setter.Syntax.HeadEnd, property.Name);
        }
    }

    /// <summary>The fields of a user-defined type; those of a type inside it first, for a variable of it has room for all.</summary>
    public void Bind(TypeSymbol symbol)
    {
        if (symbol.IsBound)
            return;
        if (symbol.IsBinding)
        {
            Note(VbaErrorCode.CircularType, symbol.Start, symbol.Start + 4, symbol.Name);
            return;
        }
        symbol.IsBinding = true;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in symbol.Syntax.Fields)
        {
            if (!names.Add(field.Name))
                Note(VbaErrorCode.AmbiguousName, field, field.Name);
            // A type inside another stands before it.
            if (field.Type is { Library: null } named && Types.TryGetValue(named.Name, out var inner) && inner.Start > symbol.Start)
            {
                Note(VbaErrorCode.TypeNotForward, named, named.Name);
                symbol.Type.Add(field.Name, DataType.Variant);
                continue;
            }
            symbol.Type.Add(field.Name, TypeOf(field.Name, field.Suffix, field.Type, field.Bounds, field));
        }
        symbol.IsBound = true;
    }

    /// <summary>The values a new run begins with.</summary>
    public void Reset()
    {
        for (var i = 0; i < Values.Length; i++)
            Values[i] = Variables[i].Type.Initial;
        DefaultInstance = null;
    }

    /// <summary>The type a declaration gives a variable: by the word behind As, the sign behind the name, or the name's first letter.</summary>
    /// <param name="name">The variable's name.</param>
    /// <param name="suffix">The sign behind the name, or code 0.</param>
    /// <param name="type">What stands behind As.</param>
    /// <param name="bounds">What stands in parentheses behind the name.</param>
    /// <param name="place">The declaration, for what is wrong with it.</param>
    /// <param name="local">Finds the constants of the procedure it stands in.</param>
    public DataType TypeOf(string name, char suffix, TypeReference? type, List<Bounds>? bounds, Node place, Func<string, Symbol?>? local = null)
    {
        var element = type != null ? Program.FindType(type, this, local) : suffix != '\0' ? BySuffix(suffix) : Untyped(name);
        if (type?.IsNew == true)
        {
            if (element.Class == null || type.Word != VbaWord.None)
                Note(VbaErrorCode.NewInvalid, type);
            else
                Program.CheckCreatable(element.Class, type, this);
            element = element.AsNew();
        }
        if (bounds == null)
            return type?.IsArray == true ? DataType.ArrayOf(element) : element;
        return DataType.ArrayOf(element, bounds.Count == 0 ? null : FixedBounds(bounds, element, place, local));
    }

    public static DataType BySuffix(char suffix) => DataType.Of(suffix switch
    {
        '%' => VbaKind.Integer, '&' => VbaKind.Long, '^' => VbaKind.LongLong, '!' => VbaKind.Single, '#' => VbaKind.Double, '@' => VbaKind.Currency, _ => VbaKind.String,
    });

    (int Lower, int Count)[] FixedBounds(List<Bounds> bounds, DataType element, Node place, Func<string, Symbol?>? local)
    {
        var made = new (int, int)[bounds.Count];
        if (bounds.Count > 60)
            Note(VbaErrorCode.TooManyDimensions, place);
        for (var i = 0; i < made.Length; i++)
        {
            var lower = bounds[i].Lower is { } first ? Program.WholeConstant(first, this, local, ConstantUse.Number) : LowerBound;
            var upper = Program.WholeConstant(bounds[i].Upper, this, local, ConstantUse.Number) ?? lower;
            if (upper < lower)
                Note(VbaErrorCode.RangeInvalid, bounds[i].Upper);
            made[i] = (lower ?? 0, (int)Math.Clamp((long)(upper ?? 0) - (lower ?? 0) + 1, 1, int.MaxValue));
        }
        return made;
    }

    /// <summary>The parameters with their types; how they stand together the parser has seen to.</summary>
    public VbaParameter[] BindParameters(List<Parameter> parameters)
    {
        var bound = new VbaParameter[parameters.Count];
        for (var i = 0; i < bound.Length; i++)
        {
            var syntax = parameters[i];
            var isAny = syntax.Type?.Word == VbaWord.Any;
            var type = isAny ? DataType.Variant : TypeOf(syntax.Name, syntax.Suffix, syntax.Type, null, syntax);
            if (syntax.IsParamArray)
                type = DataType.ArrayOf(DataType.Variant);
            else if (syntax.IsArray)
                type = DataType.ArrayOf(type);
            else if (type.IsRecord && syntax.ByValue)
                Note(VbaErrorCode.TypeByValue, syntax);
            else if (type.IsRecord && syntax.IsOptional)
                Note(VbaErrorCode.InvalidOptionalType, syntax);
            var parameter = new VbaParameter(syntax.Name, type) { IsOptional = syntax.IsOptional, IsByRef = !syntax.ByValue && !syntax.IsParamArray, IsParamArray = syntax.IsParamArray, typeName = isAny ? "Any" : syntax.Type?.Name };
            if (syntax.Default is { } value && Program.Constant(value, this, null, ConstantUse.Number) is { } constant)
            {
                try
                {
                    // An object that is left out is Nothing, whatever stands there: Office takes "Optional a As Object = 5".
                    parameter.Default = type.IsVariant ? constant.Value : type.IsObject ? VbaValue.Nothing : VbaRegion.English.Convert(constant.Value, type.Kind);
                }
                catch (VbaException e)
                {
                    Note(e.Number == VbaErrors.Overflow ? VbaErrorCode.Overflow : VbaErrorCode.TypeMismatch, value);
                }
            }
            bound[i] = parameter;
        }
        return bound;
    }

    public override string ToString() => Name;
}
