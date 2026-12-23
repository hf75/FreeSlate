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
        Errors.AddRange(syntax.Errors.Where(e => !syntax.Procedures.Exists(p => IsIn(p, e))));
    }

    /// <summary>Whether an error stands in the body of a procedure: it is that one's, and the module's other procedures run all the same.</summary>
    static bool IsIn(ProcedureDeclaration procedure, VbaCompileError error) => error.Start >= procedure.HeadEnd && error.Start <= procedure.End;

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

    /// <summary>What is wrong with its declarations; while a procedure is compiled, what is wrong with that one.</summary>
    public List<VbaCompileError> Errors { get; private set; } = [];

    /// <summary>Everything that is wrong, the procedures compiled so far included, in the order of the text.</summary>
    public IReadOnlyList<VbaCompileError> AllErrors => [.. Errors.Concat(Procedures.SelectMany(p => p.Errors)).OrderBy(e => e.Start)];

    /// <summary>Does something whose errors are a procedure's own.</summary>
    public void For(Procedure procedure, Action<Procedure> compile)
    {
        var own = Errors;
        Errors = procedure.Errors;
        try
        {
            compile(procedure);
        }
        finally
        {
            Errors = own;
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

    /// <summary>Whether the interfaces it implements were looked at.</summary>
    public bool IsChecked { get; set; }

    public void Note(VbaErrorCode code, int start, int end, string? detail = null) => Errors.Add(VbaParser.Error(Syntax, Name, code, start, end, detail));

    public void Note(VbaErrorCode code, Node node, string? detail = null) => Note(code, node.Start, node.End, detail);

    // ---- Declaring

    /// <summary>Gives every name of the module its symbol; types are looked up afterwards, when all modules have theirs.</summary>
    public void Declare()
    {
        var seen = new HashSet<VbaWord>();
        foreach (var declaration in Syntax.Declarations)
        {
            switch (declaration)
            {
                case OptionDeclaration option:
                    if (!seen.Add(option.Option))
                        Note(VbaErrorCode.DuplicateOption, option);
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
                    Declare(new TypeSymbol(type.Name, Visible(type.Access, Access.Public), type, new RecordType(type.Name, Name)));
                    break;
                case EventDeclaration raised:
                    if (IsStandard)
                        Note(VbaErrorCode.OnlyInObjectModule, raised);
                    if (raised.Name.Contains('_'))
                        Note(VbaErrorCode.InvalidEventName, raised);
                    Declare(new EventSymbol(raised.Name, raised));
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
        foreach (var (from, to) in def.Letters)
        {
            for (var letter = (char)Math.Min(from, to); letter <= Math.Max(from, to); letter++)
            {
                if (letters[letter - 'A'] != null)
                    Note(VbaErrorCode.DuplicateDefType, def);
                letters[letter - 'A'] = type;
            }
        }
    }

    /// <summary>The type of a name that says none: a Variant, or what Def… names for its first letter.</summary>
    public DataType Untyped(string name) => name.Length > 0 && char.IsAsciiLetter(name[0]) && letters[char.ToUpperInvariant(name[0]) - 'A'] is { } type ? type : DataType.Variant;

    void DeclareVariable(Declarator variable, Access access)
    {
        if (variable.WithEvents && IsStandard)
            Note(VbaErrorCode.OnlyInObjectModule, variable);
        if (!IsStandard && access is Access.Public or Access.Global && (variable.Bounds != null || variable.Type?.Length != null))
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
        Declare(symbol);
        ConstantSymbol? before = null;
        foreach (var member in syntax.Members)
        {
            var constant = new ConstantSymbol(member.Name, access, member) { Enum = symbol, Before = before, Type = DataType.Long };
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
        procedure.Errors.AddRange(Syntax.Errors.Where(e => IsIn(syntax, e)));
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
        foreach (var symbol in Names.Values.ToList())
        {
            switch (symbol)
            {
                case TypeSymbol type:
                    Bind(type);
                    break;
                case ConstantSymbol constant:
                    Program.Evaluate(constant);
                    break;
                case EventSymbol raised:
                    raised.Parameters = BindParameters(raised.Syntax.Parameters, isEvent: true);
                    break;
                case DeclareSymbol declare:
                    declare.Parameters = BindParameters(declare.Syntax.Parameters, isDeclare: true);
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
            if (variable.WithEvents && variable.Type.Class == null)
                Note(VbaErrorCode.WithEventsType, syntax);
        }
        foreach (var declaration in Syntax.Declarations)
        {
            if (declaration is ImplementsDeclaration implements && !IsStandard)
            {
                if (Program.FindType(implements.Type, this) is { Class: { } type })
                    Implemented.Add((implements.Type, type));
                else
                    Note(VbaErrorCode.InvalidImplements, implements.Type);
            }
        }
        foreach (var procedure in Procedures)
        {
            var syntax = procedure.Syntax!;
            procedure.Parameters = BindParameters(syntax.Parameters, values: syntax.Kind is ProcedureKind.PropertyLet or ProcedureKind.PropertySet ? 1 : 0);
            procedure.Result = procedure.IsFunction ? TypeOf(syntax.Name, syntax.Suffix, syntax.Type, null, syntax) : DataType.Empty;
            var isSetter = procedure.Kind is ProcedureKind.PropertyLet or ProcedureKind.PropertySet;
            if (isSetter && procedure.Parameters.Length == 0)
                Note(VbaErrorCode.ArgumentRequiredForProperty, syntax.Start, syntax.HeadEnd);
            procedure.Required = procedure.Parameters.TakeWhile(p => !p.IsOptional && !p.IsParamArray).Count();
        }
        Initial = [.. Variables.Select(v => v.Type.Initial)];
        Values = [.. Initial];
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
    public DataType TypeOf(string name, char suffix, TypeReference? type, List<Bounds>? bounds, Node place, Func<string, ConstantSymbol?>? local = null)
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

    (int Lower, int Count)[] FixedBounds(List<Bounds> bounds, DataType element, Node place, Func<string, ConstantSymbol?>? local)
    {
        var made = new (int, int)[bounds.Count];
        if (bounds.Count > 60)
            Note(VbaErrorCode.TooManyDimensions, place);
        long all = 1;
        for (var i = 0; i < made.Length; i++)
        {
            var lower = bounds[i].Lower is { } first ? Program.WholeConstant(first, this, local) : LowerBound;
            var upper = Program.WholeConstant(bounds[i].Upper, this, local) ?? lower;
            if (upper < lower)
                Note(VbaErrorCode.RangeInvalid, bounds[i].Upper);
            made[i] = (lower ?? 0, Math.Max(1, (upper ?? 0) - (lower ?? 0) + 1));
            all = Math.Min(long.MaxValue / 0x40000000, all) * made[i].Item2;
        }
        if (all * element.ElementSize > int.MaxValue)
        {
            Note(VbaErrorCode.VariableTooLarge, place);
            return [(0, 1)];
        }
        return made;
    }

    /// <param name="values">How many parameters at the end take the value a property is given: they may stand behind optional ones.</param>
    public VbaParameter[] BindParameters(List<Parameter> parameters, bool isEvent = false, bool isDeclare = false, int values = 0)
    {
        var bound = new VbaParameter[parameters.Count];
        var optional = false;
        for (var i = 0; i < bound.Length; i++)
        {
            var syntax = parameters[i];
            var isAny = syntax.Type?.Word == VbaWord.Any;
            if (isAny && !isDeclare)
                Note(VbaErrorCode.UnknownType, syntax.Type!, "Any");
            var type = isAny ? DataType.Variant : TypeOf(syntax.Name, syntax.Suffix, syntax.Type, null, syntax);
            if (syntax.IsParamArray)
            {
                if (i != bound.Length - 1 || !type.IsVariant || !syntax.IsArray || syntax.IsOptional || isEvent)
                    Note(VbaErrorCode.ParamArrayInvalid, syntax);
                else if (optional)
                    Note(VbaErrorCode.ParamArrayWithOptional, syntax);
                type = DataType.ArrayOf(DataType.Variant);
            }
            else if (syntax.IsArray)
            {
                type = DataType.ArrayOf(type);
                if (syntax.ByValue)
                    Note(VbaErrorCode.ArrayByValue, syntax);
            }
            else if (type.IsRecord && syntax.ByValue)
                Note(VbaErrorCode.TypeByValue, syntax);
            if (syntax.IsOptional)
            {
                optional = true;
                if (isEvent || type.IsArray || type.IsRecord)
                    Note(VbaErrorCode.InvalidOptionalType, syntax);
            }
            else if (optional && !syntax.IsParamArray && !isDeclare && i < bound.Length - values)
                Note(VbaErrorCode.OptionalWithoutParameter, syntax);
            for (var j = 0; j < i; j++)
            {
                if (bound[j].Name.Equals(syntax.Name, StringComparison.OrdinalIgnoreCase))
                    Note(VbaErrorCode.DuplicateDeclaration, syntax, syntax.Name);
            }
            var parameter = new VbaParameter(syntax.Name, type) { IsOptional = syntax.IsOptional, IsByRef = !syntax.ByValue && !syntax.IsParamArray, IsParamArray = syntax.IsParamArray, typeName = isAny ? "Any" : syntax.Type?.Name };
            if (syntax.Default is { } value && Program.Constant(value, this) is { } constant)
            {
                try
                {
                    parameter.Default = type.IsVariant ? constant.Value : type.IsObject ? constant.Value.IsNothing ? constant.Value : throw VbaErrors.Mismatch() : VbaRegion.English.Convert(constant.Value, type.Kind);
                }
                catch (VbaException)
                {
                    Note(VbaErrorCode.WrongKindOfDefault, value);
                }
            }
            bound[i] = parameter;
        }
        return bound;
    }

    public override string ToString() => Name;
}
