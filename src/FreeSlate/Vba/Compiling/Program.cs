using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>
/// A project made ready to run: its modules with all their names, and the libraries. Modules are read and their declarations
/// looked up at once; the code of a module is made when it is first needed, all of its procedures together.
/// </summary>
sealed partial class Program
{
    readonly Dictionary<string, ProgramModule> byName = new(StringComparer.OrdinalIgnoreCase);

    public Program(VbaProject project, IReadOnlyList<VbaLibrary> libraries, Func<VbaModule, ModuleSyntax>? read = null)
    {
        (Project, Libraries, constants) = (project, libraries, project.Constants);
        foreach (var source in project.Modules)
        {
            var module = new ProgramModule(this, source, read?.Invoke(source) ?? VbaParser.Read(source.Name, source.Code, project.Constants, source.Kind == VbaModuleKind.Standard));
            Modules.Add(module);
            byName.TryAdd(source.Name, module);
        }
    }

    public VbaProject Project { get; }

    public IReadOnlyList<VbaLibrary> Libraries { get; private set; }

    public List<ProgramModule> Modules { get; } = [];

    /// <summary>
    /// Whether references to objects are counted: only where a class wants to know that the last one is gone, or listens to events,
    /// which ends with its object.
    /// </summary>
    public bool Counts { get; private set; }

    readonly string constants;

    /// <summary>Whether the project still has the modules, with the texts, the program was made of. That the module of a sheet went with the sheet does not matter to the others.</summary>
    public bool IsCurrent
    {
        get
        {
            var (sources, at) = (Project.Modules, 0);
            foreach (var module in Modules)
            {
                if (at < sources.Count && module.Source == sources[at])
                {
                    if (!module.IsCurrent)
                        return false;
                    at++;
                }
                else if (!module.IsDocument)
                    return false;
            }
            return at == sources.Count && constants == Project.Constants;
        }
    }

    public ProgramModule? Find(string name) => byName.GetValueOrDefault(name);

    /// <summary>A module without text: what a line of the immediate window stands in while no program does.</summary>
    public ProgramModule Immediate => immediate ??= new ProgramModule(this, new VbaProject().Add(VbaModuleKind.Standard, "Immediate", ""), VbaParser.Read("Immediate", "", ""));
    ProgramModule? immediate;

    /// <summary>Gives all names their symbols and all declarations their types.</summary>
    public void Bind()
    {
        foreach (var module in Modules)
            module.Declare();
        Counts = Modules.Exists(m => m.Terminate != null || m.IsClass && m.Variables.Exists(v => v.WithEvents));
        foreach (var module in Modules)
            module.Bind();
        foreach (var module in Modules)
            BindEvents(module);
    }

    /// <summary>Takes in a document's module the project got since: what is compiled already does not know it by name, as in Office.</summary>
    public ProgramModule Join(VbaModule source, VbaObject document)
    {
        var module = new ProgramModule(this, source, VbaParser.Read(source.Name, source.Code, Project.Constants)) { BaseType = document.Type, Host = document };
        Modules.Add(module);
        byName.TryAdd(source.Name, module);
        module.Declare();
        module.Bind();
        BindEvents(module);
        return module;
    }

    // ---- Types

    /// <summary>The type a declaration names; an unknown one is noted and taken for a Variant.</summary>
    public DataType FindType(TypeReference reference, ProgramModule module, Func<string, Symbol?>? local = null)
    {
        switch (reference.Word)
        {
            case VbaWord.None:
                break;
            case VbaWord.String when reference.Length is { } length:
                var count = WholeConstant(length, module, local);
                if (count is null or < 1 or > 65526)
                {
                    if (count != null)
                        module.Note(VbaErrorCode.FixedLength, length);
                    return DataType.Text;
                }
                return DataType.FixedText(count.Value);
            case VbaWord.Decimal:
                module.Note(VbaErrorCode.UnknownType, reference, reference.Name);
                return DataType.Variant;
            default:
                return DataType.Of(reference.Word switch
                {
                    VbaWord.Boolean => VbaKind.Boolean, VbaWord.Byte => VbaKind.Byte, VbaWord.Currency => VbaKind.Currency, VbaWord.Date => VbaKind.Date, VbaWord.Double => VbaKind.Double, VbaWord.Integer => VbaKind.Integer,
                    VbaWord.Long => VbaKind.Long, VbaWord.LongLong or VbaWord.LongPtr => VbaKind.LongLong, VbaWord.Single => VbaKind.Single, VbaWord.String => VbaKind.String, VbaWord.Object => VbaKind.Object, _ => VbaKind.Variant,
                });
        }
        var found = reference.Library == null ? FindType(reference.Name, module) : FindQualified(reference, module);
        switch (found)
        {
            case DataType type:
                return type;
            case ProgramModule { IsStandard: true } or VbaType { IsModule: true }:
                module.Note(VbaErrorCode.ModuleNotType, reference, reference.Name);
                return DataType.Variant;
            case VbaLibrary or VbaProject:
                module.Note(VbaErrorCode.ProjectNotType, reference, reference.Name);
                return DataType.Variant;
            case Symbol[]:
                module.Note(VbaErrorCode.AmbiguousName, reference, reference.Name);
                return DataType.Variant;
            case ProgramModule other:
                module.Use(other);
                return DataType.Of(other);
            case TypeSymbol symbol:
                module.Use(symbol.Module);
                symbol.Module!.Bind(symbol);
                return DataType.Of(symbol.Type);
            case EnumSymbol symbol:
                module.Use(symbol.Module);
                return DataType.Long;
            default:
                module.Note(VbaErrorCode.UnknownType, reference, reference.Library == null ? reference.Name : reference.Library + "." + reference.Name);
                return DataType.Variant;
        }
    }

    object? FindType(string name, ProgramModule module)
    {
        if (module.FindType(name) is { } own)
            return own;
        if (Find(name) is { IsStandard: false } made)
            return made;
        Symbol? found = null;
        foreach (var other in Modules)
        {
            if (other == module || !(other.IsStandard | other.IsClass) || other.FindType(name) is not { Access: Access.Public } type)
                continue;
            if (found != null)
                return new[] { found, type };
            found = type;
        }
        if (found != null)
            return found;
        foreach (var library in Libraries)
        {
            if (library.FindType(name) is { } known)
                return known switch { VbaType { IsModule: true } => known, VbaType type => DataType.Of(type), DataType alias => alias, _ => DataType.Long };
        }
        if (Find(name) is { } standard)
            return standard;
        return FindLibrary(name) is { } named ? named : name.Equals(Project.Name, StringComparison.OrdinalIgnoreCase) ? Project : null;
    }

    object? FindQualified(TypeReference reference, ProgramModule module)
    {
        if (reference.Project is { } project)
        {
            // "Project.Module.Type".
            return project.Equals(Project.Name, StringComparison.OrdinalIgnoreCase) && Find(reference.Library!) is { } owner ? owner.FindType(reference.Name) : null;
        }
        // The enumerations of a class are named without it.
        if (Find(reference.Library!) is { } other)
            return other.FindType(reference.Name) is { } symbol && (other == module || other.IsStandard && symbol.Access == Access.Public) ? symbol : null;
        if (reference.Library!.Equals(Project.Name, StringComparison.OrdinalIgnoreCase))
            return Find(reference.Name) is { IsStandard: false } made ? made : FindType(reference.Name, module);
        var library = FindLibrary(reference.Library!);
        return library?.FindType(reference.Name) switch { VbaType { IsModule: true } standard => standard, VbaType type => DataType.Of(type), VbaEnumeration => DataType.Long, DataType alias => alias, _ => null };
    }

    public VbaLibrary? FindLibrary(string name)
    {
        foreach (var library in Libraries)
        {
            if (library.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                return library;
        }
        return null;
    }

    /// <summary>Whether New can make an object of a class.</summary>
    public void CheckCreatable(IObjectType type, Node place, ProgramModule module)
    {
        if (type is VbaType { IsCreatable: false } or ProgramModule { IsClass: false })
            module.Note(VbaErrorCode.NotCreatable, place, type.Name);
    }

    // ---- Constants

    /// <summary>What an expression of constants is worth; null, and an error noted, where it is none.</summary>
    /// <param name="expression">The expression.</param>
    /// <param name="module">The module it stands in.</param>
    /// <param name="local">Finds the names of the procedure it stands in.</param>
    /// <param name="use">What it is for: a few things are taken in some places only.</param>
    public (VbaValue Value, DataType Type)? Constant(Expression expression, ProgramModule module, Func<string, Symbol?>? local = null, ConstantUse use = ConstantUse.Value) => new ConstantReader(this, module, local, use).Read(expression);

    /// <summary>A whole number that has to be constant: a bound, a length.</summary>
    public int? WholeConstant(Expression expression, ProgramModule module, Func<string, Symbol?>? local = null, ConstantUse use = ConstantUse.Value, VbaErrorCode ofNull = VbaErrorCode.TypeMismatch)
    {
        if (Constant(expression, module, local, use) is not { } constant)
            return null;
        if (constant.Value.IsNull)
        {
            module.Note(ofNull, expression);
            return null;
        }
        try
        {
            return VbaRegion.English.ToLong(constant.Value);
        }
        catch (VbaException e)
        {
            module.Note(e.Number == VbaErrors.Overflow ? VbaErrorCode.Overflow : VbaErrorCode.TypeMismatch, expression);
            return null;
        }
    }

    /// <summary>Works out what a constant is, once.</summary>
    public void Evaluate(ConstantSymbol symbol, Func<string, Symbol?>? local = null)
    {
        if (symbol.IsKnown)
            return;
        var module = symbol.Module!;
        var syntax = symbol.Syntax;
        if (symbol.IsAsked)
        {
            // Within a module a constant behind another is not known to that one: this one goes through others.
            module.Note(VbaErrorCode.CircularConstant, (Node?)syntax.Value ?? syntax, symbol.Name);
            symbol.IsKnown = true;
            return;
        }
        symbol.IsAsked = true;
        if (symbol.Enum != null)
        {
            var number = 0;
            if (syntax.Value != null)
                number = WholeConstant(syntax.Value, module, local, ConstantUse.Member, VbaErrorCode.NullInvalid) ?? 0;
            else if (symbol.Before is { } before)
            {
                Evaluate(before);
                // Behind the largest number the smallest goes on.
                number = unchecked((int)before.Value.bits + 1);
            }
            (symbol.Value, symbol.IsKnown) = (number, true);
            return;
        }
        if (Constant(syntax.Value!, module, local) is { } constant)
        {
            var type = syntax.Type != null ? FindType(syntax.Type, module) : syntax.Suffix != '\0' ? ProgramModule.BySuffix(syntax.Suffix) : null;
            if (type != null ? type.IsObject || type.IsRecord : constant.Value.IsObject)
            {
                module.Note(VbaErrorCode.InvalidConstantType, (Node?)syntax.Type ?? syntax.Value!);
                symbol.IsKnown = true;
                return;
            }
            try
            {
                // Without a type of its own a constant has that of its value.
                symbol.Value = type == null || type.IsVariant ? constant.Value : VbaRegion.English.Convert(constant.Value, type.Kind);
                if (type?.FixedLength > 0)
                    symbol.Value = type.Fit(symbol.Value.Characters);
            }
            catch (VbaException e)
            {
                module.Note(e.Number == VbaErrors.Overflow ? VbaErrorCode.Overflow : VbaErrorCode.TypeMismatch, syntax.Value!);
            }
            symbol.Type = type ?? DataType.Of(symbol.Value.kind);
        }
        symbol.IsKnown = true;
    }

    // ---- Names

    /// <summary>
    /// What a name means that no procedure and not the module itself declares: another module, what other modules show, the
    /// libraries in their order. An array of two symbols says that it means several things.
    /// </summary>
    public object? FindGlobal(string name, ProgramModule from)
    {
        if (Find(name) is { } module)
            return module;
        if (name.Equals(Project.Name, StringComparison.OrdinalIgnoreCase))
            return Project;
        Symbol? found = null;
        foreach (var other in Modules)
        {
            if (other == from || !other.Names.TryGetValue(name, out var symbol) || symbol.Access == Access.Private)
                continue;
            // Of a class only its enumerations are seen without an object.
            if (!other.IsStandard && symbol is not (EnumSymbol or ConstantSymbol { Enum: not null }))
                continue;
            if (found != null || other.Doubled.Contains(name))
                return new[] { found ?? symbol, symbol };
            found = symbol;
        }
        return found ?? FindInLibraries(name);
    }

    public object? FindInLibraries(string name)
    {
        object? type = null;
        foreach (var library in Libraries)
        {
            if (FindIn(library, name) is not { } found)
                continue;
            // A type is no value: a later library may have one of the name.
            if (found is not (VbaEnumeration or VbaType { IsModule: false } or DataType))
                return found;
            type ??= found;
        }
        return type ?? FindLibrary(name);
    }

    /// <summary>What a library calls by a name: a function, a constant, a member of its global object, a type.</summary>
    public static object? FindIn(VbaLibrary library, string name)
    {
        if (library.FindFunction(name) is { } function)
            return function;
        if (library.FindConstant(name, out var constant))
            return constant;
        if (library.GlobalType?.Find(name) is { } member)
            return new GlobalMember(library, member);
        return library.FindType(name);
    }

    // ---- Events

    /// <summary>
    /// Finds the procedures that handle events: "Name_Event" for a variable declared WithEvents, for a document its own events ("Worksheet_Change"), for a
    /// form its controls' too.
    /// </summary>
    static void BindEvents(ProgramModule module)
    {
        if (module.IsStandard)
            return;
        foreach (var variable in module.Variables)
        {
            if (!variable.WithEvents || variable.Type.Class == null)
                continue;
            variable.Handlers = new Dictionary<string, Procedure>(StringComparer.OrdinalIgnoreCase);
            foreach (var procedure in module.Procedures)
            {
                if (procedure.Name.Length <= variable.Name.Length + 1 || !procedure.Name.StartsWith(variable.Name, StringComparison.OrdinalIgnoreCase) || procedure.Name[variable.Name.Length] != '_')
                    continue;
                var name = procedure.Name[(variable.Name.Length + 1)..];
                CheckHandler(procedure, ParametersOf(variable.Type.Class, name));
                if (procedure.Kind is ProcedureKind.Sub)
                    variable.Handlers.TryAdd(name, procedure);
            }
        }
        // A document's own events, and what a class does when an object is made and ends.
        if (module.BaseType is { } document)
        {
            foreach (var raised in document.RaisedEvents)
            {
                if (module.Names.GetValueOrDefault(document.EventName + "_" + raised.Name) is ProcedureGroup handler)
                    CheckHandler(handler.First, raised.ParameterList);
            }
        }
        foreach (var name in new[] { "Class_Initialize", "Class_Terminate" })
        {
            if (module.Source.Kind == VbaModuleKind.Class && module.Names.GetValueOrDefault(name) is ProcedureGroup own)
                CheckHandler(own.First, []);
        }
    }

    /// <summary>The parameters of an event of a class or of a type of the host's; null where there is none of the name.</summary>
    static IReadOnlyList<VbaParameter>? ParametersOf(IObjectType type, string name) => type is ProgramModule own ? own.Events.GetValueOrDefault(name)?.Parameters
        : ((VbaType)type).RaisedEvents.FirstOrDefault(e => e.Name.Equals(name, StringComparison.OrdinalIgnoreCase))?.ParameterList;

    /// <summary>A procedure that handles an event is a Sub with the event's parameters: as many, of the same types, by reference or not. Their names are its own.</summary>
    static void CheckHandler(Procedure procedure, IReadOnlyList<VbaParameter>? parameters)
    {
        if (parameters != null && (procedure.Kind != ProcedureKind.Sub || !VbaParameter.AreSame(procedure.Parameters, parameters, withDefaults: true)))
            procedure.Module.Note(VbaErrorCode.EventMismatch, procedure.Syntax!.NameStart, procedure.Syntax.NameStart + procedure.Name.Length, procedure.Name);
    }
}

/// <summary>A member of a library's global object, called without naming the object.</summary>
sealed record GlobalMember(VbaLibrary Library, VbaTypeMember Member);
