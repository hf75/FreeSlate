using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

enum PlaceKind : byte
{
    /// <summary>Nothing: an error was noted.</summary>
    None,

    /// <summary>Slot A.</summary>
    Slot,

    /// <summary>What the parameter in slot A refers to.</summary>
    Reference,

    /// <summary>Variable B of the module.</summary>
    Module,

    /// <summary>Variable B of the object the procedure belongs to.</summary>
    Field,

    /// <summary>Variable B of the object in A.</summary>
    FieldOf,

    /// <summary>Field B of the record in A.</summary>
    RecordField,

    /// <summary>The element of the array in A at index B.</summary>
    Element,

    /// <summary>The element of the array in A at the C indices from slot B on.</summary>
    Elements,

    /// <summary>A value that is no place: the operand A.</summary>
    Value,

    /// <summary>What a call gives, or a property that takes a value.</summary>
    Call,
}

/// <summary>Where an expression leads: to read it, to give it a value, or to hand it on ByRef.</summary>
struct Place(PlaceKind kind, DataType type, int a = 0, int b = 0, int c = 0)
{
    public PlaceKind Kind = kind;
    public DataType Type = type;
    public int A = a, B = b, C = c;
    public VariableSymbol? Variable;
    public CallTarget? Call;

    /// <summary>For a value: whether it was made just now, and whether an array in it may be an object's all the same (see <see cref="Operand"/>).</summary>
    public bool IsFresh, IsKept;

    /// <summary>Whether it is a constant of a library.</summary>
    public bool IsConstant;

    public static Place Of(Operand value) => new(PlaceKind.Value, value.Type, value.Slot) { IsFresh = value.IsFresh, IsKept = value.IsKept };
}

/// <summary>Something that is called: a procedure of the program, a member of the host's, a name looked up when the program runs.</summary>
sealed class CallTarget(Expression place)
{
    /// <summary>Where it stands, for errors.</summary>
    public Expression Place { get; } = place;

    public ProcedureGroup? Group { get; init; }

    public VbaTypeMember? Member { get; init; }

    public DeclareSymbol? Declare { get; init; }

    /// <summary>A name to be looked up in the object, "" for its default member or an array's elements.</summary>
    public string? Name { get; init; }

    /// <summary>The object it belongs to.</summary>
    public Operand? Object { get; init; }

    /// <summary>The library whose global object it belongs to.</summary>
    public VbaLibrary? Library { get; init; }

    /// <summary>What stands in the parentheses; null where there are none.</summary>
    public List<Argument>? Arguments { get; set; }

    /// <summary>Whether arguments can belong to it: with none, "f(1)" is the first of what f gives.</summary>
    public bool TakesArguments => Group != null
        ? (Group.Call ?? Group.Get) is { } get ? get.Parameters.Length > 0 : Group.First.Parameters.Length > 1
        : Member != null ? Member.ParameterList.Length > 0 : true;
}

sealed partial class ProcedureCompiler
{
    static readonly Place Nowhere = new(PlaceKind.None, DataType.Variant);

    /// <summary>What the With blocks around name, the innermost last.</summary>
    readonly List<Operand> withs = [];

    /// <summary>Finds out where an expression leads; what stands before the last dot or parenthesis is worked out.</summary>
    Place Locate(Expression expression, bool isCalled = false)
    {
        switch (expression)
        {
            case NameExpression name:
                return LocateName(name, isCalled);
            case MemberExpression member:
                return LocateMember(member);
            case IndexExpression index:
                return LocateIndex(index);
            case MeExpression:
                return Place.Of(Me(expression));
            case ParenthesizedExpression { Inner: var inner } when inner is NameExpression or MemberExpression or IndexExpression:
                return Place.Of(Read(expression));
            default:
                return Place.Of(Read(expression));
        }
    }

    Operand Me(Node place)
    {
        if (module.IsStandard)
        {
            Note(VbaErrorCode.InvalidMe, place);
            return Constant(VbaValue.Nothing);
        }
        if (module.IsDocument)
            return Constant(VbaValue.Object(module.Host), DataType.Of(module));
        return new Operand(MeSlot, DataType.Of(module));
    }

    Place LocateName(NameExpression name, bool isCalled)
    {
        var found = Find(name.Name);
        // In a function its name is the variable for what it gives; with parentheses behind it calls itself.
        if (isCalled && found is VariableSymbol { Index: ResultSlot, Storage: Storage.Local } && module.Names.TryGetValue(name.Name, out var itself))
            found = itself;
        // "Left$" in a dialog's module is the library's function, not the dialog's place.
        if (name.Suffix != '\0' && found is VbaTypeMember { DeclaringType.IsModule: false } own && !Matches(own.Result, name.Suffix) && program.FindGlobal(name.Name, module) is { } outer)
            found = outer;
        if (found == null && name.Bracketed)
        {
            var slot = Temp();
            Emit(Op.Evaluate, slot, -1, Link(name.Name));
            return Place.Of(new Operand(slot, DataType.Variant, true));
        }
        if (found == null && !isCalled && !module.IsExplicit)
            found = AddLocal(name.Name, name.Suffix != '\0' ? ProgramModule.BySuffix(name.Suffix) : module.Untyped(name.Name), name);
        if (name.Suffix != '\0' && found is VariableSymbol known && !Matches(known.Type.IsArray ? known.Type.Element! : known.Type, name.Suffix))
            Note(VbaErrorCode.InvalidTypeCharacter, name);
        return LocateFound(found, name, name.Name, name.Suffix, isCalled);
    }

    static bool Matches(DataType type, char suffix) => ProgramModule.BySuffix(suffix).Kind == type.Kind;

    /// <summary>The place of what a name was found to be, without an object before it.</summary>
    Place LocateFound(object? found, Expression place, string name, char suffix, bool isCalled)
    {
        switch (found)
        {
            case VariableSymbol variable:
                return LocateVariable(variable);
            case ConstantSymbol constant:
                program.Evaluate(constant, FindLocal);
                CheckSign(place, constant.Type);
                return Place.Of(Constant(constant.Value, constant.Type));
            case VbaValue value:
                CheckSign(place, DataType.Of(value.kind));
                return Place.Of(Constant(value)) with { IsConstant = true };
            case ProcedureGroup group:
                return Called(new CallTarget(place) { Group = group, Object = group.Module!.IsStandard || group.Module.IsDocument ? null : Me(place) });
            case DeclareSymbol declare:
                return Called(new CallTarget(place) { Declare = declare });
            case GlobalMember global:
                return Called(new CallTarget(place) { Member = global.Member, Library = global.Library });
            case VbaTypeMember { DeclaringType.IsModule: true } function:
                // "Left$" is a function of its own beside "Left": one that gives a text. "Left%" is none.
                if (suffix != '\0' && function.DeclaringType.Library?.FindFunction(function.Name + "$") is { } text)
                {
                    if (suffix == '$')
                        function = text;
                    else if (!TakesAnySign(function.Name))
                    {
                        Note(isCalled ? VbaErrorCode.ProcedureNotDefined : VbaErrorCode.VariableNotDefined, place, name + suffix);
                        return Nowhere;
                    }
                }
                return Called(new CallTarget(place) { Member = function });
            case VbaTypeMember member:
                return Called(new CallTarget(place) { Member = member, Object = Me(place) });
            case ProgramModule { IsDocument: true } document:
                return Place.Of(Constant(VbaValue.Object(document.Host), DataType.Of(document)));
            case ProgramModule { IsClass: true, Source.HasDefaultInstance: true } type:
                var slot = Temp();
                Emit(Op.DefaultInstance, slot, Link(type));
                return Place.Of(new Operand(slot, DataType.Of(type), true));
            case ProgramModule or VbaType { IsModule: true }:
                Note(VbaErrorCode.ModuleNotVariable, place, name);
                return Nowhere;
            case EnumSymbol or VbaEnumeration:
                Note(VbaErrorCode.EnumNotVariable, place, name);
                return Nowhere;
            case VbaLibrary or VbaProject:
                Note(VbaErrorCode.ProjectNotVariable, place, name);
                return Nowhere;
            case Symbol[]:
                Note(VbaErrorCode.AmbiguousName, place, name);
                return Nowhere;
            case EventSymbol:
                Note(VbaErrorCode.ExpectedProcedure, place, name);
                return Nowhere;
            default:
                Note(isCalled ? VbaErrorCode.ProcedureNotDefined : VbaErrorCode.VariableNotDefined, place, name);
                return Nowhere;
        }
    }

    Symbol? FindLocal(string name) => localConstants.TryGetValue(name, out var constant) ? constant : variables.GetValueOrDefault(name);

    Place LocateVariable(VariableSymbol variable) => new(variable.Storage switch
    {
        Storage.Local => PlaceKind.Slot, Storage.Reference => PlaceKind.Reference, Storage.Module => PlaceKind.Module, _ => PlaceKind.Field,
    }, variable.Type, variable.Index, variable.Index) { Variable = variable };

    Place Called(CallTarget target) => new(PlaceKind.Call, ResultOf(target)) { Call = target };

    static DataType ResultOf(CallTarget target)
    {
        if (target.Group is { } group)
            return (group.Call ?? group.Get)?.Result ?? group.First.Parameters[^1].Type;
        return target.Member?.Result ?? target.Declare?.Result ?? DataType.Variant;
    }

    // ---- Members

    /// <summary>What a name before a dot stands for where it is no value: a library, the project, a module, an enumeration.</summary>
    object? Namespace(Expression expression)
    {
        var found = expression switch
        {
            NameExpression { Bracketed: false } name => Find(name.Name),
            MemberExpression { Target: { } target, Bang: false } member when Namespace(target) is { } outer => FindInside(outer, member.Name),
            _ => null,
        };
        return found is VbaLibrary or VbaProject or EnumSymbol or VbaEnumeration or VbaType { IsModule: true } or ProgramModule { IsStandard: true } ? found : null;
    }

    object? FindInside(object owner, string name)
    {
        switch (owner)
        {
            case VbaLibrary library:
                // LBound and UBound belong to the language and to no library.
                return library == Library.VbaStandard.Library && VbaWords.Find(name) is VbaWord.LBound or VbaWord.UBound ? null : Program.FindIn(library, name);
            case VbaProject:
                return program.Find(name) ?? program.FindGlobal(name, module);
            case EnumSymbol own:
                return own.Members.Find(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            case VbaEnumeration enumeration:
                foreach (var (member, value) in enumeration.Members)
                {
                    if (member.Equals(name, StringComparison.OrdinalIgnoreCase))
                        return (VbaValue)value;
                }
                return null;
            case VbaType type:
                return type.Find(name) ?? (type.FindConstant(name, out var constant) ? constant : (object?)null);
            case ProgramModule other:
                module.Use(other);
                return other.Names.TryGetValue(name, out var symbol) && (symbol.Access != Access.Private || other == module) && (other.IsStandard || symbol is EnumSymbol or ConstantSymbol) ? symbol : null;
            default:
                return null;
        }
    }

    Place LocateMember(MemberExpression member)
    {
        if (member.Target != null && !member.Bang && Namespace(member.Target) is { } owner)
        {
            var found = FindInside(owner, member.Name);
            if (found != null && !IsType(found))
                return LocateFound(found, member, member.Name, member.Suffix, isCalled: true);
            Note(owner is VbaLibrary ? VbaErrorCode.UnknownLibraryMember : VbaErrorCode.MemberNotFound, member, member.Name);
            return Nowhere;
        }
        Operand target;
        if (member.Target != null)
            target = ReadTarget(member.Target);
        else if (withs.Count > 0)
            target = withs[^1];
        else
        {
            Note(VbaErrorCode.InvalidReference, member);
            return Nowhere;
        }
        if (member.Bang)
        {
            // "a!b" is a("b") with a's default member. A record has none.
            if (target.Type.IsRecord)
            {
                Note(VbaErrorCode.QualifierNotCollection, member);
                return Nowhere;
            }
            var place = Indexed(target, member, [new Argument(new LiteralExpression(member.NameStart, member.End, VbaValue.Text(member.Name)))]);
            return place;
        }
        if (member.Bracketed && MayEvaluate(target.Type, member.Name))
        {
            var (from, slot) = (Temp(), Temp());
            Emit(Op.Move, from, target.Slot);
            Emit(Op.Evaluate, slot, from, Link(member.Name));
            return Place.Of(new Operand(slot, DataType.Variant, true));
        }
        return MemberOf(target, member, member.Name);
    }

    /// <summary>Whether a name in brackets behind an object of a type may be a text the object makes something of: where it has no such member, or where only the running program knows.</summary>
    static bool MayEvaluate(DataType type, string name) => type.IsVariant || type.IsObject && type.Class switch
    {
        null => true,
        VbaType host => host.Evaluate != null && host.Find(name) == null,
        ProgramModule own => own.BaseType?.Evaluate != null && own.BaseType.Find(name) == null && !own.Names.ContainsKey(name),
        _ => false,
    };

    /// <summary>What stands before a dot or a parenthesis: an object, a record or an array itself, not a copy.</summary>
    Operand ReadTarget(Expression expression) => Load(Locate(expression));

    Place MemberOf(Operand target, Expression place, string name)
    {
        var type = target.Type;
        if (type.IsRecord)
        {
            var index = type.Record!.Find(name);
            if (index >= 0)
            {
                CheckSign(place, type.Record.Fields[index].Type);
                return new Place(PlaceKind.RecordField, type.Record.Fields[index].Type, target.Slot, index);
            }
            Note(VbaErrorCode.MemberNotFound, place, name);
            return Nowhere;
        }
        if (type.IsVariant || type.IsObject && type.Class == null)
            return Called(new CallTarget(place) { Name = name, Object = target });
        if (!type.IsObject)
        {
            Note(VbaErrorCode.InvalidQualifier, place);
            return Nowhere;
        }
        switch (type.Class)
        {
            case ProgramModule other:
                if (other.Names.TryGetValue(name, out var symbol) && symbol.Access != Access.Private)
                {
                    if (symbol is VariableSymbol variable)
                        return other.IsDocument ? LocateVariable(variable) : new Place(PlaceKind.FieldOf, variable.Type, target.Slot, variable.Index) { Variable = variable };
                    if (symbol is ProcedureGroup group)
                        return Called(new CallTarget(place) { Group = group, Object = other.IsDocument ? null : target });
                }
                if (other.BaseType?.Find(name) is { } inherited)
                    return Called(new CallTarget(place) { Member = inherited, Object = target });
                // A document's module is closed, whatever its object allows elsewhere.
                if (other is { IsDocument: false, BaseType.IsExtensible: true })
                    return Called(new CallTarget(place) { Name = name, Object = target });
                break;
            case VbaType host:
                if (host.Find(name) is { } member)
                    return Called(new CallTarget(place) { Member = member, Object = target });
                if (host.IsExtensible)
                    return Called(new CallTarget(place) { Name = name, Object = target });
                break;
        }
        Note(VbaErrorCode.MemberNotFound, place, name);
        return Nowhere;
    }

    // ---- Parentheses

    Place LocateIndex(IndexExpression index)
    {
        var noted = module.Errors.Count;
        var place = Locate(index.Target, isCalled: true);
        FindBehind(noted, index.Arguments);
        if (place.Kind == PlaceKind.None)
        {
            // What is wrong in the arguments is said all the same.
            foreach (var argument in index.Arguments)
            {
                if (argument.Value != null)
                    Read(argument.Value);
            }
            return place;
        }
        if (place.Kind == PlaceKind.Call && place.Call!.Arguments == null && (place.Call.TakesArguments || index.Arguments.Count == 0))
        {
            place.Call.Arguments = index.Arguments;
            return place;
        }
        // "a()" is the array itself.
        if (index.Arguments.Count == 0 && place.Type.IsArray)
            return place;
        // Of an array that a function without parameters gives, "f(1)" is no element: that is "f()(1)".
        if (place is { Kind: PlaceKind.Call, Type.IsArray: true, Call: { Group: not null, Arguments: null } })
        {
            Note(VbaErrorCode.ArgumentCount, index, NameOf(index.Target));
            return Nowhere;
        }
        if (!place.Type.IsArray && !MayBeObject(place.Type))
        {
            // What a member or a function without parameters gives takes no arguments; a variable that is no array is none.
            Note(place.Kind is PlaceKind.Call or PlaceKind.FieldOf ? VbaErrorCode.ArgumentCount : VbaErrorCode.ExpectedArray, index, NameOf(index.Target));
            return Nowhere;
        }
        return Indexed(Load(place), index, index.Arguments);
    }

    static string? NameOf(Expression expression) => expression switch { NameExpression name => name.Name, MemberExpression member => member.Name, IndexExpression index => NameOf(index.Target), _ => null };

    /// <summary>A value with arguments behind it: an element of an array, or what an object's default member gives.</summary>
    Place Indexed(Operand target, Expression place, List<Argument> arguments)
    {
        if (target.Type.IsArray)
            return Element(target, place, arguments);
        if (target.Type.IsVariant || target.Type.IsObject && target.Type.Class == null)
            return Called(new CallTarget(place) { Name = "", Object = target, Arguments = arguments });
        if (target.Type.Class is VbaType { Default: { } member })
        {
            var called = Called(new CallTarget(place) { Member = member, Object = target });
            if (called.Call!.TakesArguments || arguments.Count == 0)
            {
                called.Call.Arguments = arguments;
                return called;
            }
            return Indexed(Load(called), place, arguments);
        }
        if (target.Type.Class is ProgramModule type)
        {
            if (type.DefaultMember is { } group)
            {
                var called = Called(new CallTarget(place) { Group = group, Object = target });
                if (called.Call!.TakesArguments || arguments.Count == 0)
                {
                    called.Call.Arguments = arguments;
                    return called;
                }
                return Indexed(Load(called), place, arguments);
            }
            if (type.BaseType?.Default is { } inherited)
            {
                // "UserForm1!TextBox1": the default member is the collection, whose own takes the name.
                var called = Called(new CallTarget(place) { Member = inherited, Object = target });
                if (!called.Call!.TakesArguments && arguments.Count > 0)
                    return Indexed(Load(called), place, arguments);
                called.Call.Arguments = arguments;
                return called;
            }
        }
        // What a default member without parameters gave: "Err(1)".
        if (!target.Type.IsObject)
        {
            Note(VbaErrorCode.ArgumentCount, place, NameOf(place));
            return Nowhere;
        }
        // A class without a default member: that is an error when it runs (438).
        return Called(new CallTarget(place) { Name = "", Object = target, Arguments = arguments });
    }

    Place Element(Operand array, Expression place, List<Argument> arguments)
    {
        var element = array.Type.Element!;
        if (array.Type.Bounds is { } bounds && bounds.Length != arguments.Count)
            Note(VbaErrorCode.ArrayDimensionCount, place);
        foreach (var argument in arguments)
        {
            if (argument.Value == null || argument.Name != null)
            {
                Note(VbaErrorCode.ArrayDimensionCount, place);
                return Nowhere;
            }
        }
        // An index in a call changes no variable read before it: the array is a thing of its own.
        if (arguments.Count == 1)
            return new Place(PlaceKind.Element, element, array.Slot, ReadAs(arguments[0].Value!, DataType.Long).Slot);
        var first = Temps(arguments.Count);
        for (var i = 0; i < arguments.Count; i++)
            ReadInto(arguments[i].Value!, DataType.Long, first + i);
        return new Place(PlaceKind.Elements, element, array.Slot, first, arguments.Count);
    }

    // ---- Reading, giving a value, handing on

    /// <summary>What stands at a place.</summary>
    Operand Load(Place place)
    {
        int slot;
        switch (place.Kind)
        {
            case PlaceKind.None:
                return Constant(VbaValue.Empty, DataType.Variant);
            case PlaceKind.Value:
                return new Operand(place.A, place.Type, place.IsFresh, false, place.IsKept);
            case PlaceKind.Slot:
                if (place.Type.IsNew)
                    Emit(Op.EnsureNew, place.A, Link(place.Type.Class!), 0, Counts ? 1 : 0);
                return new Operand(place.A, place.Type);
            case PlaceKind.Call:
                return EmitCall(place.Call!, VbaMemberKinds.Get | VbaMemberKinds.Method);
            case PlaceKind.Reference:
                Emit(Op.LoadReference, slot = Temp(), place.A);
                break;
            case PlaceKind.Module:
                Emit(Op.LoadModule, slot = Temp(), Link(place.Variable!.Module!.Values), place.B);
                break;
            case PlaceKind.Field:
                Emit(Op.LoadField, slot = Temp(), 0, place.B);
                break;
            case PlaceKind.FieldOf:
                Emit(Op.LoadFieldOf, slot = Temp(), place.A, place.B, Link(place.Variable!.Module!));
                break;
            case PlaceKind.RecordField:
                Emit(Op.LoadRecordField, slot = Temp(), place.A, place.B);
                break;
            case PlaceKind.Element:
                Emit(Op.LoadElement, slot = Temp(), place.A, place.B);
                break;
            default:
                Emit(Op.LoadElements, slot = Temp(), place.A, place.B, place.C);
                break;
        }
        if (place.Type.IsNew)
        {
            Emit(Op.EnsureNew, slot, Link(place.Type.Class!));
            StoreRaw(place, slot);
        }
        return new Operand(slot, place.Type);
    }

    /// <summary>Puts a value of the place's type there.</summary>
    void StoreRaw(Place place, int value)
    {
        var counted = Counts && place.Type.HoldsObjects ? 1 : 0;
        switch (place.Kind)
        {
            case PlaceKind.Slot:
                if (place.A != value)
                    Emit(counted != 0 ? Op.MoveCounted : Op.Move, place.A, value);
                break;
            case PlaceKind.Reference:
                Emit(Op.StoreReference, place.A, value, 0, counted);
                break;
            case PlaceKind.Module when place.Variable!.WithEvents:
                Emit(Op.StoreWithEvents, -1, value, place.B, Link(place.Variable.Module!));
                break;
            case PlaceKind.Module:
                Emit(Op.StoreModule, value, Link(place.Variable!.Module!.Values), place.B, counted);
                break;
            case PlaceKind.Field when place.Variable!.WithEvents:
                Emit(Op.StoreWithEvents, MeSlot, value, place.B, Link(place.Variable.Module!));
                break;
            case PlaceKind.Field:
                Emit(Op.StoreField, value, 0, place.B, counted);
                break;
            case PlaceKind.FieldOf when place.Variable!.WithEvents:
                Emit(Op.StoreWithEvents, place.A, value, place.B, Link(place.Variable.Module!));
                break;
            case PlaceKind.FieldOf:
                Emit(Op.StoreFieldOf, place.A, value, place.B, Link(place.Variable!.Module!) << 1 | counted);
                break;
            case PlaceKind.RecordField:
                Emit(Op.StoreRecordField, place.A, value, place.B, counted);
                break;
            case PlaceKind.Element:
                Emit(Op.StoreElement, place.A, value, place.B, counted);
                break;
            case PlaceKind.Elements:
                Emit(Op.StoreElements, place.A, value, place.B, place.C | counted << 8);
                break;
        }
    }

    /// <summary>Puts a reference to a place into a slot, as a ByRef parameter takes it; false for what is no place.</summary>
    bool Refer(Place place, int slot)
    {
        var kind = (int)place.Type.Kind;
        switch (place.Kind)
        {
            case PlaceKind.Slot:
                Emit(Op.ReferToSlot, slot, place.A, kind);
                return true;
            case PlaceKind.Reference:
                Emit(Op.ReferToSlot, slot, place.A, kind);
                return true;
            case PlaceKind.Module:
                Emit(Op.ReferToModule, slot, Link(place.Variable!.Module!.Values), place.B, kind);
                return true;
            case PlaceKind.Field:
                Emit(Op.ReferToField, slot, 0, place.B, kind);
                return true;
            case PlaceKind.FieldOf:
                // The public variable of an object is a property to others: they get what is in it.
                return false;
            case PlaceKind.RecordField:
                Emit(Op.ReferToRecordField, slot, place.A, place.B, kind);
                return true;
            case PlaceKind.Element:
                var index = Temp();
                Emit(Op.Move, index, place.B);
                Emit(Op.ReferToElement, slot, place.A, index, 1);
                return true;
            case PlaceKind.Elements:
                Emit(Op.ReferToElement, slot, place.A, place.B, place.C);
                return true;
            default:
                return false;
        }
    }
}
