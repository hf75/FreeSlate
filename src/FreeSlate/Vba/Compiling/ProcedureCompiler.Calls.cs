using FreeSlate.Vba.Library;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>A call whose member is found when the program runs: its name, what is wanted, and the names of arguments given by name (the last ones).</summary>
sealed class LateCall(string name, VbaMemberKinds kinds, string[] names, bool isStatement)
{
    public string Name { get; } = name;
    public VbaMemberKinds Kinds { get; } = kinds;
    public string[] ArgumentNames { get; } = names;

    /// <summary>Whether nobody asks for what it gives.</summary>
    public bool IsStatement { get; } = isStatement;

    /// <summary>What was found the last time, for objects of the same type.</summary>
    public object? KnownType { get; set; }
    public object? Known { get; set; }
}

sealed partial class ProcedureCompiler
{
    /// <summary>Calls something for what it gives, or as a statement.</summary>
    Operand EmitCall(CallTarget call, VbaMemberKinds kinds, bool isStatement = false)
    {
        var given = EmitCallOf(call, kinds, isStatement);
        // The sign of a type behind the name of a function or a property is that of what it gives: "Timer!", never "Now#". Whether the arguments fit is said before; a statement gives nothing.
        if (!isStatement && call.Name == null)
            CheckSign(call.Place, given.Type);
        return given;
    }

    /// <summary>Notes a sign behind a name that is not that of its type. (The functions that are words of the language take any, but Array; InStr too.)</summary>
    void CheckSign(Expression place, DataType type)
    {
        var (name, suffix) = place switch { NameExpression plain => (plain.Name, plain.Suffix), MemberExpression member => (member.Name, member.Suffix), _ => ("", '\0') };
        if (suffix == '\0' || TakesAnySign(name) || Matches(type.IsArray ? type.Element! : type, suffix) || place is NameExpression && VbaWords.IsReserved(VbaWords.Find(name)) && !name.Equals("Array", StringComparison.OrdinalIgnoreCase))
            return;
        Note(VbaErrorCode.InvalidTypeCharacter, place);
    }

    /// <summary>Functions Office does not mind any sign behind: "InStr%(a, b)", "String%(5, "a")".</summary>
    static bool TakesAnySign(string name) => name.ToUpperInvariant() is "INSTR" or "INSTRB" or "STRCOMP" or "STRING" or "INPUT" or "INPUTB";

    Operand EmitCallOf(CallTarget call, VbaMemberKinds kinds, bool isStatement)
    {
        var arguments = call.Arguments ?? [];
        if (call.Group is { } group)
        {
            var procedure = group.Call ?? group.Get;
            if (procedure == null)
            {
                Note(VbaErrorCode.ReadWriteOnly, call.Place, group.Name);
                return Constant(VbaValue.Empty, group.First.Parameters.Length > 0 ? group.First.Parameters[^1].Type : DataType.Variant);
            }
            if (!isStatement && !procedure.IsFunction)
                Note(VbaErrorCode.ExpectedFunction, call.Place, group.Name);
            return EmitProcedure(call, procedure, arguments, null);
        }
        if (call.Member is { } member)
        {
            if (!isStatement && member.GivesNothing)
                Note(VbaErrorCode.ExpectedFunction, call.Place, member.Name);
            if ((member.Kinds & kinds) == 0)
            {
                Note((member.Kinds & VbaMemberKinds.Event) != 0 ? VbaErrorCode.MemberNotFound : VbaErrorCode.ReadWriteOnly, call.Place, member.Name);
                return Constant(VbaValue.Empty, member.Result);
            }
            return EmitMember(call, member, arguments, kinds, null);
        }
        if (call.Declare is { } declare)
        {
            if (!isStatement && declare.Result.Kind == VbaKind.Empty)
                Note(VbaErrorCode.ExpectedFunction, call.Place, declare.Name);
            return EmitDeclared(call, declare, arguments);
        }
        return EmitLate(call, arguments, kinds, null, isStatement);
    }

    // ---- Which argument belongs to which parameter

    /// <summary>
    /// The arguments by their parameters: null for one that was left out. Those behind the parameters belong to a ParamArray.
    /// </summary>
    Argument?[]? Match(VbaParameter[] parameters, int count, List<Argument> arguments, Node place, bool noNames = false)
    {
        var noted = module.Errors.Count;
        var matched = Arrange(parameters, count, arguments, place, noNames);
        FindBehind(noted, arguments, all: true);
        return matched;
    }

    Argument?[]? Arrange(VbaParameter[] parameters, int count, List<Argument> arguments, Node place, bool noNames)
    {
        var open = count > 0 && count == parameters.Length && parameters[^1].IsParamArray;
        var single = open ? count - 1 : count;
        var matched = new Argument?[Math.Max(count, open ? arguments.Count : 0)];
        var named = false;
        var wrong = false;
        for (var i = 0; i < arguments.Count; i++)
        {
            var argument = arguments[i];
            if (argument.Name != null)
            {
                named = true;
                var index = System.Array.FindIndex(parameters, 0, count, p => p.Name.Equals(argument.Name, StringComparison.OrdinalIgnoreCase));
                if (open || noNames)
                {
                    Note(VbaErrorCode.NamedWithParamArray, argument.Value!);
                    return null;
                }
                if (index < 0 || matched[index] != null)
                {
                    module.Note(index < 0 ? VbaErrorCode.NamedArgumentNotFound : VbaErrorCode.NamedArgumentTwice, argument.NameStart, argument.NameStart + argument.Name.Length, argument.Name);
                    wrong = true;
                    continue;
                }
                matched[index] = argument;
                continue;
            }
            if (named)
            {
                Note(VbaErrorCode.InvalidArgumentSyntax, argument.Value ?? place);
                return null;
            }
            if (i >= matched.Length)
            {
                Note(VbaErrorCode.ArgumentCount, place);
                return null;
            }
            if (argument.Value != null)
                matched[i] = argument;
        }
        // What is missing may be what was named wrongly.
        for (var i = 0; i < single && !wrong; i++)
        {
            if (matched[i] == null && !parameters[i].IsOptional)
            {
                Note(VbaErrorCode.ArgumentNotOptional, place, parameters[i].Name);
                return null;
            }
        }
        return wrong ? null : matched;
    }

    /// <summary>Arguments of a call that cannot be made are read all the same, for the errors in them.</summary>
    Operand Discard(List<Argument> arguments, DataType type)
    {
        foreach (var argument in arguments)
        {
            if (argument.Value != null)
                Read(argument.Value);
        }
        return Constant(type.IsArray || type.IsRecord ? VbaValue.Empty : type.Initial, type);
    }

    // ---- Procedures of the program

    /// <summary>Calls a procedure; of a property that is given a value, the value goes to its last parameter.</summary>
    Operand EmitProcedure(CallTarget call, Procedure called, List<Argument> arguments, (Operand Value, Node Place)? value)
    {
        var parameters = called.Parameters;
        var count = parameters.Length - (value != null ? 1 : 0);
        if (count < 0 || Match(parameters, count, arguments, call.Place) is not { } matched)
            return Discard(arguments, called.Result);
        // A text of fixed length cannot be given ByRef itself, for the procedure may make it longer or shorter: it is given a copy, which
        // comes back cut to the length. Where it goes is found out before the call.
        List<(Place Place, int Index)>? fixedTexts = null;
        for (var i = 0; i < count; i++)
        {
            if (parameters[i] is { IsByRef: true, Type.Kind: VbaKind.String } && matched[i] is { ByValue: false, Value: { } expression } && PeekType(expression) is { FixedLength: > 0 })
                (fixedTexts ??= []).Add((Locate(expression), i));
        }
        var frame = Temps(FirstParameter + parameters.Length);
        var (forSlot, forVariant) = argumentSlot;
        argumentSlot = default;
        if (call.Object is { } target)
            Emit(Op.Move, frame + MeSlot, target.Slot);
        // Arguments with a call in them are worked out first, from the first on; those without behind them, from the last on: "f(x, Change(x))" gives twice what
        // Change made of x, "f(1 / 0, CLng("x"))" is error 13, and of "f(New C, New C)" the second object is made first.
        for (var i = 0; i < count; i++)
        {
            if (Calls(matched, i))
                Work(i);
        }
        for (var i = count - 1; i >= 0; i--)
        {
            if (!Calls(matched, i))
                Work(i);
        }
        if (value is { } given)
        {
            // A property that takes a Variant is given an object itself, by Let too, and an array as a copy.
            var type = parameters[^1].Type;
            var fitted = Coerce(given.Value, type, given.Place);
            Emit(type.IsVariant && fitted.IsShared && !fitted.IsConstant ? Op.CopyValue : Op.Move, frame + FirstParameter + count, fitted.Slot);
        }
        Emit(called.Module.IsClass && call.Object is { Slot: not MeSlot } ? Op.CallMethod : Op.Call, frame, Link(called), forSlot, forVariant ? 1 : 0);
        if (fixedTexts != null)
        {
            foreach (var (place, index) in fixedTexts)
            {
                var slot = frame + FirstParameter + index;
                Emit(Op.Fit, slot, slot, place.Type.FixedLength);
                StoreRaw(place, slot);
            }
        }
        top = frame + 1;
        return new Operand(frame, called.Result, true);

        bool Calls(Argument?[] matched, int i)
        {
            var end = parameters[i].IsParamArray ? matched.Length : i + 1;
            for (; i < end; i++)
            {
                if (matched[i]?.Value is { } value && MayCall(value))
                    return true;
            }
            return false;
        }

        void Work(int i)
        {
            var slot = frame + FirstParameter + i;
            if (parameters[i].IsParamArray)
                EmitRest(matched.AsSpan(i), slot);
            else if (fixedTexts?.Find(t => t.Index == i) is { Place.Kind: not PlaceKind.None } text)
                Emit(Op.Move, slot, Load(text.Place).Slot);
            else if (matched[i] is { } argument)
                EmitArgument(parameters[i], argument, slot);
            else
                EmitOmitted(parameters[i], slot);
            argumentSlot = default;
        }
    }

    /// <summary>The slot of the argument that a call worked out next gives, and whether the parameter is a Variant: objects nobody takes end in the order of these.</summary>
    (int Slot, bool IsVariant) argumentSlot;

    /// <summary>What a parameter holds whose argument was left out.</summary>
    void EmitOmitted(VbaParameter parameter, int slot) => Emit(Op.Move, slot, Constant(parameter.Omitted, parameter.Type).Slot);

    /// <summary>All further arguments as an array of Variants, each a place where it is one.</summary>
    void EmitRest(ReadOnlySpan<Argument?> rest, int slot)
    {
        var count = rest.Length;
        while (count > 0 && rest[count - 1] == null)
            count--;
        var first = Temps(count);
        for (var i = 0; i < count; i++)
        {
            if (rest[i] is not { } argument)
                Emit(Op.Move, first + i, Constant(VbaValue.Missing).Slot);
            else if (argument.Value is NewExpression made)
                Emit(Op.Move, first + i, ReadNew(made, first + i, 2).Slot);
            else
                EmitAny(argument, first + i);
        }
        Emit(Op.MakeArray, slot, first, count);
    }

    /// <summary>An argument for a parameter nothing is known of: a place where it is one, else its value.</summary>
    void EmitAny(Argument argument, int slot)
    {
        var expression = argument.Value!;
        if (!argument.ByValue && expression is NameExpression or MemberExpression or IndexExpression)
        {
            var place = Locate(expression);
            if (place.Type.IsRecord)
                Note(VbaErrorCode.TypeToVariant, expression);
            if (place.Type.IsNew)
                Load(place);
            if (place.Type.IsArray || !Refer(place, slot))
                Emit(Op.Move, slot, (IsItem(place) ? ReferToItem(place.Call!) : Load(place)).Slot);
            return;
        }
        var value = Read(expression);
        if (value.Type.IsRecord)
            Note(VbaErrorCode.TypeToVariant, expression);
        if (value.Slot != slot)
            Emit(Op.Move, slot, value.Slot);
    }

    /// <summary>An argument for a parameter of a procedure of the program.</summary>
    void EmitArgument(VbaParameter parameter, Argument argument, int slot, bool isDeclared = false)
    {
        var type = parameter.Type;
        var expression = argument.Value!;
        if (expression is AddressOfExpression address)
        {
            Emit(Op.Move, slot, AddressOf(address).Slot);
            return;
        }
        if (!parameter.IsByRef || argument.ByValue)
        {
            // ByVal in the call is for Declare: what a procedure of the program takes ByRef it is not given so.
            if (parameter.IsByRef && !isDeclared)
                Note(VbaErrorCode.TypeMismatch, expression);
            EmitByValue(expression, type, slot);
            return;
        }
        if (expression is NameExpression or MemberExpression or IndexExpression)
        {
            var place = Locate(expression);
            if (place.Kind == PlaceKind.Call && expression is not MemberExpression)
                argumentSlot = (slot, type.IsVariant);
            if (type.IsArray || type.IsRecord)
            {
                if (place.Kind != PlaceKind.None && !place.Type.Equals(type) && !(type.IsArray && place.Type.IsArray && place.Type.Element!.Equals(type.Element!)))
                    Note(type.IsRecord && !place.Type.IsVariant ? VbaErrorCode.ByRefMismatch : VbaErrorCode.ArrayOrTypeExpected, expression);
                Emit(Op.Move, slot, Load(place).Slot);
                return;
            }
            if (place.Type.IsRecord)
            {
                Note(type.IsVariant ? VbaErrorCode.TypeToVariant : VbaErrorCode.ByRefMismatch, expression);
                return;
            }
            if (place.Type.IsArray)
            {
                if (!type.IsVariant)
                    Note(VbaErrorCode.ByRefMismatch, expression);
                Emit(Op.Move, slot, Load(place).Slot);
                return;
            }
            if (place.Kind is not (PlaceKind.None or PlaceKind.Value or PlaceKind.Call or PlaceKind.FieldOf))
            {
                if (place.Type.IsNew)
                    Load(place);
                if (type.IsVariant || place.Type.Kind == type.Kind && place.Type.FixedLength == 0 && FitsClass(place.Type, type))
                {
                    Refer(place, slot);
                    return;
                }
                Note(VbaErrorCode.ByRefMismatch, expression);
                return;
            }
            // An element of a Variant is a variable that is a Variant.
            if (!type.IsVariant && IsItem(place))
                Note(VbaErrorCode.ByRefMismatch, expression);
            var value = type.IsVariant && IsItem(place) ? ReferToItem(place.Call!) : Coerce(Load(place), type, expression);
            Emit(Op.Move, slot, value.Slot);
            return;
        }
        EmitByValue(expression, type, slot);
    }

    /// <summary>The type of a variable, a field or an element, as far as declarations tell it, without working anything out.</summary>
    DataType? PeekType(Expression? expression) => expression switch
    {
        NameExpression { Bracketed: false } name => (Find(name.Name) as VariableSymbol)?.Type,
        MemberExpression { Bang: false } member when (member.Target != null ? PeekType(member.Target) : withs.Count > 0 ? withs[^1].Type : null) is { IsRecord: true, Record: { } record } && record.Find(member.Name) is >= 0 and var index => record.Fields[index].Type,
        IndexExpression index when PeekType(index.Target) is { IsArray: true, Element: { } element } => element,
        _ => null,
    };

    /// <summary>The type of what a function of the program gives.</summary>
    DataType? PeekResult(Expression expression) => expression switch
    {
        NameExpression { Bracketed: false } name => (Find(name.Name) as ProcedureGroup)?.Call is { IsFunction: true } function ? function.Result : null,
        IndexExpression { Target: NameExpression name, Arguments: var arguments } when PeekResult(name) is { IsArray: false } type => arguments.Count >= 0 ? type : null,
        _ => null,
    };

    /// <summary>Whether a variable of the one class may be given for a parameter of the other: any object where nothing is said of it.</summary>
    static bool FitsClass(DataType from, DataType to) => !to.IsObject || to.Class == null || from.Class == null || from.Class == to.Class || from.Class is VbaType a && to.Class is VbaType b && a.Is(b) || from.Class is ProgramModule c && c.Implemented.Exists(i => i.Type == to.Class);

    /// <summary>An argument's value alone; an array for a Variant is a copy.</summary>
    void EmitByValue(Expression expression, DataType type, int slot)
    {
        if (expression is NewExpression made)
        {
            var given = Coerce(ReadNew(made, slot, type.IsVariant ? 1 : 0), type, expression, slot);
            if (given.Slot != slot)
                Emit(Op.Move, slot, given.Slot);
            return;
        }
        if (expression is NameExpression or IndexExpression { Target: NameExpression })
            argumentSlot = (slot, type.IsVariant);
        if (!type.IsVariant)
        {
            ReadInto(expression, type, slot);
            return;
        }
        var value = Read(expression);
        if (value.Type.IsRecord)
            Note(VbaErrorCode.TypeToVariant, expression);
        if (value.Type.IsArray || value.Type.IsVariant && value.IsShared && !value.IsConstant)
            Emit(Op.CopyValue, slot, value.Slot);
        else if (value.Slot != slot)
            Emit(Op.Move, slot, value.Slot);
    }

    Operand AddressOf(AddressOfExpression address)
    {
        var found = address.Procedure switch
        {
            NameExpression name => Find(name.Name),
            MemberExpression { Target: { } target } member when Namespace(target) is { } owner => FindInside(owner, member.Name),
            _ => null,
        };
        if (found is ProcedureGroup { Call: { Module.IsStandard: true } procedure })
            return Constant(VbaValue.Object(new ProcedureAddress(procedure)), DataType.Of(VbaKind.LongLong));
        Note(found switch { null => VbaErrorCode.VariableNotDefined, VariableSymbol or ConstantSymbol or VbaValue => VbaErrorCode.ExpectedProcedure, _ => VbaErrorCode.InvalidUseOfAddressOf }, address.Procedure, (address.Procedure as NameExpression)?.Name);
        return Constant(VbaValue.LongLong(0));
    }

    // ---- Members of the host and of libraries

    Operand EmitMember(CallTarget call, VbaTypeMember member, List<Argument> arguments, VbaMemberKinds kinds, (Operand Value, Node Place)? value)
    {
        var parameters = member.ParameterList;
        if (Match(parameters, parameters.Length, arguments, call.Place, noNames: member.DeclaringType.IsModule && parameters.Length > 0 && parameters[^1].IsParamArray) is not { } matched)
            return Discard(arguments, member.Result);
        if (member.Name is "LBound" or "UBound" && IsStandard(member) && matched[0]!.Value is { } asked && (PeekType(asked) ?? PeekResult(asked)) is { IsArray: false, IsVariant: false } or { IsArray: false, FixedLength: > 0 })
        {
            Note(VbaErrorCode.ExpectedArray, asked);
            return Constant(0);
        }
        if (member.Name is "Len" or "LenB" && member.DeclaringType is { IsModule: true, Library: var library } && library == VbaStandard.Library && LengthOf(matched[0]!, member.Name == "LenB") is { } length)
            return length;
        // What is left out at the end is not given at all, where nothing stands for it.
        var open = parameters.Length > 0 && parameters[^1].IsParamArray;
        var count = open && arguments.Count < parameters.Length ? parameters.Length - 1 : matched.Length;
        var more = value != null ? 1 : 0;
        var frame = Temps(FirstParameter + count + more);
        if (call.Library != null)
            Emit(Op.Global, frame + MeSlot, Link(call.Library));
        else if (call.Object is { } target)
            Emit(Op.Move, frame + MeSlot, target.Slot);
        // As for procedures: arguments with a call in them first, those without from the last on; the list at the end from its first on.
        var single = open ? Math.Min(count, parameters.Length - 1) : count;
        for (var i = 0; i < single; i++)
        {
            if (matched[i]?.Value is { } value1 && MayCall(value1))
                Work(i);
        }
        for (var i = single; i < count; i++)
            Work(i);
        for (var i = single - 1; i >= 0; i--)
        {
            if (matched[i]?.Value is not { } value1 || !MayCall(value1))
                Work(i);
        }
        void Work(int i)
        {
            var parameter = i < parameters.Length ? parameters[i] : parameters[^1];
            var slot = frame + FirstParameter + i;
            if (matched[i] is not { Value: { } expression } argument)
                Emit(Op.Move, slot, Constant(parameter.IsParamArray ? VbaValue.Missing : parameter.Default.IsMissing && i < arguments.Count && !arguments.Exists(a => a.Name != null) ? VbaValue.Skipped : parameter.Default).Slot);
            else if (expression is AddressOfExpression address)
                Emit(Op.Move, slot, AddressOf(address).Slot);
            else if (parameter.IsByRef || parameter.IsParamArray && member.DeclaringType.IsModule)
                EmitAny(argument, slot);
            else if (parameter.Type.IsVariant || parameter.IsParamArray)
            {
                // A function of a library works on values: an object stands for its default member. Members of objects see the object.
                var read = Read(expression);
                if (read.Type.IsRecord)
                    Note(VbaErrorCode.TypeToVariant, expression);
                // The functions that are words of the language work as operators do: "CStr(Nothing)" is refused when it is compiled, "Left(Nothing, 1)" when it runs.
                if (IsStandard(member) && VbaWords.IsReserved(VbaWords.Find(member.Name)))
                {
                    CheckNothing(read, expression);
                    if (read.Type.IsObject && !IsNothing(read) && DefaultAsks(read.Type))
                        Note(VbaErrorCode.ArgumentNotOptional, expression);
                }
                if (member.DeclaringType.IsModule && !parameter.IsAny && MayBeObject(read.Type))
                    Emit(Op.Value, slot, read.Slot, read.Type.IsObject ? 2 : 1);
                else if (read.Slot != slot)
                    Emit(Op.Move, slot, read.Slot);
            }
            else
                ReadInto(expression, parameter.Type, slot);
        }
        if (value is { } given)
        {
            // The value has the type of the property, where that is not an object's class: there the host looks itself.
            var type = member.Result;
            var fitted = type.IsVariant || type.IsObject || type.IsArray ? given.Value : Coerce(given.Value, type, given.Place);
            Emit(Op.Move, frame + FirstParameter + count, fitted.Slot);
        }
        Emit(member.DeclaringType.IsModule ? Op.CallLibrary : Op.CallHost, frame, Link(member), (int)kinds, count + more);
        top = frame + 1;
        return new Operand(frame, member.Result, true, IsKept: member.Result.IsVariant && !member.DeclaringType.IsModule);
    }

    /// <summary>
    /// Len of a variable declared with a type of its own is how many bytes the type has, not how long the value's text is: 2 for an Integer that holds 12345.
    /// An expression of such a type is refused (measured: "Variable required"). Null for texts and Variants, whose text is counted.
    /// </summary>
    Operand? LengthOf(Argument argument, bool inMemory)
    {
        var expression = argument.Value!;
        while (expression is ParenthesizedExpression { Inner: var inner })
            expression = inner;
        var type = PeekType(expression);
        if (type == null)
        {
            // What is no variable: its type shows when it is compiled, and then it is compiled for nothing.
            var (before, places, mark) = (Here, statements.Count, top);
            var errors = module.Errors.Count;
            type = Read(expression).Type;
            code.RemoveRange(before, code.Count - before);
            statements.RemoveRange(places, statements.Count - places);
            top = mark;
            if (module.Errors.Count > errors)
                return Constant(0);
            if (type.Kind is VbaKind.String or VbaKind.Variant or VbaKind.Object or VbaKind.Null or VbaKind.Empty or VbaKind.Error)
                return null;
            Note(type.IsArray ? VbaErrorCode.TypeMismatch : VbaErrorCode.VariableRequired, expression);
            return Constant(0);
        }
        if (type.Kind == VbaKind.String && type.FixedLength > 0 && inMemory)
            return Size(2 * type.FixedLength);
        if (type.Kind is VbaKind.String or VbaKind.Variant or VbaKind.Object)
            return null;
        if (type.IsArray)
        {
            Note(VbaErrorCode.TypeMismatch, expression);
            return Constant(0);
        }
        return Size(type.IsRecord && inMemory ? RecordBytes.SizeOf(type.Record!) : RecordType.SizeOf(type));

        // The size of a variable is a constant and an Integer: Len(i) * 20000 is an overflow.
        Operand Size(int size) => size <= short.MaxValue ? Constant(VbaValue.Integer((short)size)) : Constant(size);
    }

    Operand EmitDeclared(CallTarget call, DeclareSymbol declare, List<Argument> arguments)
    {
        if (Match(declare.Parameters, declare.Parameters.Length, arguments, call.Place) is not { } matched)
            return Discard(arguments, declare.Result);
        var frame = Temps(FirstParameter + matched.Length);
        for (var i = 0; i < matched.Length; i++)
        {
            var parameter = i < declare.Parameters.Length ? declare.Parameters[i] : declare.Parameters[^1];
            var slot = frame + FirstParameter + i;
            if (matched[i] is not { } argument)
                EmitOmitted(parameter, slot);
            else if (argument.Value is AddressOfExpression address)
                Emit(Op.Move, slot, AddressOf(address).Slot);
            else if (parameter.TypeName == "Any")
                EmitAny(argument, slot);
            else
                EmitArgument(parameter, argument, slot, isDeclared: true);
        }
        Emit(Op.CallDeclared, frame, Link(declare), 0, matched.Length);
        top = frame + 1;
        return new Operand(frame, declare.Result, true);
    }

    // ---- What is found when the program runs

    /// <param name="call">What is called.</param>
    /// <param name="arguments">Its arguments.</param>
    /// <param name="kinds">How it is called.</param>
    /// <param name="value">What a property is given.</param>
    /// <param name="isStatement">Whether nobody takes the result.</param>
    /// <param name="isReferred">Whether an element of an array is wanted as a place, not its value.</param>
    Operand EmitLate(CallTarget call, List<Argument> arguments, VbaMemberKinds kinds, (Operand Value, Node Place)? value, bool isStatement, bool isReferred = false)
    {
        var names = new List<string>();
        foreach (var argument in arguments)
        {
            if (argument.Name != null)
                names.Add(argument.Name);
            else if (names.Count > 0)
            {
                Note(VbaErrorCode.InvalidArgumentSyntax, argument.Value ?? call.Place);
                return Discard(arguments, DataType.Variant);
            }
        }
        var more = value != null ? 1 : 0;
        var frame = Temps(FirstParameter + arguments.Count + more);
        Emit(Op.Move, frame + MeSlot, call.Object!.Value.Slot);
        for (var i = 0; i < arguments.Count; i++)
        {
            var slot = frame + FirstParameter + i;
            if (arguments[i].Value == null)
                Emit(Op.Move, slot, Constant(VbaValue.Missing).Slot);
            else
                EmitAny(arguments[i], slot);
        }
        if (value is { } given)
            Emit(Op.Move, frame + FirstParameter + arguments.Count, given.Value.Slot);
        links.Add(new LateCall(call.Name!, kinds, [.. names], isStatement));
        Emit(call.Name!.Length == 0 ? Op.CallDefault : Op.CallLate, frame, links.Count - 1, (call.Place is MemberExpression { Bang: true } ? 2 : call.Object!.Value is { IsFresh: true } or { IsKept: true } ? 3 : 0) | (isReferred ? 4 : 0), arguments.Count + more);
        top = frame + 1;
        return new Operand(frame, DataType.Variant, true, IsKept: true);
    }

    /// <summary>
    /// Whether a place is what stands in parentheses behind a Variant. For Office it is a variable: an element of the array in there changes with it ("P v(1)", "Mid(v(1), 1) = "a""), where an object
    /// is in there it is what the default member gives, and a change of that is lost (measured).
    /// </summary>
    static bool IsItem(Place place) => place.Call is { Name: "", Object.Type.IsVariant: true };

    Operand ReferToItem(CallTarget call) => EmitLate(call, call.Arguments ?? [], VbaMemberKinds.Get | VbaMemberKinds.Method, null, false, isReferred: true);

    /// <summary>The place that something is read into, with one for what stands in parentheses behind a Variant.</summary>
    Place AsVariable(Place place) => IsItem(place) ? new Place(PlaceKind.Reference, DataType.Variant, ReferToItem(place.Call!).Slot) : place;

    // ---- Giving a value

    /// <summary>"a = b": the value was worked out before.</summary>
    void EmitLet(Place place, Operand value, Node target, Node source)
    {
        var type = place.Type;
        switch (place.Kind)
        {
            case PlaceKind.None:
                return;
            case PlaceKind.Call:
                LetCall(place.Call!, value, source);
                return;
            case PlaceKind.Value:
                if (MayBeObject(type) && target is not ParenthesizedExpression)
                    LetDefault(Load(place), value, target, source);
                else
                    Note(place.IsConstant || place.Variable == null && target is NameExpression ? VbaErrorCode.AssignToConstant : VbaErrorCode.AssignToFunction, target);
                return;
        }
        if (type.IsArray)
        {
            // An array of fixed size takes nothing, one without only an array of its type or what a Variant holds.
            if (type.Bounds == null && (value.Type.IsArray && value.Type.Element!.Equals(type.Element!) || value.Type.IsVariant || type.IsBytes && value.Type.Kind == VbaKind.String))
                Emit(Op.CopyArray, Load(place).Slot, value.Slot, value.IsFresh && value.Type.IsArray ? 1 : 0);
            else
                Note(VbaErrorCode.AssignToArray, target);
            return;
        }
        if (type.IsRecord)
        {
            if (value.Type.Record != type.Record)
                Note(IsNothing(value) ? VbaErrorCode.InvalidUseOfObject : value.Type.IsVariant ? VbaErrorCode.TypeToVariant : VbaErrorCode.TypeMismatch, source);
            else
                Emit(Op.CopyRecord, Load(place).Slot, value.Slot);
            return;
        }
        if (type.IsObject)
        {
            LetDefault(Load(place), value, target, source);
            return;
        }
        if (type.IsVariant)
        {
            if (value.Type.IsRecord)
            {
                Note(VbaErrorCode.TypeToVariant, source);
                return;
            }
            if (place.Variable?.IsWalked == true)
                Emit(Op.Unlocked, Load(place).Slot);
            value = Worth(value);
            var simple = value.IsPlain || !MayBeObject(value.Type) && !value.Type.IsArray;
            if (place.Kind == PlaceKind.Slot)
            {
                if (value.Slot != place.A || !simple)
                    Emit(Counts ? Op.LetCounted : simple ? Op.Move : Op.Let, place.A, value.Slot, value.IsShared ? 0 : 1);
                return;
            }
            if (!simple)
            {
                var plain = Temp();
                Emit(Op.Let, plain, value.Slot, value.IsShared ? 0 : 1);
                value = new Operand(plain, DataType.Variant);
            }
            StoreRaw(place, value.Slot);
            return;
        }
        // What Not makes of an array is an address, which only a LongPtr takes.
        if (value.Type.IsArray && !(value.Type.IsBytes && type.Kind == VbaKind.String) || value.Type.IsRecord
            || source is UnaryExpression { Operator: Operator.Not, Operand: var turned } && type.Kind != VbaKind.LongLong && PeekType(turned) is { IsArray: true })
        {
            Note(VbaErrorCode.TypeMismatch, source);
            return;
        }
        var fitted = Coerce(value, type, source, place.Kind == PlaceKind.Slot ? place.A : -1);
        if (place.Kind != PlaceKind.Slot || fitted.Slot != place.A)
            StoreRaw(place, fitted.Slot);
    }

    /// <summary>Gives a value to a property; one that can only be read may give an object that takes it.</summary>
    void LetCall(CallTarget call, Operand value, Node source)
    {
        var arguments = call.Arguments ?? [];
        if (call.Group is { } group)
        {
            if (group.Let is { } let)
                EmitProcedure(call, let, arguments, (value, source));
            else if (group.Get is { Result: var type } && MayBeObject(type) || group.Call is { IsFunction: true, Result: var other } && MayBeObject(other))
                LetDefault(EmitCall(call, VbaMemberKinds.Get | VbaMemberKinds.Method), value, call.Place, source);
            else if (group.Call is { IsFunction: false } sub)
            {
                // What a Sub lacks is said before that it gives nothing to be changed.
                if (Match(sub.Parameters, sub.Parameters.Length, arguments, call.Place) != null)
                    Note(VbaErrorCode.ExpectedFunction, call.Place, group.Name);
            }
            else
                Note(group.Call != null ? VbaErrorCode.AssignToFunction : group.Set != null ? VbaErrorCode.InvalidUseOfProperty : VbaErrorCode.AssignToReadOnly, call.Place, group.Name);
        }
        else if (call.Member is { } member)
        {
            // Members of the host's objects are given what an object is worth: "Cells(1, 1) = Cells(2, 1)" the value of the other cell; some take the object itself.
            if ((member.Kinds & VbaMemberKinds.Let) != 0)
                EmitMember(call, member, arguments, VbaMemberKinds.Let, (member.TakesObjects ? value : Plain(value), source));
            else if (MayBeObject(member.Result) && (member.Kinds & (VbaMemberKinds.Get | VbaMemberKinds.Method)) != 0)
                LetDefault(EmitCall(call, VbaMemberKinds.Get | VbaMemberKinds.Method), value, call.Place, source);
            else if (member.GivesNothing)
            {
                if (Match(member.ParameterList, member.ParameterList.Length, arguments, call.Place) != null)
                    Note(VbaErrorCode.ExpectedFunction, call.Place, member.Name);
            }
            else
                Note((member.Kinds & VbaMemberKinds.Get) != 0 ? VbaErrorCode.AssignToReadOnly : VbaErrorCode.AssignToFunction, call.Place, member.Name);
        }
        else if (call.Name != null)
            EmitLate(call, arguments, VbaMemberKinds.Let, (value, source), true);
        else
            Note(VbaErrorCode.AssignToFunction, call.Place);
    }

    /// <summary>Gives a value to an object: its default member takes it.</summary>
    void LetDefault(Operand target, Operand value, Node place, Node source)
    {
        switch (target.Type.Class)
        {
            case VbaType { Default: { } member }:
                LetCall(new CallTarget((Expression)place) { Member = member, Object = target }, Plain(value), source);
                break;
            case ProgramModule { DefaultMember: { } group }:
                LetCall(new CallTarget((Expression)place) { Group = group, Object = target }, Plain(value), source);
                break;
            case ProgramModule { BaseType.Default: { } inherited }:
                LetCall(new CallTarget((Expression)place) { Member = inherited, Object = target }, Plain(value), source);
                break;
            default:
                // A class without a default member is not refused here either: that is an error when it runs, 91 for Nothing, before the value is looked at, and else 438.
                EmitLate(new CallTarget((Expression)place) { Name = "", Object = target }, [], VbaMemberKinds.Let, (value, source), true);
                break;
        }
    }

    /// <summary>"Set a = b": the object was worked out before.</summary>
    void EmitSet(Place place, Operand value, Node target, Node source)
    {
        var type = place.Type;
        switch (place.Kind)
        {
            case PlaceKind.None:
                return;
            case PlaceKind.Value:
                Note(target is MeExpression ? VbaErrorCode.InvalidMe : VbaErrorCode.AssignToFunction, target);
                return;
            case PlaceKind.FieldOf when !MayBeObject(type):
                // The public variable of an object is a property to others, and this one is not set but given.
                Note(VbaErrorCode.InvalidUseOfProperty, target, place.Variable!.Name);
                return;
            case PlaceKind.Call when Settable(place.Call!):
                break;
            case PlaceKind.Call:
                Note(VbaErrorCode.InvalidUseOfProperty, target, place.Call!.Group?.Name ?? place.Call.Member?.Name);
                return;
        }
        if (place.Kind != PlaceKind.Call && !MayBeObject(type))
        {
            Note(type.IsArray ? VbaErrorCode.AssignToArray : VbaErrorCode.ObjectRequired, target);
            return;
        }
        // "Set v = Null" and "Set v = Empty" are errors only when they run. What is no object for sure a Variant refuses because it is none, a variable of a class because the types differ.
        if (!MayBeObject(value.Type) && value.Type.Kind is not (VbaKind.Null or VbaKind.Empty))
        {
            Note(type.IsObject ? VbaErrorCode.TypeMismatch : VbaErrorCode.ObjectRequired, source);
            return;
        }
        if (place.Kind == PlaceKind.Call)
        {
            SetCall(place.Call!, value, source);
            return;
        }
        var slot = place.Kind == PlaceKind.Slot && !Counts ? place.A : Temp();
        Emit(Op.SetObject, slot, value.Slot, type.Class == null || value.Type.Class == type.Class ? -1 : Link(type.Class), type.IsVariant ? 1 : 0);
        if (slot != place.A || place.Kind != PlaceKind.Slot)
            StoreRaw(place, slot);
    }

    /// <summary>Whether Set can stand before a member: a property that takes objects, or one that gives an object whose default member may. What a function of the program gives is a Variant or any object then.</summary>
    static bool Settable(CallTarget call) => call.Group is { Call: null } group ? group.Set != null || group.Get is { Result: var type } && MayBeObject(type)
        : call.Group is { Call: { IsFunction: true, Result: var given } } ? given.IsVariant || given.IsObject && given.Class == null
        : call.Member is not { } member || (member.Kinds & VbaMemberKinds.Set) != 0 || MayBeObject(member.Result) || member.GivesNothing;

    void SetCall(CallTarget call, Operand value, Node source)
    {
        var arguments = call.Arguments ?? [];
        if (!(value.IsConstant && constants[~value.Slot].IsNothing) && value.Type.IsVariant)
        {
            var checkedObject = Temp();
            Emit(Op.SetObject, checkedObject, value.Slot, -1);
            value = new Operand(checkedObject, DataType.Object);
        }
        if (call.Group is { } group)
        {
            if (group.Set is { } set)
                EmitProcedure(call, set, arguments, (value, source));
            else if (group.Call is { IsFunction: true })
                EmitLate(new CallTarget(call.Place) { Name = "", Object = EmitCall(call, VbaMemberKinds.Get | VbaMemberKinds.Method) }, [], VbaMemberKinds.Set, (value, source), true);
            else
                Note(group.Call != null ? VbaErrorCode.AssignToFunction : VbaErrorCode.SetNotAllowed, call.Place, group.Name);
        }
        else if (call.Member is { } member)
        {
            // A property described with one way to take a value takes objects by it too.
            if ((member.Kinds & (VbaMemberKinds.Set | VbaMemberKinds.Let)) != 0)
                EmitMember(call, member, arguments, (member.Kinds & VbaMemberKinds.Set) != 0 ? VbaMemberKinds.Set : VbaMemberKinds.Let, (value, source));
            else if (MayBeObject(member.Result) && (member.Kinds & (VbaMemberKinds.Get | VbaMemberKinds.Method)) != 0)
                EmitLate(new CallTarget(call.Place) { Name = "", Object = EmitCall(call, VbaMemberKinds.Get | VbaMemberKinds.Method) }, [], VbaMemberKinds.Set, (value, source), true);
            else
                Note((member.Kinds & VbaMemberKinds.Get) != 0 ? VbaErrorCode.AssignToReadOnly : VbaErrorCode.AssignToFunction, call.Place, member.Name);
        }
        else if (call.Name != null)
            EmitLate(call, arguments, VbaMemberKinds.Set, (value, source), true);
        else
            Note(VbaErrorCode.AssignToFunction, call.Place);
    }
}

/// <summary>What AddressOf gives: a procedure for the host to call.</summary>
sealed class ProcedureAddress(Procedure procedure) : VbaObject
{
    public Procedure Procedure { get; } = procedure;

    static readonly VbaType Described = VbaType.Of<ProcedureAddress>("Procedure", _ => { });

    public override VbaType Type => Described;
}
