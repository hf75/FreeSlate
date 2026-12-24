using System.Runtime.CompilerServices;
using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

sealed partial class Execution
{
    const int Me = ProcedureCompiler.MeSlot, First = ProcedureCompiler.FirstParameter;

    // ---- Objects

    /// <summary>The object in a slot before a dot: error 91 for Nothing, 424 for what is no object.</summary>
    static VbaObject ObjectOf(in VbaValue value) =>
        value.kind == VbaKind.Object ? (VbaObject?)value.o ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet) : throw VbaErrors.Raise(VbaErrors.ObjectRequired);

    static VbaInstance InstanceOf(in VbaValue value) => ObjectOf(value) as VbaInstance ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);

    /// <summary>Set: the value has to be an object, or Nothing, and one of the class the variable is declared with. A value for a Variant is error 13, for an object's variable error 424.</summary>
    /// <param name="value">What Set gives.</param>
    /// <param name="type">The class it has to be of, null for any.</param>
    /// <param name="target">What it is for: 0 a variable declared as an object, 1 a Variant, 2 what With keeps, which may be anything.</param>
    static void CheckObject(in VbaValue value, object? type, int target)
    {
        if (value.kind != VbaKind.Object)
        {
            if (target == 2)
                return;
            throw VbaErrors.Raise(target == 1 ? VbaErrors.TypeMismatch : VbaErrors.ObjectRequired);
        }
        if (type != null && value.o != null && !VbaType.Fits(value, DataType.Of((IObjectType)type)))
            throw VbaErrors.Mismatch();
    }

    static bool Same(in VbaValue a, in VbaValue b)
    {
        if (a.kind != VbaKind.Object || b.kind != VbaKind.Object)
            throw VbaErrors.Raise(VbaErrors.ObjectRequired);
        return ReferenceEquals(a.o, b.o) || a.o is VbaObject x && b.o is VbaObject y && Equals(x.Identity, y.Identity);
    }

    /// <summary>
    /// What Not makes of an array: Excel turns the bits of its address around, which is 0 as long as the array has no elements. Programs ask with "Not Not a" whether it has some, so the number
    /// stands for nothing else here either.
    /// </summary>
    static VbaValue NotOf(in VbaValue array) => VbaValue.LongLong(array.o is VbaArray { Rank: > 0 } made ? ~(0x10000L + (uint)System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(made)) : -1);

    static bool IsOf(in VbaValue value, object? type)
    {
        // A number, a text or an array in a Variant is of no class; only Nothing cannot be asked (measured).
        if (value.kind != VbaKind.Object)
            return false;
        if (value.o == null)
            throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
        return type == null || VbaType.Fits(value, DataType.Of((IObjectType)type));
    }

    /// <summary>The procedure of an object's class that stands for one of an interface.</summary>
    static Procedure Implementation(VbaInstance made, Procedure wanted) =>
        made.Class.Maps.TryGetValue(wanted.Module, out var map) && map.TryGetValue(wanted, out var found) ? found : throw VbaErrors.Raise(VbaErrors.NoSuchMember);

    /// <summary>A public variable of an interface is a property to the class that implements it: "IShape_Width".</summary>
    static Procedure Accessor(VbaInstance made, ProgramModule contract, int variable, ProcedureKind kind)
    {
        var name = contract.Name + "_" + contract.Variables[variable].Name;
        return made.Class.Procedures.Find(p => p.Kind == kind && p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
    }

    void GetImplemented(VbaInstance made, ProgramModule contract, int variable, int slot) => EnterAbove(Accessor(made, contract, variable, ProcedureKind.PropertyGet), made, slot);

    void LetImplemented(VbaInstance made, ProgramModule contract, int variable, VbaValue value) =>
        EnterAbove(Accessor(made, contract, variable, value.kind == VbaKind.Object ? ProcedureKind.PropertySet : ProcedureKind.PropertyLet), made, -2, value);

    /// <summary>
    /// Makes an object of a class and puts it into a slot, that of a variable or, for an expression, one at a place of the stack; true where its Class_Initialize runs
    /// first.
    /// </summary>
    bool Make(IObjectType type, ref VbaValue slot, bool isVariable, int at = 0)
    {
        if (type is not ProgramModule module)
        {
            var host = (VbaType)type;
            host.Describe();
            Put(ref slot, (host.create ?? throw VbaErrors.Raise(VbaErrors.CannotCreate))(machine));
            return false;
        }
        if (!module.IsChecked || module.Errors.Count > 0)
            VbaMachine.Check(module);
        var made = machine.Make(module);
        Put(ref slot, made);
        if (module.Initialize == null)
            return false;
        EnterAbove(module.Initialize, made, -2);
        return true;

        void Put(ref VbaValue slot, VbaObject made)
        {
            slot = VbaValue.Object(made);
            if (!machine.Counts)
                return;
            if (isVariable)
                made.references++;
            else
                machine.AddCandidate(made, at);
        }
    }

    /// <summary>
    /// Asks an object for what it is worth: what its default member gives comes into a place of the stack. A default member that needs arguments, as Item of a
    /// Collection does, is error 450 for a variable declared as an object and for what a call gave, and for an object in a Variant error 438.
    /// </summary>
    Step StartDefault(VbaObject? target, int slot, bool isDeclared)
    {
        if (target == null)
            throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
        if (--budget < 0)
            Look();
        if (target is VbaInstance made)
        {
            var type = made.Class;
            if (type.DefaultMember is { } group && (group.Get ?? group.Call) is { } procedure)
            {
                if (procedure.Required > 0)
                    throw VbaErrors.Raise(isDeclared ? VbaErrors.WrongArgumentCount : VbaErrors.NoSuchMember);
                EnterAbove(procedure, made, slot, [.. procedure.Parameters.Select(p => p.Omitted)]);
                return Step.Entered;
            }
            if (type.DefaultVariable is { } variable)
            {
                stack.Slots[slot] = made.Fields[variable.Index];
                return Step.Done;
            }
            target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        }
        var member = target.Type.Default ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        if (Array.Exists(member.ParameterList, p => !p.IsOptional && !p.IsParamArray))
            throw VbaErrors.Raise(isDeclared ? VbaErrors.WrongArgumentCount : VbaErrors.NoSuchMember);
        return InvokeArranged(member, VbaMemberKinds.Get | VbaMemberKinds.Method, target, slot, member.Arrange([])) ? Step.Done : Step.Waits;
    }

    // ---- Members of the host

    /// <summary>A member of an object of the host's; false where its answer comes later.</summary>
    bool CallHost(VbaTypeMember member, VbaMemberKinds kinds, int slot, int given)
    {
        var target = ObjectOf(stack.Slots[slot + Me]);
        if (target is VbaInstance made)
            target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        return Invoke(member, kinds, target, slot, given);
    }

    /// <summary>Calls a member whose arguments stand arranged behind the slot its result goes to.</summary>
    bool Invoke(VbaTypeMember member, VbaMemberKinds kinds, VbaObject? target, int slot, int given) =>
        Invoke(member, kinds, target, slot, new VbaArguments(machine, stack.Slots, slot + First, given));

    bool InvokeArranged(VbaTypeMember member, VbaMemberKinds kinds, VbaObject? target, int slot, VbaValue[] arguments) =>
        Invoke(member, kinds, target, slot, new VbaArguments(machine, arguments, 0, arguments.Length));

    bool Invoke(VbaTypeMember member, VbaMemberKinds kinds, VbaObject? target, int slot, in VbaArguments arguments)
    {
        var own = VbaType.Own(member, target);
        var call = own.Find(kinds) ?? throw VbaErrors.Raise((kinds & VbaMemberKinds.Get) == 0 ? VbaErrors.CannotSetProperty : VbaErrors.CannotReadProperty);
        if (machine.Counts && target is not (null or ICountsObjects))
            VbaMachine.Escape(arguments);
        if (machine.Guard is { } guard && !guard.Allows(own, kinds, arguments))
        {
            stack.Slots[slot] = Fitted(default, member.Result);
            return true;
        }
        if (!call.Invoke(target, arguments, out var result, out var task))
        {
            (waiting, waitingSlot, waitingType) = (task, slot, call.GivesValue ? member.Result : DataType.Variant);
            return false;
        }
        ref var place = ref stack.Slots[slot];
        place = result.kind == member.Result.Kind ? result : Fitted(result, member.Result);
        // The array may be the object's own: whoever puts something into it here puts it into a copy.
        if (place.kind == VbaKind.Array && target != null)
            place.high = 1;
        return true;
    }

    /// <summary>What a member gave as one of the type its signature names: the code behind it counts on that.</summary>
    VbaValue Fitted(in VbaValue value, DataType type) => type.Kind switch
    {
        VbaKind.Variant or VbaKind.Array or VbaKind.Record => value,
        VbaKind.Empty => default,
        VbaKind.Object => value.kind == VbaKind.Object ? value : value.kind == VbaKind.Empty ? VbaValue.Nothing : throw VbaErrors.Mismatch(),
        _ => region.Convert(value, type.Kind),
    };

    bool CallDeclared(DeclareSymbol declare, int slot, int given)
    {
        var task = machine.Host.CallDeclared(declare.Declaration, new VbaArguments(machine, stack.Slots, slot + First, given));
        if (!task.IsCompleted)
        {
            (waiting, waitingSlot, waitingType) = (task, slot, declare.Result);
            return false;
        }
        stack.Slots[slot] = Fitted(task.GetAwaiter().GetResult(), declare.Result);
        return true;
    }

    VbaValue Evaluate(VbaObject? target, string name)
    {
        // Behind an object the brackets may as well stand around the name of a member.
        if (target != null && target.Type.Find(name) != null)
            return target.Call(name);
        target ??= machine.Evaluator ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        if (target is VbaInstance { Base: { } host })
            target = host;
        return (target.Type.Evaluate ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember))(target, name, machine);
    }

    // ---- Members found by name

    static bool GivesValue(VbaMemberKinds kinds) => (kinds & (VbaMemberKinds.Let | VbaMemberKinds.Set)) != 0;

    /// <summary>Calls a member of an object nothing was known of when the program was compiled.</summary>
    Step CallLate(in Instruction i, int start)
    {
        var call = Unsafe.As<LateCall>(frames[count - 1].Procedure.Links[i.B]);
        var slot = start + i.A;
        var target = ObjectOf(stack.Slots[slot + Me]);
        if (target is VbaInstance made)
        {
            if (made.Class.Names.TryGetValue(call.Name, out var symbol) && symbol is ProcedureGroup or VariableSymbol && symbol.Access is Access.Public)
                return CallOwn(call, made, symbol, i, slot);
            // Excel knows by which of its interfaces a Variant got the object and offers the members of that alone; here they are all there, behind the class's own.
            foreach (var (_, contract) in made.Class.Implemented)
            {
                if (made.Class.Names.TryGetValue(contract.Name + "_" + call.Name, out symbol) && symbol is ProcedureGroup)
                    return CallOwn(call, made, symbol, i, slot);
            }
            target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        }
        else if (machine.DocumentOf(target) is { } document && document.Names.TryGetValue(call.Name, out var own) && own is ProcedureGroup or VariableSymbol && own.Access is Access.Public)
            return CallOwn(call, null, own, i, slot);
        var type = target.Type;
        if (call.KnownType != type)
        {
            if (type.Find(call.Name) is not { } known)
            {
                stack.Slots[slot] = !GivesValue(call.Kinds) && i.D == 0 && target.Inside(call.Name) is { } inside ? inside : throw VbaErrors.Raise(VbaErrors.NoSuchMember);
                return Step.Done;
            }
            (call.Known, call.KnownType) = (known, type);
        }
        try
        {
            return CallFound(call, (VbaTypeMember)call.Known!, target, i, slot);
        }
        catch (VbaException e) when (LateErrors.IsOther(e, target))
        {
            throw LateErrors.Of(e);
        }
    }

    /// <summary>An instruction to be done when the procedure or the member called now has given what it works on.</summary>
    void Then(in Instruction next)
    {
        ref var frame = ref frames[count - 1];
        frame.Pending = next;
        frame.HasPending = true;
    }

    /// <summary>
    /// An object that is to be given to something by Let stands for its default member: that is asked for, and the instruction comes again when it is there. False where nothing
    /// is to be done.
    /// </summary>
    bool AsksForValue(LateCall call, in Instruction i, int place, out Step step)
    {
        step = default;
        if (call.Kinds != VbaMemberKinds.Let || Dereferenced(stack.Slots[place]) is not { kind: VbaKind.Object } value)
            return false;
        Then(i);
        step = StartDefault((VbaObject?)value.o, place, true);
        return true;
    }

    /// <summary>What a member without parameters gives takes the arguments, or the value: "o.Cells(3, 1) = 9". The C of the instruction says that it came from there.</summary>
    static Instruction ThenDefault(in Instruction i, int given) => new(Op.CallDefault, i.A, i.B, 1, given);

    Step CallFound(LateCall call, VbaTypeMember member, VbaObject target, in Instruction i, int slot)
    {
        var kinds = call.Kinds;
        var hasValue = GivesValue(kinds);
        var indices = hasValue ? i.D - 1 : i.D;
        var isReadable = (member.Kinds & (VbaMemberKinds.Get | VbaMemberKinds.Method)) != 0;
        if (hasValue)
        {
            // Nothing is no text and no number.
            if (kinds == VbaMemberKinds.Let && (member.Kinds & VbaMemberKinds.Let) != 0 && member.Result is { IsObject: false, IsVariant: false } && Dereferenced(stack.Slots[slot + First + indices]).IsNothing)
                throw VbaErrors.Mismatch();
            if (!member.TakesObjects && AsksForValue(call, i, slot + First + indices, out var step))
                return step;
            // "c = 5" for a Collection: its default member cannot take that.
            if (call.Name.Length == 0 && indices < member.ParameterList.Count(p => !p.IsOptional && !p.IsParamArray))
                throw VbaErrors.Raise(VbaErrors.NoSuchMember);
            if ((member.Kinds & kinds) == 0 && kinds == VbaMemberKinds.Set && (member.Kinds & VbaMemberKinds.Let) != 0)
                kinds = VbaMemberKinds.Let;
            if ((member.Kinds & kinds) == 0)
            {
                // A property that can only be read gives an object whose default member takes the value.
                if (kinds != VbaMemberKinds.Let || !isReadable || !(member.Result.IsObject || member.Result.IsVariant))
                    throw VbaErrors.Raise((member.Kinds & VbaMemberKinds.Get) != 0 ? VbaErrors.WrongArgumentCount : VbaErrors.NoSuchMember);
                if (indices > 0 && member.ParameterList.Length == 0)
                {
                    Then(ThenDefault(i, i.D));
                    return InvokeArranged(member, VbaMemberKinds.Get | VbaMemberKinds.Method, target, slot + Me, []) ? Step.Done : Step.Waits;
                }
                Then(ThenDefault(i, 1));
                var taken = Arranged(member, call, stack.Slots.AsSpan(slot + First, indices), 0);
                stack.Slots[slot + First] = stack.Slots[slot + First + indices];
                return InvokeArranged(member, VbaMemberKinds.Get | VbaMemberKinds.Method, target, slot + Me, taken) ? Step.Done : Step.Waits;
            }
        }
        if (indices > 0 && member.ParameterList.Length == 0 && isReadable && !member.GivesNothing && (hasValue || !call.IsStatement))
        {
            Then(ThenDefault(i, i.D));
            return InvokeArranged(member, VbaMemberKinds.Get | VbaMemberKinds.Method, target, slot + Me, []) ? Step.Done : Step.Waits;
        }
        var arranged = Arranged(member, call, stack.Slots.AsSpan(slot + First, indices), hasValue ? 1 : 0);
        if (hasValue)
        {
            var given = Dereferenced(stack.Slots[slot + First + indices]);
            // An object of the host's that is found by name takes Null for no number and no text: error 13, not 94 (measured: "control.Width = Null").
            if (given.kind == VbaKind.Null && member.Result is { IsVariant: false, IsObject: false })
                throw VbaErrors.Mismatch();
            arranged[^1] = FitPlain(given, member.Result);
        }
        return InvokeArranged(member, kinds, target, slot, arranged) ? Step.Done : Step.Waits;
    }

    static VbaValue Dereferenced(in VbaValue value) => value.kind == VbaKind.Reference ? ByReference.Load(value) : value;

    /// <summary>Arguments in the order of a member's parameters, those given by name at their places.</summary>
    VbaValue[] Arranged(VbaTypeMember member, LateCall call, ReadOnlySpan<VbaValue> given, int more)
    {
        var parameters = member.ParameterList;
        var open = parameters.Length > 0 && parameters[^1].IsParamArray;
        var named = call.ArgumentNames.Length;
        var positional = given.Length - named;
        foreach (var name in call.ArgumentNames)
        {
            if (System.Array.FindIndex(parameters, p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is var index && (index < 0 || index < positional))
                throw VbaErrors.Raise(VbaErrors.NoSuchNamedArgument);
        }
        if (positional > parameters.Length && !open)
            throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
        var arranged = new VbaValue[Math.Max(positional, open ? parameters.Length - 1 : parameters.Length) + more];
        for (var i = 0; i < arranged.Length - more; i++)
        {
            var parameter = i < parameters.Length ? parameters[i] : parameters[^1];
            var value = VbaValue.Missing;
            if (i < positional)
                value = given[i];
            else
            {
                for (var j = 0; j < named; j++)
                {
                    if (call.ArgumentNames[j].Equals(parameter.Name, StringComparison.OrdinalIgnoreCase))
                        value = given[positional + j];
                }
            }
            // An argument that is missing is the wrong number of them here; for a procedure of the program it is error 449.
            arranged[i] = value.IsMissing ? parameter.IsOptional || parameter.IsParamArray ? parameter.Default : throw VbaErrors.Raise(VbaErrors.WrongArgumentCount) : Fit(value, parameter);
        }
        return arranged;
    }

    /// <summary>An argument as a parameter of the host's wants it: a place stays one where it is to be written to.</summary>
    static VbaValue Fit(in VbaValue value, VbaParameter parameter)
    {
        if (value.kind == VbaKind.Reference && (parameter.IsByRef || parameter.IsParamArray))
            return value;
        var plain = Dereferenced(value);
        return VbaTypeMember.Fit(parameter.IsParamArray ? plain : FitPlain(plain, parameter.Type), parameter);
    }

    /// <summary>
    /// A value for a parameter or a property of the host's, given by a late call, as the type that has wants it: Null, Nothing and an object without a default member are error 13
    /// here, where an early call says 94, 91 and 438.
    /// </summary>
    static VbaValue FitPlain(in VbaValue value, DataType type)
    {
        if (type.IsVariant || type.IsObject || type.IsArray || type.IsRecord || value.kind == type.Kind)
            return value;
        var plain = value.kind == VbaKind.Object ? value.AsObject is { HasDefault: true } o ? o.GetDefault() : throw VbaErrors.Mismatch() : value;
        return plain.IsNull ? throw VbaErrors.Mismatch() : VbaRegion.Current.Convert(plain, type.Kind);
    }

    /// <summary>Calls a procedure of the program by its name, or reads or sets a public variable of an object.</summary>
    Step CallOwn(LateCall call, VbaInstance? made, Symbol symbol, in Instruction i, int slot)
    {
        var hasValue = GivesValue(call.Kinds);
        var indices = hasValue ? i.D - 1 : i.D;
        if (symbol is VariableSymbol variable)
        {
            ref var place = ref (made?.Fields ?? variable.Module!.Values)[variable.Index];
            if (indices > 0)
            {
                stack.Slots[slot + Me] = place;
                Then(ThenDefault(i, i.D));
                return Step.Done;
            }
            if (call.Kinds == VbaMemberKinds.Set && !variable.Type.IsObject && !variable.Type.IsVariant)
                throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
            if (!hasValue)
            {
                if (place is { kind: VbaKind.Object, o: null } && variable.Type.IsNew)
                {
                    Then(i);
                    return Make(variable.Type.Class!, ref place, machine.Counts) ? Step.Entered : Step.Done;
                }
                stack.Slots[slot] = place;
                return Step.Done;
            }
            if (call.Kinds == VbaMemberKinds.Let && variable.Type.IsObject)
            {
                stack.Slots[slot + Me] = place;
                Then(ThenDefault(i, 1));
                return Step.Done;
            }
            if (AsksForValue(call, i, slot + First, out var step))
                return step;
            var value = Dereferenced(stack.Slots[slot + First]);
            StoreIn(ref place, variable.Type, value);
            return Step.Done;
        }
        var group = (ProcedureGroup)symbol;
        var procedure = !hasValue ? group.Call ?? group.Get : call.Kinds == VbaMemberKinds.Set ? group.Set : group.Let;
        var reader = group.Get ?? (group.Call is { IsFunction: true } function ? function : null);
        // Arguments for something without parameters are for what it gives, and so is a value where there is no Property Let: "o.ReadOnly = 5" is error 451 where it gives a
        // number, 438 where it gives an object without a default member. Everything else that does not fit is error 450.
        if (indices > 0 && reader is { Parameters.Length: 0 } && (hasValue ? call.Kinds == VbaMemberKinds.Let && (procedure == null || procedure.Parameters.Length == 1) : !call.IsStatement))
        {
            Then(ThenDefault(i, i.D));
            EnterAbove(reader, made, slot + Me);
            return Step.Entered;
        }
        if (procedure == null)
        {
            if (call.Kinds != VbaMemberKinds.Let || reader == null)
                throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
            var taken = stack.Slots.AsSpan(slot + First, indices).ToArray();
            stack.Slots[slot + First] = stack.Slots[slot + First + indices];
            Then(ThenDefault(i, 1));
            EnterAbove(reader, made, slot + Me, ArrangedOwn(reader, call, taken, 0));
            return Step.Entered;
        }
        if (indices > 0 && !hasValue && !call.IsStatement && !procedure.IsFunction && procedure.Parameters.Length == 0)
            throw VbaErrors.Raise(NoIndices);
        var arranged = ArrangedOwn(procedure, call, stack.Slots.AsSpan(slot + First, i.D).ToArray(), hasValue ? 1 : 0);
        stack.Ensure(slot + First + arranged.Length);
        stack.Slots[slot + Me] = VbaValue.Object(made);
        arranged.CopyTo(stack.Slots.AsSpan(slot + First));
        Enter(procedure, slot, -1);
        return Step.Entered;
    }

    /// <summary>Puts a value into a variable of a type, as an assignment does.</summary>
    void StoreIn(ref VbaValue place, DataType type, in VbaValue value)
    {
        VbaValue stored;
        if (type.IsArray)
        {
            CopyArray((VbaArray)place.o!, value, false);
            return;
        }
        if (type.IsRecord)
            throw VbaErrors.Mismatch();
        if (type.IsObject)
        {
            CheckObject(value, type.Class, 0);
            stored = value;
        }
        else if (type.IsVariant)
            stored = value.kind == VbaKind.Array ? VbaValue.Array(((VbaArray)value.o!).Copy()) : value;
        else
            stored = type.FixedLength > 0 ? VbaValue.RawText(type.Fit(region.ToText(value))) : region.Convert(value, type.Kind);
        if (machine.Counts)
            machine.Replace(ref place, stored);
        else
            place = stored;
    }

    /// <summary>Error 451: what a member without parameters gave takes no arguments and no value.</summary>
    const int NoIndices = 451;

    /// <summary>Arguments given without knowledge of the procedure, arranged and converted as its parameters want them; the last are those a property is given as its value.</summary>
    internal VbaValue[] ArrangedOwn(Procedure procedure, LateCall? call, ReadOnlySpan<VbaValue> given, int values)
    {
        var parameters = procedure.Parameters;
        var names = call?.ArgumentNames ?? [];
        var arranged = new VbaValue[parameters.Length];
        var open = procedure.HasParamArray;
        var positional = given.Length - names.Length - values;
        var places = parameters.Length - values;
        if (open && names.Length > 0)
            throw VbaErrors.Raise(VbaErrors.NoNamedArguments);
        foreach (var name in names)
        {
            var index = System.Array.FindIndex(parameters, 0, Math.Max(places, 0), p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (index < 0 || index < positional)
                throw VbaErrors.Raise(index < 0 ? VbaErrors.NoSuchNamedArgument : VbaErrors.WrongArgumentCount);
        }
        if (places < 0 || positional > places && !open)
            throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
        for (var i = 0; i < places; i++)
        {
            var parameter = parameters[i];
            if (parameter.IsParamArray)
            {
                arranged[i] = VbaValue.Array(VbaArray.Of(positional > i ? given[i..positional] : []));
                continue;
            }
            var value = VbaValue.Missing;
            if (i < positional)
                value = given[i];
            else
            {
                for (var j = 0; j < names.Length; j++)
                {
                    if (names[j].Equals(parameter.Name, StringComparison.OrdinalIgnoreCase))
                        value = given[positional + j];
                }
            }
            if (value.IsMissing && !(i < positional && parameter.Type.IsVariant))
                value = parameter.IsOptional ? parameter.Omitted : throw VbaErrors.Raise(VbaErrors.ArgumentNotOptional);
            arranged[i] = FitOwn(value, parameter);
        }
        if (values > 0)
            arranged[^1] = FitOwn(given[^1], parameters[^1]);
        return arranged;
    }

    VbaValue FitOwn(in VbaValue value, VbaParameter parameter)
    {
        var type = parameter.Type;
        if (value.kind == VbaKind.Reference && parameter.IsByRef && !type.IsArray && !type.IsRecord)
        {
            if (type.IsVariant || (VbaKind)value.high == type.Kind && (!type.IsObject || VbaType.Fits(ByReference.Load(value), type)))
                return value;
        }
        var plain = Dereferenced(value);
        if (type.IsVariant)
            return plain.kind == VbaKind.Array && !parameter.IsByRef ? VbaValue.Array(((VbaArray)plain.o!).Copy()) : plain;
        if (type.IsArray)
            return plain.kind == VbaKind.Array && ((VbaArray)plain.o!).type.Equals(type.Element!) ? plain : throw VbaErrors.Mismatch();
        if (type.IsRecord)
            return plain.kind == VbaKind.Record && plain.RecordValue.Type == type.Record ? plain : throw VbaErrors.Mismatch();
        if (type.IsObject)
            return VbaType.Fits(plain, type) ? plain : throw VbaErrors.Mismatch();
        // Nothing and objects without a default member do not fit: error 13 here, not 91 and 438 as elsewhere.
        if (plain.kind == VbaKind.Object)
            plain = (VbaObject?)plain.o is { HasDefault: true } o ? o.GetDefault() : throw VbaErrors.Mismatch();
        return type.FixedLength > 0 ? VbaValue.RawText(type.Fit(region.ToText(plain))) : region.Convert(plain, type.Kind);
    }

    /// <summary>
    /// What a value gives with arguments in parentheses, or what takes a value in its place: an element of an array, or the default member
    /// of an object.
    /// </summary>
    Step CallDefault(in Instruction i, int start)
    {
        var call = Unsafe.As<LateCall>(frames[count - 1].Procedure.Links[i.B]);
        var slot = start + i.A;
        var holder = Dereferenced(stack.Slots[slot + Me]);
        var hasValue = GivesValue(call.Kinds);
        var indices = hasValue ? i.D - 1 : i.D;
        // What a member without parameters gave (C is 1) is no variable: not even an array takes the arguments then ("o.Items(1)" is an error where "o.Items()(1)" is none).
        // "a!b" (2) is for objects alone. What a call gave (3) takes a value where it is an object. With 4 an element of an array is wanted as a place.
        var from = i.C & 3;
        if (from == 1 && holder is { kind: not VbaKind.Object } or { o: null })
            throw VbaErrors.Raise(holder.kind == VbaKind.Object ? VbaErrors.NoSuchMember : NoIndices);
        if (holder.kind != VbaKind.Object && (from == 2 || from == 3 && hasValue && indices == 0))
            throw VbaErrors.Raise(VbaErrors.ObjectRequired);
        switch (holder.kind)
        {
            case VbaKind.Array:
                if (hasValue && AsksForValue(call, i, slot + First + indices, out var asked))
                    return asked;
                var array = (VbaArray)holder.o!;
                Span<int> positions = stackalloc int[Math.Min(indices, 61)];
                for (var j = 0; j < positions.Length; j++)
                {
                    var index = Dereferenced(stack.Slots[slot + First + j]);
                    if (index.kind == VbaKind.Object)
                        index = ((VbaObject?)index.o ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet)).GetDefault();
                    positions[j] = region.ToLong(index);
                }
                var position = array.Position(positions);
                if (!hasValue)
                {
                    stack.Slots[slot] = (i.C & 4) != 0 && holder.high == 0 ? array.Refer(position) : array.Get(position);
                    return Step.Done;
                }
                var value = Dereferenced(stack.Slots[slot + First + indices]);
                if (call.Kinds == VbaMemberKinds.Set && value.kind != VbaKind.Object)
                    throw VbaErrors.Raise(VbaErrors.ObjectRequired);
                // An array an object gave is a copy to a program: what is put into it is lost ("c(2)(0) = 9" for a Collection).
                if (holder.high != 0)
                    return Step.Done;
                if (value.kind == VbaKind.Array)
                    value = VbaValue.Array(((VbaArray)value.o!).Copy());
                if (machine.Counts)
                    machine.Exchange(array.Get(position), value);
                array.Set(position, value);
                return Step.Done;
            case VbaKind.Object:
                var target = (VbaObject?)holder.o ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
                // "o = d": what d is worth; "o(1) = d" gives the object itself to a property of the program's.
                if (hasValue && indices == 0 && AsksForValue(call, i, slot + First, out asked))
                    return asked;
                if (target is VbaInstance made)
                {
                    if (((Symbol?)made.Class.DefaultMember ?? made.Class.DefaultVariable) is { } own)
                        return CallOwn(call, made, own, i, slot);
                    target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
                }
                return CallFound(call, target.Type.Default ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember), target, i, slot);
            default:
                throw VbaErrors.Mismatch();
        }
    }

    /// <summary>A value goes to a variable declared as an object, through a parameter that is a Variant: the object's default member takes it.</summary>
    Step LetThrough(VbaObject? target, VbaValue value)
    {
        if (target is VbaInstance made)
        {
            if (made.Class.DefaultMember is { } group)
            {
                EnterAbove(group.Let ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember), made, -2, ArrangedOwn(group.Let, null, [value], 1));
                return Step.Entered;
            }
            if (made.Class.DefaultVariable is { } variable)
            {
                StoreIn(ref made.Fields[variable.Index], variable.Type, value);
                return Step.Done;
            }
            target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        }
        var member = (target ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet)).Type.Default ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        ref var frame = ref frames[count - 1];
        return InvokeArranged(member, VbaMemberKinds.Let, target, frame.Base + frame.Procedure.FrameSize - 1, [.. member.Arrange([]), value]) ? Step.Done : Step.Waits;
    }

    // ---- For Each

    /// <summary>
    /// Begins a loop over an array or an object. The slot behind its own holds what a call gave until the procedure ends or the loop begins anew. The object of a
    /// variable is not held (a collection that ends meanwhile ends the loop), its array is locked.
    /// </summary>
    void StartEach(in VbaValue group, int slot, bool isTemporary)
    {
        if (machine.Counts)
            machine.Replace(ref stack.Slots[slot + 1], isTemporary ? group : default);
        switch (group.kind)
        {
            case VbaKind.Array:
                stack.Slots[slot] = VbaValue.Object(new ArrayWalk((VbaArray)group.o!));
                return;
            case VbaKind.Object:
                // Nothing in a variable is one error, Nothing that a function gave another (measured).
                var target = (VbaObject?)group.o ?? throw VbaErrors.Raise(isTemporary ? VbaErrors.ObjectRequired : VbaErrors.ObjectNotSet);
                if (target is VbaInstance made)
                {
                    if (made.Class.Enumerator is { } group2 && (group2.Get ?? group2.Call) is { Required: 0 } procedure)
                    {
                        EnterAbove(procedure, made, slot, [.. procedure.Parameters.Select(p => p.Omitted)]);
                        return;
                    }
                    target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
                }
                stack.Slots[slot] = VbaValue.Object(WalkOf(target));
                return;
            default:
                throw VbaErrors.Mismatch();
        }
    }

    static Walk WalkOf(VbaObject target)
    {
        if (target is Walk walk)
            return walk;
        target.Type.Describe();
        return new ItemWalk((target.Type.enumerate ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember))(target).GetEnumerator());
    }

    static bool NextOf(ref VbaValue holder, ref VbaValue item)
    {
        if (holder.o is not Walk walk)
        {
            if (holder.kind != VbaKind.Object)
                throw VbaErrors.Raise(VbaErrors.LoopNotReady);
            // What a class's own enumerator gave: that of a Collection as a rule.
            walk = WalkOf((VbaObject?)holder.o ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet));
            holder = VbaValue.Object(walk);
        }
        return walk.Next(out item);
    }

    /// <summary>A loop or a With is done with what it kept.</summary>
    void Release(ref VbaValue slot)
    {
        var held = slot;
        slot = default;
        if (held.o is Walk walk)
            walk.End();
        else if (machine.Counts)
            machine.Drop(held);
    }

    // ---- Events

    /// <summary>The variable, declared WithEvents, takes another object: it listens to that from now on.</summary>
    void Listen(VbaInstance? owner, ProgramModule module, int variable, in VbaValue value)
    {
        ref var place = ref (module.IsClass ? (owner ?? InstanceOf(stack.Slots[frames[count - 1].Base + Me])).Fields : module.Values)[variable];
        var symbol = module.Variables[variable];
        machine.StopListening(place.o as VbaObject, symbol, owner);
        if (machine.Counts)
            machine.Replace(ref place, value);
        else
            place = value;
        machine.Listen(value.o as VbaObject, symbol, owner);
    }

    /// <summary>Calls the next procedure that handles an event the object raises; false when all have had it.</summary>
    bool NextHandler(EventSymbol raised, ref VbaValue counter, int first, int given)
    {
        var source = stack.Slots[frames[count - 1].Base + Me].o as VbaInstance;
        var listeners = source == null ? null : machine.ListenersOf(source);
        while (listeners != null && counter.bits < listeners.Count)
        {
            var (variable, owner) = listeners[(int)counter.bits++];
            if (variable.Handlers?.GetValueOrDefault(raised.Name) is not { } procedure)
                continue;
            if (procedure.Parameters.Length != given)
                throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
            var start = first + given;
            stack.Ensure(start + First + given);
            stack.Slots[start + Me] = VbaValue.Object(owner);
            stack.Slots.AsSpan(first, given).CopyTo(stack.Slots.AsSpan(start + First));
            frames[count - 1].Pc--;
            Enter(procedure, start, -2);
            frames[count - 1].IsEvent = true;
            return true;
        }
        return false;
    }

    // ---- Objects nobody holds

    /// <summary>
    /// Ends the objects the last statement of this procedure let go, as long as no expression that waits for a procedure works with them. True where
    /// a Class_Terminate was entered: the instruction comes here again behind it.
    /// </summary>
    bool Sweep()
    {
        while (frames[count - 1].LetGo?.Next(this) is { } gone)
        {
            if (gone is VbaInstance { IsTerminated: false } made)
            {
                made.IsTerminated = true;
                machine.AddCandidate(made);
                if (made.Class.Terminate is { } terminate)
                {
                    // The object is held while its procedure runs. An error there is not for the one that let it go: it ends the run.
                    EnterAbove(terminate, made, -2);
                    frames[count - 1].IsEvent = true;
                    return true;
                }
                continue;
            }
            gone.Released(machine);
        }
        return false;
    }

    /// <summary>Whether an expression in one of the procedures works with an object: it is in none of their variables.</summary>
    public bool Uses(VbaObject wanted)
    {
        foreach (var run in machine.Active)
        {
            for (var i = 0; i < run.count; i++)
            {
                ref var frame = ref run.frames[i];
                var end = i + 1 < run.count ? run.frames[i + 1].Base + First : run != this ? frame.Base + frame.Procedure.FrameSize : frame.Base;
                if (i == 0 && ReferenceEquals(run.stack.Slots[frame.Base + Me].o, wanted))
                    return true;
                for (var slot = frame.Base + frame.Procedure.FirstTemp; slot < end; slot++)
                {
                    if (Holds(run.stack.Slots[slot], wanted))
                        return true;
                }
            }
        }
        return false;

        static bool Holds(in VbaValue value, VbaObject wanted)
        {
            switch (value.kind)
            {
                case VbaKind.Object:
                    return ReferenceEquals(value.o, wanted);
                case VbaKind.Array when ((VbaArray)value.o!).type.Kind is VbaKind.Object or VbaKind.Variant:
                    var array = (VbaArray)value.o;
                    for (var i = 0; i < array.Length; i++)
                    {
                        if (Holds(array.Get(i), wanted))
                            return true;
                    }
                    return false;
                default:
                    return false;
            }
        }
    }
}

/// <summary>An object of a library that keeps objects of the program and says so: the machine counts what it holds.</summary>
interface ICountsObjects;
