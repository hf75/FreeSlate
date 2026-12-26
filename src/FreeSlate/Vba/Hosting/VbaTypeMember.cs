using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

/// <summary>What can be done with a member.</summary>
[Flags]
public enum VbaMemberKinds : byte
{
    None,

    /// <summary>A property that can be read.</summary>
    Get = 1,

    /// <summary>A property that takes a value ("a.b = 5").</summary>
    Let = 2,

    /// <summary>A property that takes an object ("Set a.b = c").</summary>
    Set = 4,

    Method = 8,
    Event = 16,
}

/// <summary>How far a host does what a member does in the program whose library it belongs to.</summary>
public enum VbaSupport : byte
{
    /// <summary>It does it.</summary>
    Works,

    /// <summary>
    /// There is nothing here it could act on, a printer or the program's window: it answers as that program does, keeps what it is given, and
    /// nothing else happens.
    /// </summary>
    Harmless,

    /// <summary>The host does not do it: a program that comes to it gets error 445.</summary>
    Refused,

    /// <summary>The same, and nobody described it: it is known by the listing of its library alone (<see cref="VbaLibrary.Declares"/>).</summary>
    Missing,
}

/// <summary>A parameter of a member or a procedure.</summary>
public sealed class VbaParameter
{
    internal VbaParameter(string name, DataType type) => (Name, Type) = (name, type);

    public string Name { get; }

    /// <summary>The name of its type as declared: "Variant", "Long", "Range", an enumeration's name.</summary>
    public string TypeName => typeName ?? Type.Name;

    public bool IsOptional { get; internal init; }

    /// <summary>Whether what the procedure does to it reaches the caller's variable.</summary>
    public bool IsByRef { get; internal init; }

    /// <summary>Whether it takes all further arguments.</summary>
    public bool IsParamArray { get; internal init; }

    /// <summary>What it is where it is left out; Missing where nothing is said.</summary>
    public VbaValue Default { get; internal set; } = VbaValue.Missing;

    internal DataType Type { get; }

    internal string? typeName;

    /// <summary>Declared "As Any": it takes whatever it is given as it is, an object too where a function of a library would see its value.</summary>
    internal bool IsAny => typeName == "Any";

    /// <summary>What a procedure's parameter is given where the argument is left out: the default, or the empty value of its type.</summary>
    internal VbaValue Omitted => !Default.IsMissing || Type.IsVariant ? Default : Type.Initial;

    /// <summary>
    /// Whether two declarations ask for the same: as many parameters, of the same types, by reference or not. The procedures of a property have the names in common too; one may have
    /// optional ones where the other has not. What handles an event or implements an interface has the same optional ones, with the same values.
    /// </summary>
    internal static bool AreSame(IReadOnlyList<VbaParameter> some, IReadOnlyList<VbaParameter> others, bool withNames = false, bool withDefaults = false)
    {
        if (some.Count != others.Count)
            return false;
        for (var i = 0; i < some.Count; i++)
        {
            var (one, other) = (some[i], others[i]);
            if (one.IsByRef != other.IsByRef || one.IsParamArray != other.IsParamArray || !IsSame(one.Type, other.Type) || withNames && !one.Name.Equals(other.Name, StringComparison.OrdinalIgnoreCase))
                return false;
            if (withDefaults && (one.IsOptional != other.IsOptional || one.Default.kind != other.Default.kind || one.Default.ToString() != other.Default.ToString()))
                return false;
        }
        return true;
    }

    /// <summary>Whether two types are one; an enumeration is a Long.</summary>
    internal static bool IsSame(DataType one, DataType other) => one.Equals(other);

    /// <summary>As a signature shows it: "[Length As Long = 5]".</summary>
    public override string ToString()
    {
        var text = (IsParamArray ? "ParamArray " : "") + Name + (Type.IsArray ? "()" : "") + " As " + (Type.IsArray ? Type.Element!.Name : TypeName) + (Default.IsMissing ? "" : " = " + Default);
        return IsOptional ? "[" + text + "]" : text;
    }
}

/// <summary>
/// A member of an object's type: a property, a method or an event, with its parameters. What a program's member list
/// shows and by what a machine calls it.
/// </summary>
public sealed class VbaTypeMember
{
    readonly string signature;
    (VbaParameter[] Parameters, DataType Result, string ResultName)? parsed;

    internal VbaTypeMember(VbaType type, string signature, string? description)
    {
        (DeclaringType, this.signature, Description) = (type, signature, description ?? "");
        var end = signature.AsSpan().IndexOfAny('(', ' ');
        Name = end < 0 ? signature : signature[..end];
    }

    /// <summary>The type that has it.</summary>
    public VbaType DeclaringType { get; }

    public string Name { get; }

    /// <summary>What can be done with it.</summary>
    public VbaMemberKinds Kinds { get; internal set; }

    /// <summary>A line that says what it is, "" for none.</summary>
    public string Description { get; }

    /// <summary>Whether lists of members leave it out: it is there for old programs.</summary>
    public bool IsHidden { get; internal set; }

    /// <summary>Whether the host does it; a program that comes to one it does not do gets error 445.</summary>
    public bool IsSupported => Support < VbaSupport.Refused;

    /// <summary>How far the host does it.</summary>
    public VbaSupport Support { get; internal set; }

    /// <summary>Whether the property is given an object itself and not what it is worth: "s.XValues = Range(...)" has a series show the cells.</summary>
    public bool TakesObjects { get; internal set; }

    /// <summary>Whether it is a method in the library, whatever it is described as here, as Item of many collections: CallByName does not find it as a property.</summary>
    internal bool IsOnlyMethod { get; set; }

    /// <summary>What can be done with it in the program whose library it is and not here: a property that can only be read here.</summary>
    public VbaMemberKinds Lacking { get; internal set; }

    /// <summary>The parameters; of a property the one for the value it is given is not among them.</summary>
    public IReadOnlyList<VbaParameter> Parameters => Read().Parameters;

    /// <summary>The name of the type of what it gives; "" for a method that gives nothing.</summary>
    public string ResultType => Read().ResultName;

    /// <summary>The signature: "Address([RowAbsolute As Variant]) As String".</summary>
    public override string ToString()
    {
        var parameters = Parameters.Count == 0 ? "" : "(" + string.Join(", ", Parameters) + ")";
        return Name + parameters + (ResultType == "" ? "" : " As " + ResultType);
    }

    internal VbaParameter[] ParameterList => Read().Parameters;

    internal DataType Result => Read().Result;

    internal bool GivesNothing => (Kinds & VbaMemberKinds.Get) == 0 && Result.Kind == VbaKind.Empty;

    /// <summary>What calls it, by what is wanted; null where it cannot be done.</summary>
    internal MemberCall? get, let, set, method;

    internal MemberCall? Find(VbaMemberKinds kinds) =>
        ((kinds & VbaMemberKinds.Get) != 0 ? get : null) ?? ((kinds & VbaMemberKinds.Method) != 0 ? method : null) ?? ((kinds & VbaMemberKinds.Set) != 0 ? set : null) ?? ((kinds & VbaMemberKinds.Let) != 0 ? let : null);

    (VbaParameter[] Parameters, DataType Result, string ResultName) Read() => parsed ??= Signature.Read(signature, DeclaringType, method == null || method.GivesValue, IsSupported);

    /// <summary>Checks and converts arguments given in order and calls the member at once.</summary>
    internal VbaValue Call(VbaObject? target, VbaMachine? machine, VbaMemberKinds kinds, ReadOnlySpan<VbaValue> given)
    {
        var call = Find(kinds) ?? throw VbaErrors.Raise((kinds & VbaMemberKinds.Get) == 0 ? VbaErrors.CannotSetProperty : VbaErrors.CannotReadProperty);
        var hasValue = (kinds & (VbaMemberKinds.Let | VbaMemberKinds.Set)) != 0;
        var arguments = Arrange(hasValue ? given[..^1] : given, hasValue ? 1 : 0);
        if (hasValue)
            arguments[^1] = given[^1];
        target?.Reach(this);
        if (!call.Invoke(target, new VbaArguments(machine, arguments, 0, arguments.Length), out var result, out var waiting))
            result = waiting.IsCompleted ? waiting.GetAwaiter().GetResult() : throw new InvalidOperationException($"The member {Name} waits: a program has to call it.");
        return result;
    }

    /// <summary>Arguments in the order of the parameters, converted to their types, those left out with their values.</summary>
    internal VbaValue[] Arrange(ReadOnlySpan<VbaValue> given, int more = 0)
    {
        var parameters = ParameterList;
        var open = parameters.Length > 0 && parameters[^1].IsParamArray;
        if (given.Length > parameters.Length && !open)
            throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
        var arranged = new VbaValue[Math.Max(given.Length, open ? parameters.Length - 1 : parameters.Length) + more];
        for (var i = 0; i < arranged.Length - more; i++)
        {
            var parameter = i < parameters.Length ? parameters[i] : parameters[^1];
            arranged[i] = i < given.Length && !given[i].IsMissing ? Fit(given[i], parameter) : i >= parameters.Length || parameter.IsParamArray || parameter.IsOptional ? parameter.Default : throw VbaErrors.Raise(VbaErrors.ArgumentNotOptional);
        }
        return arranged;
    }

    /// <summary>An argument as its parameter wants it.</summary>
    internal static VbaValue Fit(in VbaValue value, VbaParameter parameter)
    {
        var type = parameter.Type;
        if (parameter.IsParamArray || type.IsVariant || value.kind == type.Kind && !type.IsObject || value.kind == VbaKind.Reference)
            return value;
        if (type.IsObject)
            return VbaType.Fits(value, type) ? value : throw VbaErrors.Mismatch();
        return VbaRegion.Current.Convert(value, type.Kind);
    }
}

/// <summary>How a member is called: one class for each form a description can give it.</summary>
abstract class MemberCall
{
    /// <summary>Calls it; false where it has to wait for its result.</summary>
    public abstract bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting);

    public virtual bool GivesValue => true;

    protected static bool Await(ValueTask<VbaValue> task, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        if (task.IsCompleted)
        {
            (result, waiting) = (task.GetAwaiter().GetResult(), default);
            return true;
        }
        (result, waiting) = (default, task);
        return false;
    }

    protected static bool Await(ValueTask task, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        if (task.IsCompleted)
        {
            task.GetAwaiter().GetResult();
            (result, waiting) = (default, default);
            return true;
        }
        (result, waiting) = (default, Finish(task));
        return false;

        static async ValueTask<VbaValue> Finish(ValueTask task)
        {
            await task;
            return default;
        }
    }
}

/// <summary>A member that is only named: the error tells which, and why where there is a reason.</summary>
sealed class UnsupportedCall(VbaTypeMember member, string? reason) : MemberCall
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) =>
        throw new VbaException(VbaErrors.NoSuchAction, $"{VbaErrors.Text(VbaErrors.NoSuchAction)}: {member.DeclaringType.Name}.{member.Name} {reason ?? "is not done here"}.");
}

/// <summary>A member that raises one error, as it does in the program whose library it is.</summary>
sealed class FailingCall(Func<VbaException> error) : MemberCall
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) => throw error();
}

sealed class GetCall<T>(Func<T, VbaValue> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        waiting = default;
        result = call((T)(object)target!);
        return true;
    }
}

sealed class FunctionCall<T>(Func<T, VbaArguments, VbaValue> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        waiting = default;
        result = call((T)(object)target!, arguments);
        return true;
    }
}

sealed class AsyncCall<T>(Func<T, VbaArguments, ValueTask<VbaValue>> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) => Await(call((T)(object)target!, arguments), out result, out waiting);
}

sealed class SubCall<T>(Action<T> call) : MemberCall where T : class
{
    public override bool GivesValue => false;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        (result, waiting) = (default, default);
        call((T)(object)target!);
        return true;
    }
}

sealed class SubArgumentsCall<T>(Action<T, VbaArguments> call) : MemberCall where T : class
{
    public override bool GivesValue => false;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        (result, waiting) = (default, default);
        call((T)(object)target!, arguments);
        return true;
    }
}

sealed class AsyncSubCall<T>(Func<T, VbaArguments, ValueTask> call) : MemberCall where T : class
{
    public override bool GivesValue => false;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) => Await(call((T)(object)target!, arguments), out result, out waiting);
}

/// <summary>A property that takes a value: the last of the arguments.</summary>
sealed class LetCall<T>(Action<T, VbaValue> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        (result, waiting) = (default, default);
        call((T)(object)target!, arguments[arguments.Count - 1]);
        return true;
    }
}

sealed class LetArgumentsCall<T>(Action<T, VbaArguments, VbaValue> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        (result, waiting) = (default, default);
        call((T)(object)target!, arguments.Without(1), arguments[arguments.Count - 1]);
        return true;
    }
}

sealed class AsyncLetCall<T>(Func<T, VbaArguments, VbaValue, ValueTask> call) : MemberCall where T : class
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) =>
        Await(call((T)(object)target!, arguments.Without(1), arguments[arguments.Count - 1]), out result, out waiting);
}

/// <summary>A function of a library's module: there is no object.</summary>
/// <summary>A call after which something follows, as an event of the object.</summary>
sealed class FollowedCall<T>(MemberCall call, Func<T, ValueTask> then) : MemberCall where T : class
{
    public override bool GivesValue => call.GivesValue;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        var isDone = call.Invoke(target, arguments, out result, out waiting);
        return Await(Follow((T)(object)target!, isDone ? new(result) : waiting), out result, out waiting);
    }

    async ValueTask<VbaValue> Follow(T target, ValueTask<VbaValue> called)
    {
        var result = await called;
        await then(target);
        return result;
    }
}

sealed class ModuleCall(Func<VbaArguments, VbaValue> call) : MemberCall
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        waiting = default;
        result = call(arguments);
        return true;
    }
}

sealed class ModuleSubCall(Action<VbaArguments> call) : MemberCall
{
    public override bool GivesValue => false;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting)
    {
        (result, waiting) = (default, default);
        call(arguments);
        return true;
    }
}

sealed class AsyncModuleCall(Func<VbaArguments, ValueTask<VbaValue>> call) : MemberCall
{
    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) => Await(call(arguments), out result, out waiting);
}

sealed class AsyncModuleSubCall(Func<VbaArguments, ValueTask> call) : MemberCall
{
    public override bool GivesValue => false;

    public override bool Invoke(VbaObject? target, in VbaArguments arguments, out VbaValue result, out ValueTask<VbaValue> waiting) => Await(call(arguments), out result, out waiting);
}
