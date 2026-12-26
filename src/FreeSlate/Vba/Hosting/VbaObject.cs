namespace FreeSlate.Vba;

/// <summary>
/// An object of the host that programs in VBA work with: a range, a chart, a dialog's button. A class derived from it wraps what it
/// stands for and has a description of its members, its <see cref="VbaType"/>, by which programs find them:
/// <code>
/// sealed class TankObject(Tank tank) : VbaObject
/// {
///     public static readonly VbaType Described = VbaType.Of&lt;TankObject&gt;("Tank", t =>
///     {
///         t.Get("Capacity As Double", o => o.Tank.Capacity);
///         t.Property("Level As Double", o => o.Tank.Level, (o, value) => o.Tank.Level = value);
///         t.Set("Neighbor As Tank", (o, value) => o.Tank.Neighbor = value.As&lt;TankObject&gt;()?.Tank);
///         t.Get("Valves([Index])", (o, a) => a.Has(0) ? new ValveObject(o.Tank, a[0]) : new ValvesObject(o.Tank));
///         t.Method("Fill(Amount As Double, [FromTop As Boolean = False]) As Boolean", (o, a) => o.Tank.Fill(a[0], a[1]));
///         t.Method("Drain", o => o.Tank.Drain());
///         t.Event("Overflow(ByVal Amount As Double, ByRef Cancel As Boolean)");
///         t.Default("Level");
///         t.Each(o => o.Tank.Valves.Select((_, i) => new ValveObject(o.Tank, i)));
///         t.Unsupported("Paint([Color As XlRgbColor]) As Variant");
///     });
///
///     public Tank Tank => tank;
///     public override VbaType Type => Described;
///     public override object Identity => tank;
/// }
/// </code>
/// <para>
/// A signature is written as in VBA, optional parameters in brackets. What has no type is a Variant. Arguments come in the order of the signature,
/// converted to the types it names, with the values of the signature where they were left out; one without such a value is
/// missing (<see cref="VbaArguments.Has"/>). A type may be of the same <see cref="VbaLibrary"/>, of one it uses, or an enumeration, which is a Long;
/// <see cref="VbaLibrary.Check"/> tells of names nobody knows.
/// </para>
/// <para>
/// Numbers, texts, truth values, dates, objects and arrays become a <see cref="VbaValue"/> by themselves, null of a bool?, int? or double? becomes Null; a
/// value becomes a number, a text or a truth value of C# where one is needed, and <see cref="VbaValue.As"/> gives an object. Where one side of "a ? b : c" is a
/// value and the other a number, the number needs "(VbaValue)" before it.
/// </para>
/// <para>
/// A property that takes no arguments and gives an object passes them on: with "Cells As Range" programs write "Cells(1, 2) = 3", which is what the
/// default member of the range does with 1, 2 and 3. So a default member is as a rule a property with optional parameters: without them it is the
/// value of the object.
/// </para>
/// <para>
/// A member that has to wait (for the user, for a file from the net, for the procedures of an event) is an async lambda: "async (o, a) => { await
/// a.Machine.RaiseAsync(sheet, "Change", range); return true; }". The program stands still meanwhile and the thread is free. To raise an error in the program
/// throw a <see cref="VbaException"/>; what C# throws when an operation is refused (InvalidOperationException) is error 1004 with its text.
/// </para>
/// <para>
/// Objects are made as they are asked for, and there may be several for one thing: then <see cref="Identity"/> says what they
/// stand for, so that Is and events take them for one. Members that many types have (Application, Parent) are described once, for a class all of
/// them derive from, and taken over with <see cref="VbaTypeBuilder{T}.Inherits"/>.
/// </para>
/// </summary>
public abstract class VbaObject
{
    /// <summary>The members of the object: the same description for all objects of a class.</summary>
    public abstract VbaType Type { get; }

    /// <summary>What TypeName says: the name of its type.</summary>
    public virtual string TypeName => Type.Name;

    /// <summary>
    /// What the object stands for. Two objects with equal identities are one to a program ("a Is b"), and events of the one are
    /// events of the other. The object itself where a class says nothing else.
    /// </summary>
    public virtual object Identity => this;

    /// <summary>How many variables hold the object; counted only in programs where someone wants to know when it is none.</summary>
    internal int references;

    /// <summary>Whether it stands in the machine's list of those that may be over.</summary>
    internal bool isCandidate;

    /// <summary>The last variable that held it is gone.</summary>
    internal virtual void Released(VbaMachine machine)
    {
    }

    /// <summary>
    /// Gets a property of the object or calls a method of it by name, as a program without a declared type does.
    /// </summary>
    /// <exception cref="VbaException">There is none of the name (438), or what the member raises.</exception>
    public VbaValue Call(string member, params ReadOnlySpan<VbaValue> arguments) => Type.Need(member, VbaMemberKinds.Method | VbaMemberKinds.Get).Call(this, null, VbaMemberKinds.Method | VbaMemberKinds.Get, arguments);

    /// <summary>Gives a property of the object a value, by name; the arguments stand before it ("r.Value(xlRangeValueDefault) = 5").</summary>
    /// <exception cref="VbaException">There is none of the name (438), it can only be read (383), or what the member raises.</exception>
    public void Let(string member, VbaValue value, params ReadOnlySpan<VbaValue> arguments) => Type.Need(member, VbaMemberKinds.Let | VbaMemberKinds.Set).Call(this, null, VbaMemberKinds.Let | VbaMemberKinds.Set, [.. arguments, value]);

    /// <summary>Whether it has a default member.</summary>
    internal virtual bool HasDefault => Type.Default is { } member && !Array.Exists(member.ParameterList, static p => !p.IsOptional && !p.IsParamArray);

    /// <summary>Called before a member of the object is: one that stands for something that is not there raises its error here.</summary>
    internal virtual void Reach(VbaTypeMember member)
    {
    }

    /// <summary>What an object holds under a name of its own, which its type does not know: a page of a multipage, a control a program added to a dialog.</summary>
    internal virtual VbaObject? Inside(string name) => null;

    /// <summary>What the object is worth where a value is needed: what its default member gives.</summary>
    /// <exception cref="VbaException">Error 438: it has no default member.</exception>
    internal virtual VbaValue GetDefault() => (Type.Default ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember)).Call(this, null, VbaMemberKinds.Method | VbaMemberKinds.Get, []);

    public override string ToString() => TypeName;
}
