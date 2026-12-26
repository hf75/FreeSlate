using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;

namespace FreeSlate.Vba;

/// <summary>A class of objects as declarations name it: one of a library, or a class module of the program.</summary>
interface IObjectType
{
    string Name { get; }

    DataType? DataType { get; set; }
}

/// <summary>
/// The description of a type of objects: its name and its members, each with its signature and what C# does for it (see
/// <see cref="VbaObject"/> for how one is written). It is made when it is first needed, once for all programs, and does not change;
/// signatures are read when their member is.
/// </summary>
public sealed class VbaType : IObjectType
{
    readonly Action<VbaType> describe;
    readonly Dictionary<string, VbaTypeMember> byName = new(StringComparer.OrdinalIgnoreCase);
    readonly List<VbaTypeMember> members = [];
    readonly Lock reading = new();
    volatile bool described;

    internal VbaType(string name, Action<VbaType> describe, bool isModule = false) => (Name, this.describe, IsModule) = (name, describe, isModule);

    /// <summary>
    /// The description of a class of objects. The name is the one programs declare variables with; <paramref name="describe"/>
    /// names the members.
    /// </summary>
    public static VbaType Of<T>(string name, Action<VbaTypeBuilder<T>> describe) where T : class
    {
        ArgumentNullException.ThrowIfNull(describe);
        return new VbaType(name, type => describe(new VbaTypeBuilder<T>(type)));
    }

    /// <summary>
    /// The description of a module of functions a library has, like Strings in VBA: programs call them without an object.
    /// </summary>
    public static VbaType Module(string name, Action<VbaModuleBuilder> describe)
    {
        ArgumentNullException.ThrowIfNull(describe);
        return new VbaType(name, type => describe(new VbaModuleBuilder(type)), isModule: true);
    }

    /// <summary>The constants of a module.</summary>
    internal List<(string Name, VbaValue Value)> Constants { get; } = [];

    /// <summary>The name declarations use: "Range".</summary>
    public string Name { get; }

    /// <summary>The library it belongs to; null before it was added to one.</summary>
    public VbaLibrary? Library { get; internal set; }

    /// <summary>Whether it is a module of functions, no class.</summary>
    public bool IsModule { get; }

    /// <summary>The members, those of the types it inherits from included, in the order of the description.</summary>
    public IReadOnlyList<VbaTypeMember> Members
    {
        get
        {
            Describe();
            return members;
        }
    }

    /// <summary>The member of a name (case does not count); null where there is none.</summary>
    public VbaTypeMember? Find(string name)
    {
        Describe();
        return byName.GetValueOrDefault(name);
    }

    /// <summary>The value of a module's constant.</summary>
    internal bool FindConstant(string name, out VbaValue value)
    {
        Describe();
        foreach (var (known, there) in Constants)
        {
            if (known.Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                value = there;
                return true;
            }
        }
        value = default;
        return false;
    }

    /// <summary>The member meant where an object stands for a value, or has arguments of its own: "a = r", "r(1)".</summary>
    public VbaTypeMember? Default
    {
        get
        {
            Describe();
            return defaultMember;
        }
    }

    /// <summary>Whether programs can make objects of it with New.</summary>
    public bool IsCreatable
    {
        get
        {
            Describe();
            return create != null;
        }
    }

    /// <summary>Whether an object of this type is one of another type too: the same, or one it inherits from.</summary>
    public bool Is(VbaType other)
    {
        if (ReferenceEquals(this, other))
            return true;
        Describe();
        return inherited.Exists(t => t.Is(other)) || standsFor?.Contains(other) == true;
    }

    /// <summary>What the procedures of a document's module that handle its events are called before the underscore: "Worksheet" in Worksheet_Change.</summary>
    public string EventName
    {
        get
        {
            Describe();
            return eventName ?? Name;
        }
    }

    /// <summary>
    /// Whether objects may have members the description does not name: a program that calls one compiles, and it is looked up when the program
    /// runs (error 438 where there is none), as with a variable declared as Object.
    /// </summary>
    public bool IsExtensible
    {
        get
        {
            Describe();
            return extensible;
        }
    }

    internal bool extensible;

    /// <summary>What was said of members only the listing of the library describes: why they are not done, or null for an event that is raised.</summary>
    internal Dictionary<string, (VbaSupport Support, string? Reason)>? told;

    /// <summary>Members of the listing that raise the error the program itself raises, by their names.</summary>
    internal Dictionary<string, Func<VbaException>>? failing;

    /// <summary>Why nothing is done of what the listing names besides; null where nothing was said of that.</summary>
    internal string? rest;

    internal VbaTypeMember? defaultMember;
    internal string? eventName;
    internal Func<VbaMachine?, VbaObject>? create;
    internal Func<object, IEnumerable<VbaValue>>? enumerate;
    internal Func<object, string, VbaMachine?, VbaValue>? evaluate;
    internal readonly List<VbaType> inherited = [];

    /// <summary>Other types a program takes its objects for (TypeOf, Set), though they have none of their members from there.</summary>
    internal List<VbaType>? standsFor;

    /// <summary>
    /// Further descriptions with this name: objects of several classes that are one type to programs, as the Font of cells and that of a title. Variables of the type take them all,
    /// and what a program calls by this description is called by that of the object at hand (<see cref="Own"/>).
    /// </summary>
    internal List<VbaType>? others;

    /// <summary>This description and the others of its name.</summary>
    internal IEnumerable<VbaType> All => others == null ? [this] : [this, .. others];

    /// <summary>The member of an object that a program means by a member of its type: the same, or that of the description the object has.</summary>
    internal static VbaTypeMember Own(VbaTypeMember member, VbaObject? target) =>
        member.DeclaringType.others == null || target?.Type is not { } type || ReferenceEquals(type, member.DeclaringType) ? member
        : type.Find(member.Name) ?? (member.DeclaringType.others.Contains(type) ? throw VbaErrors.Raise(438) : member);

    DataType? IObjectType.DataType { get; set; }

    internal bool CanEnumerate
    {
        get
        {
            Describe();
            return enumerate != null;
        }
    }

    internal Func<object, string, VbaMachine?, VbaValue>? Evaluate
    {
        get
        {
            Describe();
            return evaluate;
        }
    }

    internal void Describe()
    {
        if (described)
            return;
        // The library reads its listing before the type takes its own lock: neither ever waits for the other.
        Library?.Describe();
        lock (reading)
        {
            if (described)
                return;
            describe(this);
            // What For Each goes over is there for a class of the program's too, which gives it as its own: "Set NewEnum = kept.[_NewEnum]".
            if (enumerate != null && !byName.ContainsKey("_NewEnum"))
            {
                var member = Add("_NewEnum As Object", null, VbaMemberKinds.Get);
                (member.IsHidden, member.get) = (true, new GetCall<VbaObject>(o => new ItemWalk(o.Type.enumerate!(o).GetEnumerator())));
            }
            Library?.Complete(this);
            described = true;
        }
    }

    /// <summary>Whether its description was read already.</summary>
    internal bool IsDescribed => described;

    /// <summary>The type was described before its library was: what the library names besides is added now.</summary>
    internal void Complete()
    {
        lock (reading)
            Library?.Complete(this);
    }

    /// <summary>
    /// Takes a member from the listing of the library: one nobody described is there by name alone, and one that was described learns what
    /// else can be done with it in the program whose library it is.
    /// </summary>
    internal void Declare(string signature, VbaMemberKinds kinds, bool isHidden, bool isDefault)
    {
        var end = signature.AsSpan().IndexOfAny('(', ' ');
        var name = end < 0 ? signature : signature[..end];
        if (kinds == VbaMemberKinds.Event)
        {
            if (Events.Exists(e => e.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return;
            Events.Add(new VbaTypeMember(this, signature, null) { Kinds = kinds, IsHidden = isHidden, Support = told?.TryGetValue(name, out var raised) == true ? raised.Support : rest != null ? VbaSupport.Refused : VbaSupport.Missing });
            return;
        }
        const VbaMemberKinds Reading = VbaMemberKinds.Get | VbaMemberKinds.Method, Writing = VbaMemberKinds.Let | VbaMemberKinds.Set;
        if (byName.TryGetValue(name, out var there))
        {
            if (there.DeclaringType != this)
                return;
            there.IsHidden |= isHidden;
            there.IsOnlyMethod = kinds == VbaMemberKinds.Method;
            var lacking = ((there.Kinds & Reading) == 0 ? kinds & Reading : 0) | ((there.Kinds & Writing) == 0 ? kinds & Writing : 0);
            if (lacking == 0)
                return;
            var refusal = new UnsupportedCall(there, (lacking & Writing) != 0 ? "cannot be set here" : "cannot be read here");
            there.Lacking = lacking;
            there.Kinds |= lacking;
            if ((lacking & VbaMemberKinds.Get) != 0)
                there.get = refusal;
            if ((lacking & VbaMemberKinds.Method) != 0)
                there.method = refusal;
            if ((lacking & VbaMemberKinds.Let) != 0)
                there.let = refusal;
            if ((lacking & VbaMemberKinds.Set) != 0)
                there.set = refusal;
            return;
        }
        var member = Add(signature, null, kinds);
        if (failing?.TryGetValue(name, out var error) == true)
        {
            (member.IsHidden, member.Support) = (isHidden, VbaSupport.Works);
            Refuse(member, new FailingCall(error));
            return;
        }
        var (support, reason) = told?.TryGetValue(name, out var known) == true ? known : (rest != null ? VbaSupport.Refused : VbaSupport.Missing, rest);
        (member.IsHidden, member.Support) = (isHidden, support);
        Refuse(member, reason);
        if (isDefault)
            defaultMember ??= member;
    }

    /// <summary>A member that is only named raises error 445, whatever is done with it.</summary>
    internal static void Refuse(VbaTypeMember member, string? reason) => Refuse(member, new UnsupportedCall(member, reason));

    static void Refuse(VbaTypeMember member, MemberCall refusal)
    {
        if ((member.Kinds & VbaMemberKinds.Get) != 0)
            member.get = refusal;
        if ((member.Kinds & VbaMemberKinds.Let) != 0)
            member.let = refusal;
        if ((member.Kinds & VbaMemberKinds.Set) != 0)
            member.set = refusal;
        if ((member.Kinds & VbaMemberKinds.Method) != 0)
            member.method = refusal;
    }

    internal VbaTypeMember Add(string signature, string? description, VbaMemberKinds kinds)
    {
        var member = new VbaTypeMember(this, signature, description);
        if (byName.TryGetValue(member.Name, out var there) && there.DeclaringType == this)
        {
            // A property described in two parts: "Get" and later "Let".
            there.Kinds |= kinds;
            return there;
        }
        member.Kinds = kinds;
        if (there != null)
            members[members.IndexOf(there)] = member;
        else
            members.Add(member);
        byName[member.Name] = member;
        return member;
    }

    /// <summary>A member described already, while the description runs.</summary>
    internal VbaTypeMember? Known(string name) => byName.GetValueOrDefault(name);

    /// <summary>The events, which are no members a program calls.</summary>
    internal List<VbaTypeMember> Events { get; } = [];

    /// <summary>The events its objects raise, those of the types it inherits from included.</summary>
    public IReadOnlyList<VbaTypeMember> RaisedEvents
    {
        get
        {
            Describe();
            return Events;
        }
    }

    internal VbaTypeMember? FindEvent(string name)
    {
        Describe();
        return Events.Find(e => e.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
    }

    internal void Inherit(VbaType other)
    {
        inherited.Add(other);
        foreach (var member in other.Members)
        {
            if (byName.TryAdd(member.Name, member))
                members.Add(member);
        }
        Events.AddRange(other.RaisedEvents.Where(e => !Events.Exists(mine => mine.Name.Equals(e.Name, StringComparison.OrdinalIgnoreCase))));
        (defaultMember, enumerate, evaluate) = (defaultMember ?? other.defaultMember, enumerate ?? other.enumerate, evaluate ?? other.evaluate);
    }

    internal VbaTypeMember Need(string name, VbaMemberKinds kinds)
    {
        var member = Find(name);
        return member == null || (member.Kinds & (VbaMemberKinds.Get | VbaMemberKinds.Let | VbaMemberKinds.Set | VbaMemberKinds.Method)) == 0 ? throw VbaErrors.Raise(VbaErrors.NoSuchMember) : member;
    }

    /// <summary>Whether a value can be given to a variable declared as an object: Nothing always, else one of the class.</summary>
    internal static bool Fits(in VbaValue value, DataType type)
    {
        if (value.kind != VbaKind.Object)
            return false;
        if (value.o == null || type.Class == null)
            return true;
        return type.Class is VbaType host ? ((VbaObject)value.o).Type.Is(host) || value.o is VbaInstance instance && instance.Implements(host) : value.o is VbaInstance made && made.Is(type.Class);
    }

    public override string ToString() => Library == null ? Name : Library.Name + "." + Name;
}

/// <summary>
/// Takes the members of a type, one line each. <typeparamref name="T"/> is the class of C# whose objects have them. Where a lambda would fit several of
/// the methods here, the one that gives a value goes before the one that waits, and that before the one that gives nothing.
/// </summary>
[SuppressMessage("Naming", "CA1716", Justification = "The words of VBA.")]
public sealed class VbaTypeBuilder<T> where T : class
{
    readonly VbaType type;

    internal VbaTypeBuilder(VbaType type) => this.type = type;

    /// <summary>A property that can be read: "Count As Long".</summary>
    public void Get(string signature, Func<T, VbaValue> get, string? description = null) => type.Add(signature, description, VbaMemberKinds.Get).get = new GetCall<T>(get);

    /// <summary>A property that can be read, with parameters: "Item(Index)".</summary>
    [OverloadResolutionPriority(2)]
    public void Get(string signature, Func<T, VbaArguments, VbaValue> get, string? description = null) => type.Add(signature, description, VbaMemberKinds.Get).get = new FunctionCall<T>(get);

    /// <summary>A property the program may have to wait for.</summary>
    [OverloadResolutionPriority(1)]
    public void Get(string signature, Func<T, VbaArguments, ValueTask<VbaValue>> get, string? description = null) => type.Add(signature, description, VbaMemberKinds.Get).get = new AsyncCall<T>(get);

    /// <summary>A property that can be read and given a value: "Name As String".</summary>
    public void Property(string signature, Func<T, VbaValue> get, Action<T, VbaValue> let, string? description = null)
    {
        Get(signature, get, description);
        Let(signature, let);
    }

    /// <summary>A property with parameters that can be read and given a value: "Value([Type])".</summary>
    public void Property(string signature, Func<T, VbaArguments, VbaValue> get, Action<T, VbaArguments, VbaValue> let, string? description = null)
    {
        Get(signature, get, description);
        Let(signature, let);
    }

    /// <summary>A property whose change the program may have to wait for: procedures of events run on it.</summary>
    [OverloadResolutionPriority(1)]
    public void Property(string signature, Func<T, VbaValue> get, Func<T, VbaValue, ValueTask> let, string? description = null)
    {
        Get(signature, get, description);
        Let(signature, (o, _, value) => let(o, value));
    }

    /// <summary>The same with parameters.</summary>
    [OverloadResolutionPriority(1)]
    public void Property(string signature, Func<T, VbaArguments, VbaValue> get, Func<T, VbaArguments, VbaValue, ValueTask> let, string? description = null)
    {
        Get(signature, get, description);
        Let(signature, let);
    }

    /// <summary>
    /// A property that keeps what it is given, converted to the type of its signature, and does nothing else (<see cref="VbaSupport.Harmless"/>).
    /// </summary>
    /// <param name="signature">The signature: "ShowDevTools As Boolean".</param>
    /// <param name="first">What it is until a program sets it.</param>
    /// <param name="values">Where an object keeps such values, by the names of the properties.</param>
    /// <param name="changed">Told of the property's name after it was set.</param>
    public void Kept(string signature, VbaValue first, Func<T, IDictionary<string, VbaValue>> values, Action<T, string>? changed = null)
    {
        var member = type.Add(signature, null, VbaMemberKinds.Get | VbaMemberKinds.Let);
        member.Support = VbaSupport.Harmless;
        member.get = new GetCall<T>(o => values(o).TryGetValue(member.Name, out var value) ? value : first);
        member.let = new LetCall<T>((o, value) =>
        {
            var kind = member.Result.Kind;
            values(o)[member.Name] = kind is VbaKind.Variant or VbaKind.Object ? value : VbaRegion.Current.Convert(value, kind);
            changed?.Invoke(o, member.Name);
        });
    }

    /// <summary>What a property does with a value it is given. A property described by Get before keeps that signature.</summary>
    public void Let(string signature, Action<T, VbaValue> let, string? description = null) => type.Add(signature, description, VbaMemberKinds.Let).let = new LetCall<T>(let);

    public void Let(string signature, Action<T, VbaArguments, VbaValue> let, string? description = null) => type.Add(signature, description, VbaMemberKinds.Let).let = new LetArgumentsCall<T>(let);

    /// <summary>What a property does with a value, where the program may have to wait for it.</summary>
    [OverloadResolutionPriority(1)]
    public void Let(string signature, Func<T, VbaArguments, VbaValue, ValueTask> let, string? description = null) => type.Add(signature, description, VbaMemberKinds.Let).let = new AsyncLetCall<T>(let);

    /// <summary>What a property does with an object it is given: "Set a.b = c".</summary>
    public void Set(string signature, Action<T, VbaValue> set, string? description = null) => type.Add(signature, description, VbaMemberKinds.Set).set = new LetCall<T>(set);

    public void Set(string signature, Action<T, VbaArguments, VbaValue> set, string? description = null) => type.Add(signature, description, VbaMemberKinds.Set).set = new LetArgumentsCall<T>(set);

    /// <summary>A method: "Select".</summary>
    public void Method(string signature, Action<T> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new SubCall<T>(call);

    /// <summary>A method with parameters: "Delete([Shift])".</summary>
    public void Method(string signature, Action<T, VbaArguments> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new SubArgumentsCall<T>(call);

    /// <summary>A method that gives something: "AutoFit As Boolean".</summary>
    [OverloadResolutionPriority(2)]
    public void Method(string signature, Func<T, VbaValue> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new GetCall<T>(call);

    /// <summary>A method with parameters that gives something: "Intersect(Other As Range) As Range".</summary>
    [OverloadResolutionPriority(2)]
    public void Method(string signature, Func<T, VbaArguments, VbaValue> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new FunctionCall<T>(call);

    /// <summary>A method the program waits for: an async lambda that gives something.</summary>
    [OverloadResolutionPriority(1)]
    public void Method(string signature, Func<T, VbaArguments, ValueTask<VbaValue>> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new AsyncCall<T>(call);

    /// <summary>A method the program waits for: an async lambda that gives nothing.</summary>
    [OverloadResolutionPriority(1)]
    public void Method(string signature, Func<T, VbaArguments, ValueTask> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new AsyncSubCall<T>(call);

    /// <summary>
    /// An event: "Change(ByVal Target As Range)", "BeforeClose(ByRef Cancel As Boolean)". <see cref="VbaMachine.RaiseAsync"/> raises it.
    /// </summary>
    public void Event(string signature, string? description = null)
    {
        var member = new VbaTypeMember(type, signature, description) { Kinds = VbaMemberKinds.Event };
        type.Events.Add(member);
    }

    /// <summary>What procedures for events of a document's module are called by before the underscore, where it is not the type's name.</summary>
    public void EventName(string name) => type.eventName = name;

    /// <summary>The member meant where the object stands for a value ("a = r") or has arguments of its own ("r(1, 2) = 3"); it is described before.</summary>
    public void Default(string member) => type.defaultMember = Known(member);

    /// <summary>What For Each goes over.</summary>
    public void Each(Func<T, IEnumerable<VbaValue>> each) => type.enumerate = o => each((T)o);

    /// <summary>What For Each goes over, where all of it are objects of one class.</summary>
    public void Each<TItem>(Func<T, IEnumerable<TItem>> each) where TItem : VbaObject => type.enumerate = o => each((T)o).Select(static item => (VbaValue)item);

    /// <summary>What a name in brackets means behind the object: "Sheet1.[A1]".</summary>
    public void Evaluate(Func<T, string, VbaValue> evaluate) => type.evaluate = (o, name, _) => evaluate((T)o, name);

    /// <summary>Says that objects may have members the description does not name (<see cref="VbaType.IsExtensible"/>).</summary>
    public void Extensible() => type.extensible = true;

    /// <summary>How New makes an object.</summary>
    public void Create(Func<VbaObject> create) => type.create = _ => create();

    /// <summary>How New makes an object, where it has to know the machine that runs the program.</summary>
    public void Create(Func<VbaMachine?, VbaObject> create) => type.create = create;

    /// <summary>
    /// All members of another type are members of this one too, and its objects are objects of that type (a text box is a Control). What is
    /// described here goes before; so call this last.
    /// </summary>
    public void Inherits(VbaType other) => type.Inherit(other);

    /// <summary>
    /// A program that asks takes its objects for objects of another type too, whose members it does not get from there: "TypeOf OptionButton1 Is MSForms.CheckBox" is true.
    /// </summary>
    public void StandsFor(VbaType other) => (type.standsFor ??= []).Add(other);

    /// <summary>
    /// Members Office has and the host does not do: signatures, one in a line, properties and methods alike. Programs that name them
    /// compile; one that comes to such a member gets error 445, whose text names the member and the reason ("Range.Speak is not done here", or
    /// "Range.Speak needs a voice"). A signature may name types nobody described.
    /// </summary>
    public void Unsupported(string signatures, string? reason = null)
    {
        foreach (var signature in signatures.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            var member = type.Add(signature, null, VbaMemberKinds.Get | VbaMemberKinds.Let | VbaMemberKinds.Set | VbaMemberKinds.Method);
            member.Support = VbaSupport.Refused;
            VbaType.Refuse(member, reason);
        }
    }

    /// <summary>
    /// Members the listing of the library has (<see cref="VbaLibrary.Declares"/>) and the host does not do, by their names with commas between: as <see cref="Unsupported"/>, with the signatures of the
    /// listing.
    /// </summary>
    /// <param name="members">The names.</param>
    /// <param name="reason">What the text of the error says of them: "needs a printer".</param>
    public void Refused(string members, string reason) => Tell(members, VbaSupport.Refused, reason);

    /// <summary>
    /// Members of the listing that raise an error in the program itself, too, whatever is done with them, by their names with commas between: what only the cube of a server has, asked of a table of cells.
    /// </summary>
    /// <param name="members">The names.</param>
    /// <param name="error">The error.</param>
    public void Fails(string members, Func<VbaException> error)
    {
        type.failing ??= new(StringComparer.OrdinalIgnoreCase);
        foreach (var name in members.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            type.failing[name] = error;
    }

    /// <summary>All that the listing of the library has besides what is described is not done, for one reason.</summary>
    /// <param name="reason">What the text of the error says: "needs a printer".</param>
    public void RefusesRest(string reason) => type.rest = reason;

    /// <summary>Events the listing of the library has and the host raises, by their names with commas between.</summary>
    public void Raises(string events) => Tell(events, VbaSupport.Works, null);

    void Tell(string names, VbaSupport support, string? reason)
    {
        type.told ??= new(StringComparer.OrdinalIgnoreCase);
        foreach (var name in names.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            type.told[name] = (support, reason);
    }

    /// <summary>
    /// Says of members described before, named with commas between, that they answer as Office does without doing anything: there is no window, printer
    /// or voice here they could act on (<see cref="VbaSupport.Harmless"/>).
    /// </summary>
    public void Harmless(string members)
    {
        foreach (var name in members.Split(',', StringSplitOptions.TrimEntries))
            Known(name).Support = VbaSupport.Harmless;
    }

    /// <summary>Properties, named with commas between, that are given an object itself and not what it is worth (<see cref="VbaTypeMember.TakesObjects"/>).</summary>
    public void TakesObjects(string members)
    {
        foreach (var name in members.Split(',', StringSplitOptions.TrimEntries))
            Known(name).TakesObjects = true;
    }

    /// <summary>Methods and properties, named with commas between, after which something follows when they are called or given a value: an event of the object.</summary>
    public void After(string members, Func<T, ValueTask> then)
    {
        foreach (var member in members.Split(',', StringSplitOptions.TrimEntries).Select(Known))
        {
            if (member.method is { } method)
                member.method = new FollowedCall<T>(method, then);
            if (member.let is { } let)
                member.let = new FollowedCall<T>(let, then);
        }
    }

    /// <summary>Members, named with commas between, that lists of members leave out.</summary>
    public void Hide(string members)
    {
        foreach (var name in members.Split(',', StringSplitOptions.TrimEntries))
            Known(name).IsHidden = true;
    }

    VbaTypeMember Known(string name) => type.Known(name) ?? throw new ArgumentException($"The type {type.Name} has no member {name}.", nameof(name));
}

/// <summary>Takes the functions of a library's module, one line each.</summary>
public sealed class VbaModuleBuilder
{
    readonly VbaType type;

    internal VbaModuleBuilder(VbaType type) => this.type = type;

    /// <summary>Constants: "vbRed" is what "ColorConstants.vbRed" is.</summary>
    public void Constant(string name, VbaValue value) => type.Constants.Add((name, value));

    /// <summary>Constants with whole numbers, written as an enumeration's: "vbBlack = 0, vbRed = 255".</summary>
    public void Constants(string members)
    {
        foreach (var (name, value) in new VbaEnumeration("", members, "").Members)
            type.Constants.Add((name, value));
    }

    /// <summary>A function: "Len(Expression) As Long".</summary>
    [OverloadResolutionPriority(2)]
    public void Function(string signature, Func<VbaArguments, VbaValue> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new ModuleCall(call);

    /// <summary>A function the program waits for: an async lambda.</summary>
    [OverloadResolutionPriority(1)]
    public void Function(string signature, Func<VbaArguments, ValueTask<VbaValue>> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new AsyncModuleCall(call);

    /// <summary>A procedure that gives nothing: "Beep".</summary>
    public void Sub(string signature, Action<VbaArguments> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new ModuleSubCall(call);

    /// <summary>A procedure the program waits for: an async lambda that gives nothing.</summary>
    [OverloadResolutionPriority(1)]
    public void Sub(string signature, Func<VbaArguments, ValueTask> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Method).method = new AsyncModuleSubCall(call);

    /// <summary>A property without an object: "Now As Date".</summary>
    public void Get(string signature, Func<VbaArguments, VbaValue> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Get).get = new ModuleCall(call);

    /// <summary>What a property without an object does with a value it is given: "Date = #1/2/2000#"; the value is the last argument.</summary>
    public void Let(string signature, Action<VbaArguments> call, string? description = null) => type.Add(signature, description, VbaMemberKinds.Let).let = new ModuleSubCall(call);

    /// <summary>Members, named with commas between, that lists of members leave out.</summary>
    public void Hide(string members)
    {
        foreach (var name in members.Split(',', StringSplitOptions.TrimEntries))
            (type.Known(name) ?? throw new ArgumentException($"The module {type.Name} has no member {name}.", nameof(members))).IsHidden = true;
    }
}
