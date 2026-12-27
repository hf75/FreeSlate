using System.Globalization;

namespace FreeSlate.Vba;

/// <summary>
/// A library programs use: types of objects, enumerations, constants, and the members that can be called without naming an object. The
/// languages own library is one ("VBA"); a host adds its own to the machine:
/// <code>
/// public static readonly VbaLibrary Library = new("Tanks", l =>
/// {
///     l.Add(TankObject.Described, ValveObject.Described);
///     l.Enum("TankKind", "tkWater = 1, tkOil = 2");
///     l.Constant("tkMostTanks", 16);
///     l.Globals(PlantObject.Described);
/// });
/// …
/// machine.Add(Library, plant);
/// </code>
/// With the last line and the last but two of the description "Tanks(1).Fill 5" is what "Plant.Tanks(1).Fill 5" is.
/// </summary>
public sealed class VbaLibrary
{
    readonly Action<VbaLibrary> describe;
    readonly List<VbaType> types = [];
    readonly List<VbaEnumeration> enumerations = [];
    readonly List<VbaLibrary> used = [];
    readonly List<(string Name, VbaValue Value)> constants = [];
    readonly List<(string Name, string Type)> aliases = [];
    readonly Lock reading = new();
    Dictionary<string, object>? names;
    Dictionary<string, VbaTypeMember>? functions;
    volatile bool described;

    /// <summary>A library; its description is run when it is first needed.</summary>
    public VbaLibrary(string name, Action<VbaLibrary> describe, string description = "")
    {
        ArgumentNullException.ThrowIfNull(describe);
        (Name, this.describe, Description) = (name, describe, description);
    }

    /// <summary>The name programs call it by: "Excel" in "Excel.Range".</summary>
    public string Name { get; }

    /// <summary>What a list of libraries says of it: "Microsoft Excel 16.0 Object Library".</summary>
    public string Description { get; }

    // ---- Describing

    /// <summary>
    /// Adds types, classes and modules of functions. One with the name of a class that is there already is the same type to programs: they put objects of both into one variable, and
    /// a member is called by the description of the object at hand. Both have the same members with the same parameters then (<see cref="Check"/> tells where they do not).
    /// </summary>
    public void Add(params ReadOnlySpan<VbaType> types)
    {
        foreach (var type in types)
        {
            type.Library ??= this;
            if (byName.TryAdd(type.Name, type))
                this.types.Add(type);
            else if (byName[type.Name] is var first && !first.All.Contains(type))
            {
                (first.others ??= []).Add(type);
                (type.standsFor ??= []).Add(first);
            }
        }
    }

    readonly Dictionary<string, VbaType> byName = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Names all the library has in the program it comes from. What nobody described is there by name then: programs that use it compile, and one that
    /// comes to it gets error 445 (<see cref="VbaSupport.Missing"/>). The listing is a text of lines like these:
    /// <code>
    /// enum XlCalculation xlCalculationAutomatic = -4105, xlCalculationManual = -4135, xlCalculationSemiautomatic = 2
    /// type Range
    ///  gl Value([RangeValueDataType])
    ///  m Insert([Shift], [CopyOrigin]) As Variant
    ///  e Change(Target As Range)
    /// </code>
    /// A type's members follow it, each behind a blank and letters for what it is: g for a property that can be read, l for one that takes a value, s for one that
    /// takes an object, m for a method, e for an event; h says that it is hidden, d that it is the default member, n that For Each uses it. "type Buttons hidden" is
    /// a type kept for old programs. The listing is asked for when the library is first needed, and a type's part read when that type is.
    /// </summary>
    public void Declares(Func<string> listing) => declares = listing;

    /// <summary>Types of the listing whose objects the host never hands out, by their names with commas between, and why: a program that names them compiles.</summary>
    /// <param name="types">The names.</param>
    /// <param name="reason">What the text of the error says of their members: "belongs to an older version".</param>
    public void Refuses(string types, string reason)
    {
        foreach (var name in types.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            refused[name] = reason;
    }

    readonly Dictionary<string, string> refused = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Adds an enumeration: its members with their numbers, "xlA1 = 1, xlR1C1 = -4150".</summary>
    public void Enum(string name, string members, string description = "") => enumerations.Add(new VbaEnumeration(name, members, description));

    /// <summary>Adds a constant that belongs to no enumeration.</summary>
    public void Constant(string name, VbaValue value) => constants.Add((name, value));

    /// <summary>Adds other names, with commas between, for a type of the language or of the library: "OLE_COLOR" is a Long.</summary>
    public void Alias(string names, string type)
    {
        foreach (var name in names.Split(',', StringSplitOptions.TrimEntries))
            aliases.Add((name, type));
    }

    /// <summary>Names the type whose members programs call without naming an object: "Range" is a member of the application.</summary>
    public void Globals(VbaType type) => globals = type;

    /// <summary>Another library, whose types the signatures of this one name.</summary>
    public void Uses(VbaLibrary other) => used.Add(other);

    /// <summary>
    /// Types that others of the library take members over from (<see cref="VbaTypeBuilder{T}.Inherits"/>) and that programs do not see: their signatures are
    /// read with the names of the library.
    /// </summary>
    public void Share(params ReadOnlySpan<VbaType> types)
    {
        foreach (var type in types)
            type.Library ??= this;
    }

    // ---- Asking

    VbaType? globals;

    /// <summary>The types: classes and modules of functions.</summary>
    public IReadOnlyList<VbaType> Types
    {
        get
        {
            Describe();
            return types;
        }
    }

    public IReadOnlyList<VbaEnumeration> Enumerations
    {
        get
        {
            Describe();
            return enumerations;
        }
    }

    /// <summary>The constants that belong to no enumeration, those of the library's modules among them.</summary>
    public IReadOnlyList<(string Name, VbaValue Value)> Constants
    {
        get
        {
            Describe();
            return constants;
        }
    }

    /// <summary>The type whose members can be called without an object; null for none.</summary>
    public VbaType? GlobalType
    {
        get
        {
            Describe();
            return globals;
        }
    }

    internal void Describe()
    {
        if (described || reading.IsHeldByCurrentThread)
            return;
        VbaType[] early;
        lock (reading)
        {
            if (described)
                return;
            describe(this);
            foreach (var module in types)
            {
                if (!module.IsModule)
                    continue;
                module.Describe();
                constants.AddRange(module.Constants);
            }
            early = declares == null ? [] : [.. types.SelectMany(t => t.All).Where(t => t.Library == this && t.IsDescribed)];
            if (declares != null)
                ReadListing(declares());
            described = true;
        }
        foreach (var type in early)
            type.Complete();
    }

    // ---- What the listing names

    Func<string>? declares;
    string listing = "";
    readonly Dictionary<string, (int Start, int End)> declared = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The names of the types the listing has, in its order, those kept for old programs told apart.</summary>
    internal IReadOnlyList<(string Name, bool IsHidden)> DeclaredTypes => declaredTypes;

    readonly List<(string Name, bool IsHidden)> declaredTypes = [];

    /// <summary>The types whose objects may have members the listing does not name: code that asks for one compiles and finds out when it runs.</summary>
    readonly HashSet<string> extensible = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Finds the types in the listing and adds the enumerations and those types nobody described.</summary>
    void ReadListing(string text)
    {
        listing = text;
        string? open = null;
        var start = 0;
        for (var at = 0; at < text.Length;)
        {
            var end = text.IndexOf('\n', at);
            if (end < 0)
                end = text.Length;
            var line = text.AsSpan(at, end - at).TrimEnd('\r');
            if (line.StartsWith("type "))
            {
                if (open != null)
                    declared[open] = (start, at);
                // "type Range hidden open"
                var words = line[5..].ToString().Split(' ');
                (open, start) = (words[0], Math.Min(end + 1, text.Length));
                declaredTypes.Add((open, words.Contains("hidden")));
                if (words.Contains("open"))
                    extensible.Add(open);
            }
            else if (line.StartsWith("enum "))
            {
                var rest = line[5..];
                var blank = rest.IndexOf(' ');
                var name = rest[..blank].ToString();
                if (!enumerations.Exists(e => e.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                    enumerations.Add(new VbaEnumeration(name, rest[(blank + 1)..].ToString(), ""));
            }
            at = end + 1;
        }
        if (open != null)
            declared[open] = (start, text.Length);
        var known = types.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, _) in declaredTypes)
        {
            if (known.Add(name))
                Add(new VbaType(name, static _ => { }) { rest = refused.GetValueOrDefault(name) });
        }
    }

    /// <summary>The members the listing names for a type: signature, what can be done with it, whether it is hidden, the default, what For Each uses.</summary>
    internal IEnumerable<(string Signature, VbaMemberKinds Kinds, bool IsHidden, bool IsDefault, bool IsEach)> Declared(string type)
    {
        if (!declared.TryGetValue(type, out var where))
            yield break;
        for (var at = where.Start; at < where.End;)
        {
            var end = listing.IndexOf('\n', at, where.End - at);
            if (end < 0)
                end = where.End;
            // " gl Value([RangeValueDataType])"
            var blank = at + 1 < end ? listing.IndexOf(' ', at + 1, end - at - 1) : -1;
            if (blank > 0 && listing[at] == ' ')
            {
                var kinds = VbaMemberKinds.None;
                bool hidden = false, isDefault = false, each = false;
                for (var i = at + 1; i < blank; i++)
                {
                    switch (listing[i])
                    {
                        case 'g': kinds |= VbaMemberKinds.Get; break;
                        case 'l': kinds |= VbaMemberKinds.Let; break;
                        case 's': kinds |= VbaMemberKinds.Set; break;
                        case 'm': kinds |= VbaMemberKinds.Method; break;
                        case 'e': kinds |= VbaMemberKinds.Event; break;
                        case 'h': hidden = true; break;
                        case 'd': isDefault = true; break;
                        case 'n': each = true; break;
                    }
                }
                yield return (listing[(blank + 1)..end].TrimEnd('\r'), kinds, hidden, isDefault, each);
            }
            at = end + 1;
        }
    }

    /// <summary>Gives a type the members the listing names for it and its description does not.</summary>
    internal void Complete(VbaType type)
    {
        foreach (var (signature, kinds, isHidden, isDefault, _) in Declared(type.Name))
            type.Declare(signature, kinds, isHidden, isDefault);
        type.extensible |= extensible.Contains(type.Name);
    }

    /// <summary>A type or an enumeration by name, or the <see cref="DataType"/> another name stands for.</summary>
    internal object? FindType(string name)
    {
        Describe();
        var known = names;
        if (known == null)
        {
            known = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (var type in types)
                known.TryAdd(type.Name, type);
            foreach (var enumeration in enumerations)
                known.TryAdd(enumeration.Name, enumeration);
            foreach (var (alias, type) in aliases)
                known.TryAdd(alias, Signature.Simple(type) ?? (known.GetValueOrDefault(type) is VbaType own ? DataType.Of(own) : DataType.Long));
            foreach (var enumeration in enumerations)
            {
                foreach (var (member, value) in enumeration.Members)
                    known.TryAdd(member, (VbaValue)value);
            }
            foreach (var (constant, value) in constants)
                known.TryAdd(constant, value);
            names = known;
        }
        return known.GetValueOrDefault(name) is { } found and not VbaValue ? found : null;
    }

    internal bool FindConstant(string name, out VbaValue value)
    {
        FindType(name);
        if (names!.GetValueOrDefault(name) is VbaValue found)
        {
            value = found;
            return true;
        }
        value = default;
        return false;
    }

    /// <summary>A function of one of the library's modules.</summary>
    internal VbaTypeMember? FindFunction(string name)
    {
        Describe();
        var known = functions;
        if (known == null)
        {
            known = new Dictionary<string, VbaTypeMember>(StringComparer.OrdinalIgnoreCase);
            foreach (var module in types)
            {
                if (!module.IsModule)
                    continue;
                foreach (var member in module.Members)
                    known.TryAdd(member.Name, member);
            }
            functions = known;
        }
        return known.GetValueOrDefault(name);
    }

    /// <summary>The type a signature names, "Range" or "Office.CommandBar"; null for a name no library knows.</summary>
    internal DataType? Resolve(string name)
    {
        var dot = name.IndexOf('.');
        if (dot >= 0)
        {
            var library = name[..dot];
            var owner = Name.Equals(library, StringComparison.OrdinalIgnoreCase) ? this : used.Find(l => l.Name.Equals(library, StringComparison.OrdinalIgnoreCase));
            return owner?.Resolve(name[(dot + 1)..]);
        }
        var found = FindType(name);
        for (var i = 0; found == null && i < used.Count; i++)
            found = used[i].FindType(name);
        return found switch { VbaType type => DataType.Of(type), VbaEnumeration => DataType.Long, DataType other => other, _ => null };
    }

    internal bool ResolveConstant(string name, out VbaValue value)
    {
        if (FindConstant(name, out value))
            return true;
        foreach (var other in used)
        {
            if (other.FindConstant(name, out value))
                return true;
        }
        return false;
    }

    /// <summary>All names of the library as it writes them: types, members, their parameters, enumerations, constants.</summary>
    internal IEnumerable<string> Spelled()
    {
        foreach (var type in Types)
        {
            yield return type.Name;
            foreach (var member in type.Members.Concat(type.RaisedEvents))
            {
                if (member.DeclaringType != type || member.Name.EndsWith('$'))
                    continue;
                yield return member.Name;
                foreach (var parameter in member.Parameters)
                    yield return parameter.Name;
            }
        }
        foreach (var enumeration in Enumerations)
        {
            yield return enumeration.Name;
            foreach (var (member, _) in enumeration.Members)
                yield return member;
        }
        foreach (var (constant, _) in Constants)
            yield return constant;
    }

    /// <summary>
    /// Reads all descriptions and signatures of the library and tells what is wrong with them: names of types nobody knows, signatures that
    /// cannot be read. A test of the host calls it once; programs treat what is wrong as an Object.
    /// </summary>
    public IReadOnlyList<string> Check()
    {
        // A method that gives nothing is a Variant where it is only named.
        static string Shape(VbaTypeMember member) => member.ToString() is var told && told.EndsWith(" As Variant", StringComparison.Ordinal) ? told[..^" As Variant".Length] : told;
        var wrong = new List<string>();
        foreach (var type in Types.SelectMany(t => t.All))
        {
            // What is called by another description gets the arguments as they were arranged by the first one.
            if (byName.GetValueOrDefault(type.Name) is { } first && first != type)
            {
                foreach (var member in type.Members)
                {
                    if (member.Support != VbaSupport.Missing && first.Find(member.Name) is { Support: not VbaSupport.Missing } same && Shape(same) != Shape(member))
                        wrong.Add($"{type.Name}: {member} is {same} elsewhere");
                }
            }
            foreach (var member in type.Members.Concat(type.RaisedEvents))
            {
                if (member.DeclaringType != type)
                    continue;
                try
                {
                    var _ = member.Parameters;
                    foreach (var unknown in Signature.Unknown(member))
                        wrong.Add($"{type.Name}.{member.Name}: there is no type {unknown}");
                }
                catch (FormatException e)
                {
                    wrong.Add($"{type.Name}.{member.Name}: {e.Message}");
                }
            }
        }
        foreach (var enumeration in Enumerations)
        {
            try
            {
                var _ = enumeration.Members;
            }
            catch (FormatException e)
            {
                wrong.Add($"{enumeration.Name}: {e.Message}");
            }
        }
        return wrong;
    }

    public override string ToString() => Name;
}

/// <summary>An enumeration of a library: names for numbers. A variable declared with it is a Long.</summary>
public sealed class VbaEnumeration
{
    readonly string text;
    (string Name, int Value)[]? members;

    internal VbaEnumeration(string name, string members, string description) => (Name, text, Description) = (name, members, description);

    public string Name { get; }

    public string Description { get; }

    /// <summary>The members in the order of the description.</summary>
    public IReadOnlyList<(string Name, int Value)> Members => members ??= Read();

    (string, int)[] Read()
    {
        var parts = text.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        var read = new (string, int)[parts.Length];
        var next = 0;
        for (var i = 0; i < parts.Length; i++)
        {
            var equals = parts[i].IndexOf('=');
            if (equals >= 0 && !int.TryParse(parts[i].AsSpan(equals + 1).Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out next))
                throw new FormatException($"\"{parts[i]}\" is no member of an enumeration.");
            read[i] = (equals >= 0 ? parts[i][..equals].TrimEnd() : parts[i], next);
            next = unchecked(next + 1);
        }
        return read;
    }

    public override string ToString() => Name;
}
