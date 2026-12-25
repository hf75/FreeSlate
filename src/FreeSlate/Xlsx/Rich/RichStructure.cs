namespace FreeSlate.Xlsx.Rich;

/// <summary>
/// A key of a structure: its name and the type of its values as files write it ([MS-XLSX] 2.6.349, ST_RichValueValueType):
/// d a number, i a whole number, b a logical value, e an error, s a text, r a rich value, a an array, spb a property bag.
/// </summary>
readonly record struct RichKey(string Name, string Type);

/// <summary>A structure of rich values: the name of their type and their keys in order.</summary>
sealed class RichStructure
{
    public const string EntityType = "_entity", AnnotatedType = "_primitivewithmetadata", ErrorType = "_error", LocalImageType = "_localImage", WebImageType = "_webimage",
        LinkType = "_hyperlink", FormattedNumberType = "_formattednumber", ArrayType = "_array", PythonType = "_python";

    /// <summary>The keys that say how a value is shown ([MS-XLSX] 2.4.1, special keys).</summary>
    public const string DisplayString = "_DisplayString", Icon = "_Icon", Flags = "_Flags", Format = "_Format", Display = "_Display";

    /// <summary>The keys of an object of Python: what it says of itself, and the name of its class, which the cell shows (measured).</summary>
    public const string PythonText = "Python_str", PythonClass = "Python_typeName", PythonBasic = "basicValue";

    /// <summary>The keys of a picture in a cell.</summary>
    public const string LocalImage = "_rvRel:LocalImageIdentifier", WebImage = "WebImageIdentifier", CalcOrigin = "CalcOrigin", Description = "Text",
        Sizing = "ImageSizing", ImageHeight = "ImageHeight", ImageWidth = "ImageWidth", Computed = "ComputedImage";

    public static readonly RichStructure FormattedNumber = new(FormattedNumberType, [new(Format, "spb")]);
    public static readonly RichStructure ArrayStructure = new(ArrayType, [new("array", "a")]);
    public static readonly RichStructure Link = new(LinkType, [new("Address", "s"), new("Text", "s")]);
    public static readonly RichStructure Error = new(ErrorType, [new("errorType", "i"), new("subType", "i")]);
    public static readonly RichStructure LocalPicture = new(LocalImageType, [new(LocalImage, "i"), new(CalcOrigin, "i")]);
    public static readonly RichStructure DescribedPicture = new(LocalImageType, [new(LocalImage, "i"), new(CalcOrigin, "i"), new(Description, "s")]);
    public static readonly RichStructure PythonObject = new(PythonType, [new(PythonText, "s"), new("Python_type", "s"), new(PythonClass, "s")]);
    public static readonly RichStructure ArgumentError = new(ErrorType, [new("errorType", "i"), new("argument", "i"), new("subType", "i")]);
    public static readonly RichStructure FieldError = new(ErrorType, [new("errorType", "i"), new("field", "s"), new("subType", "i")]);

    readonly Dictionary<string, int> places;

    public RichStructure(string type, RichKey[] keys)
    {
        Type = type;
        Keys = keys;
        Kind = type switch
        {
            EntityType => RichKind.Entity,
            "_linkedentity" or "_linkedentitycore" or "_linkedentity2" or "_linkedentity2core" => RichKind.LinkedEntity,
            LocalImageType => RichKind.Picture,
            WebImageType or "_imageurl" => RichKind.WebPicture,
            LinkType => RichKind.Link,
            FormattedNumberType => RichKind.FormattedNumber,
            AnnotatedType => RichKind.Annotated,
            ArrayType => RichKind.Array,
            ErrorType => RichKind.Error,
            // An object that is a number, a text or a logical value shows as such (measured), all others the name of their class.
            PythonType when keys.Any(k => k.Name == PythonBasic) => RichKind.Annotated,
            _ => RichKind.Other,
        };
        // Of keys that differ in nothing but their case the first counts (measured).
        places = new Dictionary<string, int>(keys.Length, StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < keys.Length; i++)
            places.TryAdd(keys[i].Name, i);
    }

    public string Type { get; }
    public RichKey[] Keys { get; }
    public RichKind Kind { get; }

    /// <summary>The place of a key among the keys, its name in either case; -1 for none.</summary>
    public int Find(string name) => places.GetValueOrDefault(name, -1);

    /// <summary>
    /// Whether a key is a field of the value and says nothing about how it is shown. Entities have fields, and numbers,
    /// texts and logical values with some; those of links and pictures no formula reads (measured: #FIELD!).
    /// </summary>
    public bool IsField(int key) => Kind is RichKind.Entity or RichKind.LinkedEntity or RichKind.Annotated or RichKind.Other && Keys[key].Name is { Length: > 0 } name && name[0] is not ('_' or '%' or '^');

    /// <summary>
    /// Whether formulas find a field by its name. Excel finds none whose name begins with a character of the first 256
    /// that is no plain letter or digit: Größe and 中文 are found, Öl and #1 are not (measured for 38 characters).
    /// </summary>
    public static bool IsReadable(string name) => name.Length > 0 && (name[0] > 'ÿ' || char.IsAsciiLetterOrDigit(name[0]));

    /// <summary>Whether two structures say the same.</summary>
    public bool Same(RichStructure other) => ReferenceEquals(this, other) || Type == other.Type && Keys.AsSpan().SequenceEqual(other.Keys);

    /// <summary>Takes structures that say the same as one.</summary>
    public static readonly IEqualityComparer<RichStructure> Alike = EqualityComparer<RichStructure>.Create((a, b) => a is null ? b is null : b is not null && a.Same(b), s => s.hash ??= s.HashOf());

    int? hash;

    int HashOf()
    {
        var made = new HashCode();
        made.Add(Type);
        foreach (var key in Keys)
            made.Add(key);
        return made.ToHashCode();
    }
}

/// <summary>The values of an array in a file, row by row: each an item as a rich value has them.</summary>
sealed class RichArray
{
    public RichArray(int rows, int columns, object[] items)
    {
        (Rows, Columns, Items) = (rows, columns, items);
        foreach (var item in items)
            Depth = Math.Max(Depth, item is RichValue inner ? inner.Depth : item is RichArray array ? 1 + array.Depth : 0);
    }

    public int Rows { get; }
    public int Columns { get; }
    public object[] Items { get; }
    public int Depth { get; }

    /// <summary>The hash of the items, made once (see RichComparer).</summary>
    public int Hash;
}

/// <summary>
/// What files say about a rich value beside its fields, by keys: how fields are shown, in which order, in which format.
/// The values are doubles, longs (whole numbers), bools, strings, bags, styles, and arrays of these (object[]).
/// </summary>
sealed class PropertyBag(string[] keys, object[] items)
{
    public string[] Keys { get; } = keys;
    public object[] Items { get; } = items;

    /// <summary>The value of a key, its name in either case; null where the bag has none.</summary>
    public object? this[string key]
    {
        get
        {
            var at = Array.FindIndex(Keys, k => string.Equals(k, key, StringComparison.OrdinalIgnoreCase));
            return at >= 0 && at < Items.Length ? Items[at] : null;
        }
    }
}

/// <summary>
/// A style of rich values, of which the engine acts on the number formats. Measured: a number that brings its format is shown in
/// that of the look the style names (dxfid), and in General where only the style's property NumberFormat gives one; a formula that
/// reads a field brings the property's into its cell.
/// </summary>
sealed class RichStyle(string? numberFormat, string? shownFormat)
{
    /// <summary>What the property NumberFormat says.</summary>
    public string? NumberFormat { get; } = numberFormat;

    /// <summary>The number format of the look the style names.</summary>
    public string? ShownFormat { get; } = shownFormat;
}
