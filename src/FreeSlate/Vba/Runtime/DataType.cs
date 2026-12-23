namespace FreeSlate.Vba;

/// <summary>
/// A type as declared: a kind, and what belongs to it: the length of a text of fixed length, the fields of a user-defined type, the
/// class of an object, the type of an array's elements.
/// </summary>
sealed class DataType
{
    static readonly DataType?[] Simple = new DataType?[66];

    DataType(VbaKind kind) => Kind = kind;

    public VbaKind Kind { get; }

    /// <summary>The length of a text of fixed length; 0 for any other type.</summary>
    public int FixedLength { get; private init; }

    /// <summary>The fields of a user-defined type.</summary>
    public RecordType? Record { get; private init; }

    /// <summary>The class of an object; null for Object, of which nothing is known before the program runs.</summary>
    public IObjectType? Class { get; private init; }

    /// <summary>Whether a variable of the type makes its object where it is needed ("As New").</summary>
    public bool IsNew { get; private init; }

    /// <summary>The type of the elements of an array.</summary>
    public DataType? Element { get; private init; }

    /// <summary>The bounds in the declaration of an array of fixed size.</summary>
    public (int Lower, int Count)[]? Bounds { get; private init; }

    public static DataType Of(VbaKind kind) => Simple[(int)kind] ??= new DataType(kind);

    public static readonly DataType Variant = Of(VbaKind.Variant), Object = Of(VbaKind.Object), Text = Of(VbaKind.String), Boolean = Of(VbaKind.Boolean), Long = Of(VbaKind.Long), Integer = Of(VbaKind.Integer), Double = Of(VbaKind.Double),
        Empty = Of(VbaKind.Empty), Null = Of(VbaKind.Null);

    public static DataType FixedText(int length) => new(VbaKind.String) { FixedLength = length };

    public static DataType Of(RecordType record) => record.DataType ??= new DataType(VbaKind.Record) { Record = record };

    public static DataType Of(IObjectType type) => type.DataType ??= new DataType(VbaKind.Object) { Class = type };

    public DataType AsNew() => Class == null ? this : new(Kind) { Class = Class, IsNew = true };

    public static DataType ArrayOf(DataType element, (int Lower, int Count)[]? bounds = null) =>
        bounds == null ? element.array ??= new DataType(VbaKind.Array) { Element = element } : new DataType(VbaKind.Array) { Element = element, Bounds = bounds };

    DataType? array;

    public bool IsArray => Kind == VbaKind.Array;

    /// <summary>An array of bytes, which is a text where one is needed and takes one.</summary>
    public bool IsBytes => Kind == VbaKind.Array && Element!.Kind == VbaKind.Byte;
    public bool IsObject => Kind == VbaKind.Object;
    public bool IsVariant => Kind == VbaKind.Variant;
    public bool IsRecord => Kind == VbaKind.Record;

    /// <summary>Numbers of whole values.</summary>
    public bool IsWhole => Kind is VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Boolean;

    /// <summary>Whether a variable of the type can hold an object that is counted: itself, or in its elements or fields.</summary>
    public bool HoldsObjects => Kind is VbaKind.Object or VbaKind.Variant || Kind == VbaKind.Array && Element!.HoldsObjects || Kind == VbaKind.Record && Record!.HoldsObjects;

    /// <summary>What an element takes of an array's room, about.</summary>
    public int ElementSize => Kind switch { VbaKind.Byte => 1, VbaKind.Integer or VbaKind.Boolean => 2, VbaKind.Long or VbaKind.Single => 4, VbaKind.Variant => 24, VbaKind.Record => 64, _ => 8 };

    /// <summary>What a variable of the type holds before anything is given to it.</summary>
    public VbaValue Initial => Kind switch
    {
        VbaKind.Variant => default,
        VbaKind.String => VbaValue.RawText(FixedLength > 0 ? Fit(null) : null),
        VbaKind.Array => VbaValue.Array(Bounds == null ? new VbaArray(Element!) : new VbaArray(Element!, [.. Bounds.Select(b => b.Lower)], [.. Bounds.Select(b => b.Count)]) { isFixed = true }),
        VbaKind.Record => VbaValue.Record(new VbaRecord(Record!)),
        _ => VbaValue.OfKind(Kind, 0),
    };

    /// <summary>A text cut or filled with blanks to the length of the type; one that was never set is all of code 0.</summary>
    public string Fit(string? text) => text == null ? new string('\0', FixedLength) : text.Length >= FixedLength ? text[..FixedLength] : text.PadRight(FixedLength);

    public bool Equals(DataType other) => ReferenceEquals(this, other) || Kind == other.Kind && FixedLength == other.FixedLength && Record == other.Record && Class == other.Class && (Kind != VbaKind.Array || Element!.Equals(other.Element!));

    /// <summary>The name as TypeName and messages say it.</summary>
    public string Name => Kind switch
    {
        VbaKind.Array => Element!.Name + "()",
        VbaKind.Record => Record!.Name,
        VbaKind.Object => Class?.Name ?? "Object",
        _ => Kind.ToString(),
    };

    public override string ToString() => Name;
}

/// <summary>A user-defined type: its fields with their types.</summary>
sealed class RecordType(string name, string module)
{
    public string Name { get; } = name;
    public string Module { get; } = module;
    public List<(string Name, DataType Type)> Fields { get; } = [];
    public DataType? DataType { get; set; }

    readonly Dictionary<string, int> byName = new(StringComparer.OrdinalIgnoreCase);

    public void Add(string field, DataType type)
    {
        byName.TryAdd(field, Fields.Count);
        Fields.Add((field, type));
    }

    public int Find(string field) => byName.GetValueOrDefault(field, -1);

    public bool HoldsObjects => Fields.Exists(f => f.Type.HoldsObjects);

    /// <summary>How many bytes Len says a variable has: the fields one after the other as a file holds them, a text of any length as a pointer.</summary>
    public int Size => Fields.Sum(f => SizeOf(f.Type));

    public static int SizeOf(DataType type) => type.Kind switch
    {
        VbaKind.Byte => 1,
        VbaKind.Integer or VbaKind.Boolean => 2,
        VbaKind.Long or VbaKind.Single => 4,
        VbaKind.String when type.FixedLength > 0 => type.FixedLength,
        VbaKind.Variant => 24,
        VbaKind.Record => type.Record!.Size,
        VbaKind.Array when type.Bounds != null => type.Bounds.Aggregate(SizeOf(type.Element!), (all, b) => all * b.Count),
        _ => 8,
    };
}

/// <summary>
/// The value of a user-defined type: its fields. A variable holds one of its own for as long as it lives; assigning it copies the
/// fields.
/// </summary>
sealed class VbaRecord
{
    public VbaRecord(RecordType type)
    {
        Type = type;
        fields = new VbaValue[type.Fields.Count];
        for (var i = 0; i < fields.Length; i++)
            fields[i] = type.Fields[i].Type.Initial;
    }

    VbaRecord(RecordType type, VbaValue[] fields) => (Type, this.fields) = (type, fields);

    public RecordType Type { get; }

    public readonly VbaValue[] fields;

    public VbaRecord Copy()
    {
        var copy = new VbaValue[fields.Length];
        for (var i = 0; i < copy.Length; i++)
            copy[i] = CopyOf(fields[i]);
        return new VbaRecord(Type, copy);
    }

    /// <summary>Takes over the fields of another of the type.</summary>
    public void Take(VbaRecord other)
    {
        if (ReferenceEquals(this, other))
            return;
        for (var i = 0; i < fields.Length; i++)
        {
            if (fields[i].kind == VbaKind.Record)
                fields[i].RecordValue.Take(other.fields[i].RecordValue);
            else
                fields[i] = CopyOf(other.fields[i]);
        }
    }

    /// <summary>A value of its own: arrays and records are copied.</summary>
    public static VbaValue CopyOf(in VbaValue value)
    {
        if (value.kind == VbaKind.Array)
        {
            var from = (VbaArray)value.o!;
            var copy = from.Copy();
            copy.isFixed = from.isFixed;
            return VbaValue.Array(copy);
        }
        return value.kind == VbaKind.Record ? VbaValue.Record(value.RecordValue.Copy()) : value;
    }
}
