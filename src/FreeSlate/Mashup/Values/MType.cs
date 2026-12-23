namespace FreeSlate.Mashup;

/// <summary>What a type classifies: the values of one kind, all that are not null, or none.</summary>
public enum MTypeBase
{
    None, AnyNonNull, Logical, Number, Time, Date, DateTime, DateTimeZone, Duration, Text, Binary, Type, List, Record, Table, Function,
}

/// <summary>
/// A type, which is a value as well. The words of the language stand for a kind of values (number, text), for all values
/// (any, which is anynonnull and null) or none (none; with null it is the type null). Some types have names of their
/// own and mean how a number is kept (Int64.Type); lists, records, tables and functions have types that say more
/// (<see cref="MListType"/> and the others). Types say what values are meant to be; only "is", "as" and calls look
/// whether they are, and only at the kind.
/// </summary>
public class MType : MValue
{
    MMarks? marks;
    MType? other;

    /// <summary>For the type of null values too, the one without; for another itself.</summary>
    MType bare;

    private protected MType(MTypeBase type, string? name = null, MRecord? facets = null)
    {
        (Base, Name, Facets) = (type, name, facets);
        bare = this;
    }

    static MType Word(MTypeBase type) => new(type);

    public static MType None { get; } = Word(MTypeBase.None);
    public static MType AnyNonNull { get; } = Word(MTypeBase.AnyNonNull);
    public static MType Logical { get; } = Word(MTypeBase.Logical);
    public static MType Number { get; } = Word(MTypeBase.Number);
    public static MType Time { get; } = Word(MTypeBase.Time);
    public static MType Date { get; } = Word(MTypeBase.Date);
    public static MType DateTime { get; } = Word(MTypeBase.DateTime);
    public static MType DateTimeZone { get; } = Word(MTypeBase.DateTimeZone);
    public static MType Duration { get; } = Word(MTypeBase.Duration);
    public static MType Text { get; } = Word(MTypeBase.Text);
    public static MType Binary { get; } = Word(MTypeBase.Binary);

    /// <summary>The type of types.</summary>
    public static MType TypeType { get; } = Word(MTypeBase.Type);

    public static MType List { get; } = Word(MTypeBase.List);
    public static MType Record { get; } = Word(MTypeBase.Record);
    public static MType Table { get; } = Word(MTypeBase.Table);
    public static MType Function { get; } = Word(MTypeBase.Function);

    /// <summary>The type of all values.</summary>
    public static MType Any { get; } = AnyNonNull.Nullable;

    /// <summary>The type of the value null.</summary>
    public static MType Null { get; } = None.Nullable;

    /// <summary>The names the library has for types: how a number is kept (Int64.Type), or what a text means (Guid.Type).</summary>
    internal static IReadOnlyDictionary<string, MType> Named { get; } = Names();

    static Dictionary<string, MType> Names()
    {
        var named = new Dictionary<string, MType>(StringComparer.Ordinal)
        {
            ["Any.Type"] = Any, ["None.Type"] = None, ["Null.Type"] = Null, ["Logical.Type"] = Logical, ["Number.Type"] = Number, ["Time.Type"] = Time, ["Date.Type"] = Date,
            ["DateTime.Type"] = DateTime, ["DateTimeZone.Type"] = DateTimeZone, ["Duration.Type"] = Duration, ["Text.Type"] = Text, ["Binary.Type"] = Binary,
            ["Type.Type"] = TypeType, ["List.Type"] = List, ["Record.Type"] = Record, ["Table.Type"] = Table, ["Function.Type"] = Function,
        };
        foreach (var name in (string[])["Byte.Type", "Int8.Type", "Int16.Type", "Int32.Type", "Int64.Type", "Single.Type", "Double.Type", "Decimal.Type", "Currency.Type", "Percentage.Type"])
            named[name] = new MType(MTypeBase.Number, name);
        foreach (var name in (string[])["Character.Type", "Guid.Type", "Uri.Type", "Password.Type"])
            named[name] = new MType(MTypeBase.Text, name);
        return named;
    }

    /// <summary>The type a word of the language stands for; null where it is none.</summary>
    internal static MType? OfWord(string word) => word switch
    {
        "any" => Any,
        "anynonnull" => AnyNonNull,
        "binary" => Binary,
        "date" => Date,
        "datetime" => DateTime,
        "datetimezone" => DateTimeZone,
        "duration" => Duration,
        "function" => Function,
        "list" => List,
        "logical" => Logical,
        "none" => None,
        "null" => Null,
        "number" => Number,
        "record" => Record,
        "table" => Table,
        "text" => Text,
        "time" => Time,
        "type" => TypeType,
        _ => null,
    };

    /// <summary>The plain type of a kind of values.</summary>
    internal static MType OfKind(MKind kind) => kind switch
    {
        MKind.Null => Null,
        MKind.Logical => Logical,
        MKind.Number => Number,
        MKind.Time => Time,
        MKind.Date => Date,
        MKind.DateTime => DateTime,
        MKind.DateTimeZone => DateTimeZone,
        MKind.Duration => Duration,
        MKind.Text => Text,
        MKind.Binary => Binary,
        MKind.Type => TypeType,
        MKind.List => List,
        MKind.Record => Record,
        MKind.Table => Table,
        _ => Function,
    };

    /// <summary>What the type classifies, null aside.</summary>
    public MTypeBase Base { get; }

    /// <summary>Whether null is a value of the type.</summary>
    public bool IsNullable { get; private set; }

    /// <summary>The name of a type the library names (Int64.Type); null for the others.</summary>
    public string? Name { get; }

    /// <summary>What is known of the values beyond their kind (<c>Type.Facets</c>): digits, lengths, names in a database; null for nothing.</summary>
    internal MRecord? Facets { get; }

    /// <summary>Whether the type says no more than a word of the language does.</summary>
    internal bool IsPlain => GetType() == typeof(MType) && Name == null && Facets == null;

    /// <summary>The type with null added to its values.</summary>
    public MType Nullable
    {
        get
        {
            if (IsNullable)
                return this;
            if (other == null)
            {
                var made = (MType)MemberwiseClone();
                (made.IsNullable, made.bare, made.other, made.marks) = (true, this, this, null);
                other = made;
            }
            return other;
        }
    }

    /// <summary>The type without null among its values.</summary>
    public MType NonNullable => bare;

    /// <summary>The same type with other facets; null for none.</summary>
    internal virtual MType WithFacets(MRecord? facets)
    {
        var made = new MType(Base, Name, facets);
        return IsNullable ? made.Nullable : made;
    }

    /// <summary>Whether a value has the kind the type asks for. Its items, fields and columns are not looked at.</summary>
    public bool Accepts(MValue value)
    {
        ArgumentNullException.ThrowIfNull(value);
        var kind = value.Kind;
        return kind == MKind.Null ? IsNullable : Base == MTypeBase.AnyNonNull || Base != MTypeBase.None && (int)Base - (int)MTypeBase.Logical == (int)kind - (int)MKind.Logical;
    }

    /// <summary>Whether all values of this type are values of another, as far as the kinds tell (<c>Type.Is</c>).</summary>
    public bool Is(MType type)
    {
        ArgumentNullException.ThrowIfNull(type);
        return (!IsNullable || type.IsNullable) && (Base == MTypeBase.None || type.Base == MTypeBase.AnyNonNull || type.Base == Base);
    }

    /// <summary>
    /// Whether two types are the same: those with words and names of the language by these, others only if one is the
    /// other (measured: type {number} = type {number} is false).
    /// </summary>
    internal bool Same(MType type) =>
        IsNullable == type.IsNullable && (ReferenceEquals(bare, type.bare)
            || GetType() == typeof(MType) && type.GetType() == typeof(MType) && Base == type.Base && Name == type.Name && Facets == null && type.Facets == null);

    /// <summary>The narrowest type both types are of; those of different kinds have only any in common.</summary>
    internal static MType Union(MType a, MType b)
    {
        if (a.Same(b))
            return a;
        var nullable = a.IsNullable || b.IsNullable;
        MType both;
        if (a.Base == MTypeBase.None)
            both = b.NonNullable;
        else if (b.Base == MTypeBase.None || a.NonNullable.Same(b.NonNullable))
            both = a.NonNullable;
        else if (a.Base != b.Base)
            both = AnyNonNull;
        else
            both = (a.NonNullable, b.NonNullable) switch
            {
                (MListType x, MListType y) => MListType.Of(Union(x.Item, y.Item)),
                (MRecordType x, MRecordType y) => MRecordType.Union(x, y),
                (MTableType x, MTableType y) => MTableType.Of(MRecordType.Union(x.Row, y.Row)),
                _ => Plain(a.Base),
            };
        return nullable ? both.Nullable : both;
    }

    internal static MType Plain(MTypeBase type) => type switch
    {
        MTypeBase.None => None,
        MTypeBase.AnyNonNull => AnyNonNull,
        _ => OfKind(type - MTypeBase.Logical + MKind.Logical),
    };

    public override MKind Kind => MKind.Type;

    protected override MType PlainType => TypeType;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks)
    {
        // The copy is the same type to all who compare: it keeps what stands for its identity.
        var made = (MType)MemberwiseClone();
        made.marks = marks;
        return made;
    }
}

/// <summary>The type of lists whose items have a type.</summary>
public sealed class MListType : MType
{
    MListType(MType item, MRecord? facets = null) : base(MTypeBase.List, null, facets) => Item = item;

    /// <summary>The type of lists of such items; for items of any type the plain type list.</summary>
    public static MType Of(MType item)
    {
        ArgumentNullException.ThrowIfNull(item);
        return item.Same(Any) ? List : new MListType(item);
    }

    public MType Item { get; }

    internal override MType WithFacets(MRecord? facets)
    {
        var made = new MListType(Item, facets);
        return IsNullable ? made.Nullable : made;
    }
}

/// <summary>A field in the type of a record, a column in that of a table.</summary>
/// <param name="Type">The type of its values.</param>
/// <param name="IsOptional">Whether a record of the type may lack the field.</param>
public readonly record struct MField(MType Type, bool IsOptional = false);

/// <summary>The type of records with certain fields.</summary>
public sealed class MRecordType : MType
{
    MRecordType(MKeys names, MField[] fields, bool open, MRecord? facets = null) : base(MTypeBase.Record, null, facets) => (Names, this.fields, IsOpen) = (names, fields, open);

    readonly MField[] fields;

    public static MType Of(MKeys names, MField[] fields, bool open)
    {
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(fields);
        return open && fields.Length == 0 ? Record : new MRecordType(names, fields, open);
    }

    /// <summary>The closed type of records with fields of these types.</summary>
    public static MRecordType Of(MKeys names, MType[] types)
    {
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(types);
        return new MRecordType(names, [.. types.Select(t => new MField(t))], false);
    }

    internal static MRecordType OfAny(MKeys names)
    {
        var fields = new MField[names.Count];
        Array.Fill(fields, new MField(Any));
        return new MRecordType(names, fields, false);
    }

    internal static MRecordType Exactly(MKeys names, MField[] fields, bool open) => new(names, fields, open);

    public MKeys Names { get; }

    public IReadOnlyList<MField> Fields => fields;

    /// <summary>Whether records of the type may have other fields too.</summary>
    public bool IsOpen { get; }

    /// <summary>The type of a field; any for one the type does not name.</summary>
    internal MType TypeOf(string name) => Names.IndexOf(name) is var i && i >= 0 ? fields[i].Type : Any;

    /// <summary>The fields of both; one that only one has may be null.</summary>
    internal static MRecordType Union(MRecordType a, MRecordType b)
    {
        if (ReferenceEquals(a, b))
            return a;
        var names = new List<string>(a.Names);
        var types = new List<MField>();
        for (var i = 0; i < a.fields.Length; i++)
        {
            var at = b.Names.IndexOf(a.Names[i]);
            types.Add(new MField(at < 0 ? a.fields[i].Type.Nullable : Union(a.fields[i].Type, b.fields[at].Type)));
        }
        for (var i = 0; i < b.fields.Length; i++)
        {
            if (a.Names.Contains(b.Names[i]))
                continue;
            names.Add(b.Names[i]);
            types.Add(new MField(b.fields[i].Type.Nullable));
        }
        return new MRecordType(names.Count == a.Names.Count ? a.Names : MKeys.Unique([.. names]), [.. types], a.IsOpen || b.IsOpen);
    }

    internal override MType WithFacets(MRecord? facets)
    {
        var made = new MRecordType(Names, fields, IsOpen, facets);
        return IsNullable ? made.Nullable : made;
    }
}

/// <summary>Columns whose values tell the rows of a table apart.</summary>
/// <param name="Columns">The names of the columns.</param>
/// <param name="IsPrimary">Whether it is the first of the table's keys; there is one at most.</param>
public sealed record MTableKey(IReadOnlyList<string> Columns, bool IsPrimary);

/// <summary>The type of tables with certain columns and keys.</summary>
public sealed class MTableType : MType
{
    MTableType(MRecordType row, IReadOnlyList<MTableKey> keys, MRecord? facets = null) : base(MTypeBase.Table, null, facets) => (Row, Keys) = (row, keys);

    public static MTableType Of(MRecordType row, params IReadOnlyList<MTableKey> keys)
    {
        ArgumentNullException.ThrowIfNull(row);
        ArgumentNullException.ThrowIfNull(keys);
        return new MTableType(row, keys);
    }

    /// <summary>The type of a table with columns of any type.</summary>
    public static MTableType OfAny(MKeys columns) => new(MRecordType.OfAny(columns), []);

    /// <summary>The columns as the fields of a row.</summary>
    public MRecordType Row { get; }

    public MKeys Columns => Row.Names;

    MMarks? rowMarks;

    /// <summary>What the rows of such a table are marked with: the types of their cells; null where nothing is known of these.</summary>
    internal MMarks? RowMarks => rowMarks ??= Row.Fields.All(f => f.Type.Same(Any)) ? null : MMarks.Of(Row, null);

    public IReadOnlyList<MTableKey> Keys { get; }

    /// <summary>What a database would say of the table (<c>Type.ReplaceTablePartitionKey</c>); null for nothing.</summary>
    internal MValue? PartitionKey { get; private init; }

    internal MTableType WithKeys(IReadOnlyList<MTableKey> keys) => new(Row, keys, Facets) { PartitionKey = PartitionKey };

    internal MTableType WithPartitionKey(MValue? key) => new(Row, Keys, Facets) { PartitionKey = key };

    internal override MType WithFacets(MRecord? facets)
    {
        var made = new MTableType(Row, Keys, facets) { PartitionKey = PartitionKey };
        return IsNullable ? made.Nullable : made;
    }
}

/// <summary>The type of functions with certain parameters.</summary>
public sealed class MFunctionType : MType
{
    /// <param name="names">The names of the parameters, first those that have to be given.</param>
    /// <param name="types">Their types; that of an optional one takes null too.</param>
    /// <param name="required">How many have to be given.</param>
    /// <param name="result">The type of the results.</param>
    public MFunctionType(MKeys names, IReadOnlyList<MType> types, int required, MType result) : base(MTypeBase.Function)
    {
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(types);
        ArgumentNullException.ThrowIfNull(result);
        if (names.Count != types.Count || required < 0 || required > names.Count)
            throw new ArgumentException("A function's type needs a type for each parameter.", nameof(types));
        (Names, Types, Required, Result) = (names, [.. types.Select((t, i) => i < required ? t : t.Nullable)], required, result);
    }

    public MKeys Names { get; }
    public IReadOnlyList<MType> Types { get; }

    /// <summary>How many of the parameters have to be given.</summary>
    public int Required { get; }

    public MType Result { get; }
}
