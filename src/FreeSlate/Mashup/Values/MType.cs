using System.Globalization;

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

    /// <summary>The same type with other facets, null for none; types of lists, records, tables and functions have none (measured).</summary>
    internal MType WithFacets(MRecord? facets)
    {
        if (GetType() != typeof(MType))
            return this;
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

    /// <summary>
    /// Whether all values of this type are values of another (<c>Type.Is</c>). Names (Int64.Type) do not count; a type that
    /// tells of items, fields, columns or parameters has only itself for its like (measured: type {number} is no type {number}
    /// written a second time).
    /// </summary>
    public bool Is(MType type)
    {
        ArgumentNullException.ThrowIfNull(type);
        if (IsNullable && !type.IsNullable)
            return false;
        return type.Base == MTypeBase.AnyNonNull || type.Base == Base && (type.GetType() == typeof(MType) || ReferenceEquals(bare, type.bare)) || Base == MTypeBase.None && IsNullable;
    }

    /// <summary>
    /// Whether two types are the same: those with words and names of the language by these, others only if one is the
    /// other (measured: type {number} = type {number} is false).
    /// </summary>
    internal bool Same(MType type) =>
        IsNullable == type.IsNullable && (ReferenceEquals(bare, type.bare)
            || GetType() == typeof(MType) && type.GetType() == typeof(MType) && Base == type.Base && Name == type.Name);

    /// <summary>
    /// A type for the values of both types (<c>Type.Union</c>). Those of different kinds have only any in common; lists,
    /// records, tables and functions are joined piece by piece.
    /// </summary>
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
        else if (a.Base == MTypeBase.AnyNonNull || b.Base == MTypeBase.AnyNonNull)
            both = AnyNonNull;
        else if (a.Base != b.Base)
            return Any;
        else
            both = (a.NonNullable, b.NonNullable) switch
            {
                (MListType x, MListType y) => Joined(x.Item, y.Item) is var item && item.Same(x.Item) ? x : item.Same(y.Item) ? y : MListType.Of(item),
                (MRecordType x, MRecordType y) => MRecordType.Union(x, y),
                // Tables have no columns that may be missing: only those with the same ones have more in common than to be tables.
                (MTableType x, MTableType y) when x.Columns.Count == y.Columns.Count && x.Columns.All(y.Columns.Contains) =>
                    MRecordType.Union(x.Row, y.Row) is var row && ReferenceEquals(row, y.Row) ? y : ReferenceEquals(row, x.Row) ? x : MTableType.Of(row),
                (MFunctionType x, MFunctionType y) => MFunctionType.Union(x, y),
                (MFunctionType x, not MFunctionType) => x,
                (not MFunctionType, MFunctionType y) => y,
                _ => Plain(a.Base),
            };
        return nullable ? both.Nullable : both;
    }

    /// <summary>The union for pieces of types, however deep these lie in one another.</summary>
    internal static MType Joined(MType a, MType b) => DeepStack.IsLow ? DeepStack.Go(() => Union(a, b), MException.TooDeep) : Union(a, b);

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
    MListType(MType item) : base(MTypeBase.List) => Item = item;

    /// <summary>The type of lists of such items; for items of any type the plain type list.</summary>
    public static MType Of(MType item)
    {
        ArgumentNullException.ThrowIfNull(item);
        return item.Same(Any) ? List : new MListType(item);
    }

    public MType Item { get; }
}

/// <summary>A field in the type of a record, a column in that of a table.</summary>
/// <param name="Type">The type of its values.</param>
/// <param name="IsOptional">Whether a record of the type may lack the field.</param>
public readonly record struct MField(MType Type, bool IsOptional = false);

/// <summary>The type of records with certain fields.</summary>
public sealed class MRecordType : MType
{
    MRecordType(MKeys names, MField[] fields, bool open) : base(MTypeBase.Record) => (Names, this.fields, IsOpen) = (names, fields, open);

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

    /// <summary>
    /// The fields of both: those only the first has, then those of the second. One that only one of them has is optional
    /// (measured: [x = number, y = text] and [x = number] make [optional y = text, x = number]).
    /// </summary>
    internal static MRecordType Union(MRecordType a, MRecordType b)
    {
        if (ReferenceEquals(a, b))
            return a;
        var names = new List<string>();
        var types = new List<MField>();
        foreach (var (name, field) in a.Names.Zip(a.fields))
        {
            if (b.Names.Contains(name))
                continue;
            names.Add(name);
            types.Add(field with { IsOptional = true });
        }
        foreach (var (name, field) in b.Names.Zip(b.fields))
        {
            var at = a.Names.IndexOf(name);
            names.Add(name);
            types.Add(at < 0 ? field with { IsOptional = true } : new MField(Joined(a.fields[at].Type, field.Type), field.IsOptional || a.fields[at].IsOptional));
        }
        // Where nothing else comes out it is one of the two, the second before the first (measured by what a union with them makes of it).
        return Is(b) ? b : Is(a) ? a : new MRecordType(names.Count == b.Names.Count ? b.Names : MKeys.Unique([.. names]), [.. types], a.IsOpen || b.IsOpen);

        bool Is(MRecordType one) => one.IsOpen == (a.IsOpen || b.IsOpen) && one.Names.SequenceEqual(names) && one.fields.Zip(types).All(f => f.First.IsOptional == f.Second.IsOptional && f.First.Type.Same(f.Second.Type));
    }
}

/// <summary>Columns whose values tell the rows of a table apart.</summary>
/// <param name="Columns">The names of the columns.</param>
/// <param name="IsPrimary">Whether it is the first of the table's keys; there is one at most.</param>
public sealed record MTableKey(IReadOnlyList<string> Columns, bool IsPrimary);

/// <summary>The type of tables with certain columns and keys.</summary>
public sealed class MTableType : MType
{
    MTableType(MRecordType row, IReadOnlyList<MTableKey> keys) : base(MTypeBase.Table) => (Row, Keys) = (row, keys);

    public static MTableType Of(MRecordType row, params IReadOnlyList<MTableKey> keys)
    {
        ArgumentNullException.ThrowIfNull(row);
        ArgumentNullException.ThrowIfNull(keys);
        return new MTableType(row, keys);
    }

    /// <summary>The type of a table with columns of any type.</summary>
    public static MTableType OfAny(MKeys columns) => new(MRecordType.OfAny(columns), []);

    /// <summary>What a table is that was given <c>type table</c> for its columns: it has none, and its type says nothing of them.</summary>
    internal static MTableType Unknown { get; } = OfAny(MKeys.Empty);

    /// <summary>The columns as the fields of a row.</summary>
    public MRecordType Row { get; }

    public MKeys Columns => Row.Names;

    public IReadOnlyList<MTableKey> Keys { get; }

    /// <summary>What a database would say of the table (<c>Type.ReplaceTablePartitionKey</c>); null for nothing.</summary>
    internal MValue? PartitionKey { get; private init; }

    /// <summary>The values that tell the parts of the table apart, where it was made of parts (<c>Table.FromPartitions</c>).</summary>
    internal MTable? PartitionValues { get; private init; }

    /// <summary>Without these values, which only the steps know that Excel puts into another order.</summary>
    internal MTableType WithoutPartitionValues => PartitionValues == null ? this : WithPartitionKey(PartitionKey);

    internal MTableType WithKeys(IReadOnlyList<MTableKey> keys) => new(Row, keys) { PartitionKey = PartitionKey, PartitionValues = PartitionValues };

    internal MTableType WithPartitionKey(MValue? key, MTable? values = null) => new(Row, Keys) { PartitionKey = key, PartitionValues = values };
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

    /// <summary>
    /// What two functions have in common. One that takes all the other takes is the union itself, the second before the
    /// first. Else a name both have in a place stays, others give way to p0, p1, … as far as neither has these, and of a
    /// parameter only one has nothing is known but that it may be left out (all measured, questions/m/types.txt).
    /// </summary>
    internal static MFunctionType Union(MFunctionType a, MFunctionType b)
    {
        var result = Joined(a.Result, b.Result);
        var shared = new MType[Math.Min(a.Names.Count, b.Names.Count)];
        for (var i = 0; i < shared.Length; i++)
            shared[i] = Joined(a.Types[i], b.Types[i]);
        if (Covers(b, a))
            return b;
        if (Covers(a, b))
            return a;
        var names = new List<string>();
        var types = new List<MType>(shared);
        for (var i = 0; i < Math.Max(a.Names.Count, b.Names.Count); i++)
        {
            if (i >= shared.Length)
                types.Add(Any);
            var (name, number) = (i < shared.Length && a.Names[i] == b.Names[i] ? a.Names[i] : null, i);
            while (name == null || names.Contains(name))
            {
                name = "p" + (number++).ToString(CultureInfo.InvariantCulture);
                if (a.Names.Contains(name) || b.Names.Contains(name))
                    name = null;
            }
            names.Add(name);
        }
        return new MFunctionType(MKeys.Unique([.. names]), types, Math.Min(a.Required, b.Required), result);

        // What is left of the one's parameters may be left out where it asks for no more than the other.
        bool Covers(MFunctionType one, MFunctionType other) => one.Names.Count >= other.Names.Count && one.Required <= other.Required && one.Result.Same(result)
            && shared.Zip(one.Types).All(t => t.First.Same(t.Second));
    }
}
