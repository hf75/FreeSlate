namespace FreeSlate.Mashup;

/// <summary>The names of a record's fields or a table's columns in their order, each once. Records of one kind share them.</summary>
public sealed class MKeys : IReadOnlyList<string>
{
    readonly string[] names;
    readonly Dictionary<string, int>? places;
    MRecordType? ofAny;

    MKeys(string[] names)
    {
        this.names = names;
        // Few names are found faster one by one.
        if (names.Length <= 6)
            return;
        places = new Dictionary<string, int>(names.Length, StringComparer.Ordinal);
        for (var i = 0; i < names.Length; i++)
            places.TryAdd(names[i], i);
    }

    public static MKeys Empty { get; } = new([]);

    /// <summary>Names in their order; one that comes twice is an error, as it is in M.</summary>
    public static MKeys Of(params IReadOnlyList<string> names)
    {
        ArgumentNullException.ThrowIfNull(names);
        if (names.Count == 0)
            return Empty;
        var seen = new HashSet<string>(names.Count, StringComparer.Ordinal);
        foreach (var name in names)
        {
            if (!seen.Add(name))
                throw MException.Twice(name);
        }
        return new MKeys([.. names]);
    }

    /// <summary>Names of which none comes twice, as whoever gives them knows.</summary>
    internal static MKeys Unique(string[] names) => names.Length == 0 ? Empty : new(names);

    public int Count => names.Length;

    public string this[int index] => names[index];

    /// <summary>The place of a name; -1 where it is not among them. Capital and small letters differ.</summary>
    public int IndexOf(string name)
    {
        if (places != null)
            return places.GetValueOrDefault(name, -1);
        for (var i = 0; i < names.Length; i++)
        {
            if (ReferenceEquals(names[i], name))
                return i;
        }
        for (var i = 0; i < names.Length; i++)
        {
            if (names[i] == name)
                return i;
        }
        return -1;
    }

    public bool Contains(string name) => IndexOf(name) >= 0;

    /// <summary>The names with more behind them, none of which is among them.</summary>
    internal MKeys And(params ReadOnlySpan<string> more) => Unique([.. names, .. more]);

    internal bool Same(MKeys other) => ReferenceEquals(this, other) || names.AsSpan().SequenceEqual(other.names);

    /// <summary>The type of records with these fields of which nothing else is known.</summary>
    internal MRecordType RecordType => ofAny ??= MRecordType.OfAny(this);

    public IEnumerator<string> GetEnumerator() => ((IEnumerable<string>)names).GetEnumerator();

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => names.GetEnumerator();
}

/// <summary>A record: fields with names in an order, each evaluated when it is first read. The rows of tables are records too.</summary>
public sealed class MRecord : MValue
{
    readonly MReference[] fields;
    readonly MMarks? marks;

    /// <param name="names">The names of the fields.</param>
    /// <param name="fields">Their values or what will give them; the record keeps the array.</param>
    public MRecord(MKeys names, params MReference[] fields)
        : this(names, fields, null)
    {
    }

    internal MRecord(MKeys names, MReference[] fields, MMarks? marks)
    {
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(fields);
        if (names.Count != fields.Length)
            throw new ArgumentException("A record needs as many values as names.", nameof(fields));
        (Names, this.fields, this.marks) = (names, fields, marks);
    }

    /// <summary>A record of some fields.</summary>
    public MRecord(params ReadOnlySpan<(string Name, MReference Value)> fields)
    {
        var names = new string[fields.Length];
        this.fields = new MReference[fields.Length];
        for (var i = 0; i < fields.Length; i++)
            (names[i], this.fields[i]) = fields[i];
        Names = MKeys.Of(names);
    }

    public static MRecord Empty { get; } = new(MKeys.Empty);

    /// <summary>A row of a table that is an error itself: so is each of its cells, and the row where it is taken out of its table.</summary>
    internal static MRecord Failed(MKeys names, MException error)
    {
        var cells = new MReference[names.Count];
        Array.Fill(cells, MDelayed.Failed(error));
        return new MRecord(names, cells) { Error = error };
    }

    /// <summary>The error a row of a table is in place of a record; null for all other records.</summary>
    internal MException? Error { get; private init; }

    /// <summary>Whether it describes an error a view means, which nobody passes over (<c>Table.ViewError</c>).</summary>
    internal bool IsOfView { get; init; }

    /// <summary>A row of a table with the same cells under other names of the columns; one that is an error stays one.</summary>
    internal MRecord Under(MKeys names) => Error == null ? new MRecord(names, fields) : Failed(names, Error);

    /// <summary>A row of a table as a value of its own.</summary>
    internal MRecord TakenOut => Error == null ? this : throw Error;

    public MKeys Names { get; }

    public int Count => fields.Length;

    /// <summary>A field by its place, not evaluated by asking for it.</summary>
    public MReference this[int index] => fields[index];

    /// <summary>The value of a field; an error where the record has none of that name.</summary>
    public MValue this[string name] => Names.IndexOf(name) is var i && i >= 0 ? fields[i].Value : throw MException.NoField(this, name);

    /// <summary>The value of a field; null (not the value null) where the record has none of that name.</summary>
    public MValue? Find(string name) => Names.IndexOf(name) is var i && i >= 0 ? fields[i].Value : null;

    internal ReadOnlySpan<MReference> Fields => fields;

    /// <summary>The array of the fields itself, for those who do not change it.</summary>
    internal MReference[] FieldArray => fields;

    public override MKind Kind => MKind.Record;

    protected override MType PlainType => Names.RecordType;

    /// <summary>The types of the fields where they were given some; null where nothing is known of them.</summary>
    internal MRecordType? Types => marks?.Type as MRecordType;

    /// <summary>The type of one of its fields.</summary>
    internal MType TypeOf(int field) => Types is { } types ? types.TypeOf(Names[field]) : MType.Any;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks) => ReferenceEquals(marks, this.marks) ? this : new MRecord(Names, fields, marks);

    /// <summary>The record with the fields of another on top: those of like names replaced, the others added behind.</summary>
    internal MRecord With(MRecord other)
    {
        var typed = Types != null || other.Types != null;
        if (other.Count == 0 && !typed)
            return (MRecord)Bare;
        if (Count == 0 && !typed)
            return (MRecord)other.Bare;
        var names = new List<string>(Names);
        var values = new List<MReference>(fields);
        var types = typed ? Enumerable.Range(0, Count).Select(TypeOf).ToList() : null;
        for (var i = 0; i < other.Count; i++)
        {
            var at = Names.IndexOf(other.Names[i]);
            if (at >= 0)
            {
                values[at] = other[i];
                if (types != null)
                    types[at] = other.TypeOf(i);
            }
            else
            {
                names.Add(other.Names[i]);
                values.Add(other[i]);
                types?.Add(other.TypeOf(i));
            }
        }
        var keys = names.Count == Count ? Names : MKeys.Unique([.. names]);
        return new MRecord(keys, [.. values], types == null ? null : MMarks.Of(MRecordType.Of(keys, [.. types]), null));
    }
}
