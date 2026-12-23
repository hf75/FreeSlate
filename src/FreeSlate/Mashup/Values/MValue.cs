namespace FreeSlate.Mashup;

/// <summary>The kinds of values M has.</summary>
public enum MKind
{
    Null, Logical, Number, Time, Date, DateTime, DateTimeZone, Duration, Text, Binary, Type, List, Record, Table, Function,
}

/// <summary>
/// What gives a value when it is asked for one: a value itself, or an expression that is evaluated the first time
/// somebody looks. The items of lists, the fields of records and the cells of tables are such references, so an error
/// in one of them is raised where it is read and not before.
/// </summary>
public abstract class MReference
{
    /// <summary>The value; evaluated now if it was not yet. Throws <see cref="MException"/> where there is an error in its place.</summary>
    public abstract MValue Value { get; }
}

/// <summary>
/// A value of Power Query's formula language. Values never change. Each has a kind, a type, which is the plain one of its
/// kind unless it was given another, and a record of metadata, which is empty unless it was given one.
/// </summary>
public abstract class MValue : MReference
{
    public sealed override MValue Value => this;

    public abstract MKind Kind { get; }

    /// <summary>What was given to the value beyond what it is; null for most.</summary>
    internal virtual MMarks? Marks => null;

    /// <summary>The value's type (<c>Value.Type</c>).</summary>
    public MType Type => Marks?.Type ?? PlainType;

    /// <summary>The type of a value nobody gave another.</summary>
    protected abstract MType PlainType { get; }

    /// <summary>The value's metadata (<c>Value.Metadata</c>): a record, empty for most.</summary>
    public MRecord Metadata => Marks?.Metadata ?? MRecord.Empty;

    public bool IsNull => Kind == MKind.Null;

    /// <summary>The same value with other metadata in place of its own; null or an empty record for none.</summary>
    public MValue WithMetadata(MRecord? metadata)
    {
        if (metadata is { Count: 0 })
            metadata = null;
        return ReferenceEquals(metadata, Marks?.Metadata) ? this : Marked(MMarks.Of(Marks?.Type, metadata));
    }

    /// <summary>The same value with another type; whether the type fits the value is for the caller to know.</summary>
    internal MValue WithType(MType? type) => ReferenceEquals(type, Marks?.Type) ? this : Marked(MMarks.Of(type, Marks?.Metadata));

    /// <summary>The value with these marks and no others; null for none.</summary>
    internal abstract MValue Marked(MMarks? marks);

    /// <summary>The value without type and metadata of its own.</summary>
    internal MValue Bare => Marks == null ? this : Marked(null);

    /// <summary>The name of the value's kind as messages of errors say it.</summary>
    internal string KindName => Kind.ToString();

    /// <summary>The value as M would write it, shortened; for people who look at it, not for programs.</summary>
    public override string ToString() => MWriter.Short(this);
}

/// <summary>What a value may be given: a type other than the plain one of its kind, and metadata.</summary>
sealed class MMarks
{
    MMarks(MType? type, MRecord? metadata) => (Type, Metadata) = (type, metadata);

    public MType? Type { get; }
    public MRecord? Metadata { get; }

    public static MMarks? Of(MType? type, MRecord? metadata) => type == null && metadata == null ? null : new MMarks(type, metadata);
}

/// <summary>The value null: nothing, or nothing known.</summary>
public class MNull : MValue
{
    MNull()
    {
    }

    public new static MNull Value { get; } = new();

    public override MKind Kind => MKind.Null;

    protected override MType PlainType => MType.Null;

    internal override MValue Marked(MMarks? marks) => marks == null ? Value : new Other(marks);

    sealed class Other(MMarks marks) : MNull
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A logical value: true or false.</summary>
public class MLogical : MValue
{
    MLogical(bool value) => IsTrue = value;

    public static MLogical True { get; } = new(true);
    public static MLogical False { get; } = new(false);

    public static MLogical Of(bool value) => value ? True : False;

    public bool IsTrue { get; }

    public override MKind Kind => MKind.Logical;

    protected override MType PlainType => MType.Logical;

    internal override MValue Marked(MMarks? marks) => marks == null ? Of(IsTrue) : new Other(IsTrue, marks);

    sealed class Other(bool value, MMarks marks) : MLogical(value)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A text: a sequence of UTF-16 characters, compared one by one.</summary>
public class MText : MValue
{
    MText(string text) => Text = text;

    public static MText Empty { get; } = new("");

    public static MText Of(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return text.Length == 0 ? Empty : new MText(text);
    }

    /// <summary>A text, or null where there is none.</summary>
    internal static MValue OrNull(string? text) => text == null ? MNull.Value : Of(text);

    public string Text { get; }

    public override MKind Kind => MKind.Text;

    protected override MType PlainType => MType.Text;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MText(Text) : new Other(Text, marks);

    sealed class Other(string text, MMarks marks) : MText(text)
    {
        internal override MMarks Marks => marks;
    }
}
