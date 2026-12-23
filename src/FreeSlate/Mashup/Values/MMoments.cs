namespace FreeSlate.Mashup;

/// <summary>A date without a time.</summary>
public class MDate : MValue
{
    public MDate(DateOnly date) => Date = date;

    public DateOnly Date { get; }

    /// <summary>Midnight of the day.</summary>
    internal DateTime Start => Date.ToDateTime(TimeOnly.MinValue);

    public override MKind Kind => MKind.Date;

    protected override MType PlainType => MType.Date;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MDate(Date) : new Other(Date, marks);

    sealed class Other(DateOnly date, MMarks marks) : MDate(date)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A time of the day: what has passed since midnight, up to the full 24 hours.</summary>
public class MTime : MValue
{
    public MTime(TimeSpan sinceMidnight)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(sinceMidnight, TimeSpan.Zero);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(sinceMidnight, TimeSpan.FromDays(1));
        SinceMidnight = sinceMidnight;
    }

    /// <summary>The time a number of ticks stands for, whole days left out.</summary>
    internal static MTime Around(long ticks)
    {
        ticks %= TimeSpan.TicksPerDay;
        return new MTime(new TimeSpan(ticks < 0 ? ticks + TimeSpan.TicksPerDay : ticks));
    }

    public TimeSpan SinceMidnight { get; }

    public override MKind Kind => MKind.Time;

    protected override MType PlainType => MType.Time;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MTime(SinceMidnight) : new Other(SinceMidnight, marks);

    sealed class Other(TimeSpan sinceMidnight, MMarks marks) : MTime(sinceMidnight)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A date with a time.</summary>
public class MDateTime : MValue
{
    public MDateTime(DateTime moment) => Moment = DateTime.SpecifyKind(moment, DateTimeKind.Unspecified);

    public DateTime Moment { get; }

    public override MKind Kind => MKind.DateTime;

    protected override MType PlainType => MType.DateTime;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MDateTime(Moment) : new Other(Moment, marks);

    sealed class Other(DateTime moment, MMarks marks) : MDateTime(moment)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A date with a time and how far that lies from universal time.</summary>
public class MDateTimeZone : MValue
{
    public MDateTimeZone(DateTimeOffset moment) => Moment = moment;

    public DateTimeOffset Moment { get; }

    public override MKind Kind => MKind.DateTimeZone;

    protected override MType PlainType => MType.DateTimeZone;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MDateTimeZone(Moment) : new Other(Moment, marks);

    sealed class Other(DateTimeOffset moment, MMarks marks) : MDateTimeZone(moment)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>A length of time.</summary>
public class MDuration : MValue
{
    public MDuration(TimeSpan length) => Length = length;

    public TimeSpan Length { get; }

    public override MKind Kind => MKind.Duration;

    protected override MType PlainType => MType.Duration;

    internal override MValue Marked(MMarks? marks) => marks == null ? new MDuration(Length) : new Other(Length, marks);

    sealed class Other(TimeSpan length, MMarks marks) : MDuration(length)
    {
        internal override MMarks Marks => marks;
    }
}

/// <summary>Bytes: the content of a file, or what a formula makes of numbers and texts. They may be read only when asked for.</summary>
public class MBinary : MValue
{
    readonly Func<byte[]>? read;
    byte[]? bytes;
    MMarks? marks;

    public MBinary(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        this.bytes = bytes;
    }

    /// <summary>Bytes that are read the first time somebody asks for them.</summary>
    public MBinary(Func<byte[]> read)
    {
        ArgumentNullException.ThrowIfNull(read);
        this.read = read;
    }

    /// <summary>The bytes; not to be changed.</summary>
    public byte[] Bytes => bytes ??= read!();

    /// <summary>How many bytes there are.</summary>
    internal virtual MValue Length => MNumber.Of(Bytes.Length);

    /// <summary>A piece of the bytes, shorter where they end before it does; all from a place on where the number is null.</summary>
    internal virtual MBinary Range(int from, int? count)
    {
        var start = Math.Min(from, Bytes.Length);
        return new MBinary(Bytes[start..(start + Math.Min(count ?? int.MaxValue, Bytes.Length - start))]);
    }

    public override MKind Kind => MKind.Binary;

    protected override MType PlainType => MType.Binary;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks)
    {
        var other = (MBinary)MemberwiseClone();
        other.marks = marks;
        return other;
    }
}
