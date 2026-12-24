using System.Globalization;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// A value in a step the editor writes: a text, a number, a logical value, a date, a time, nothing (null), or an expression, as
/// the name of a parameter (<see cref="Expression"/>). Plain values are turned into one by themselves: "Berlin", 5, true.
/// </summary>
public readonly struct StepValue
{
    StepValue(object? value, string? expression = null) => (this.value, this.expression) = (value, expression);

    readonly object? value;
    readonly string? expression;

    /// <summary>Nothing: null.</summary>
    public static StepValue Null => default;

    /// <summary>What an expression of the language M gives: the name of a parameter or of another query, a calculation.</summary>
    /// <exception cref="InvalidOperationException">The text is no expression.</exception>
    public static StepValue Expression(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        try
        {
            MashupParser.ReadExpression(text);
        }
        catch (MashupSyntaxException wrong)
        {
            throw new InvalidOperationException($"The text is no expression of the language M. {wrong.Message}", wrong);
        }
        return new(null, text);
    }

    /// <summary>The value of a parameter, or of another query.</summary>
    public static StepValue Of(Query query)
    {
        ArgumentNullException.ThrowIfNull(query);
        return new(null, MashupNames.Text(query.Name));
    }

    public static implicit operator StepValue(string? value) => new(value);
    public static implicit operator StepValue(double value) => new(MNumber.Of(value));
    public static implicit operator StepValue(decimal value) => new(MNumber.Of(value));
    public static implicit operator StepValue(long value) => new(MNumber.Of(value));
    public static implicit operator StepValue(int value) => new(MNumber.Of(value));
    public static implicit operator StepValue(bool value) => new(MLogical.Of(value));
    public static implicit operator StepValue(DateTime value) => new(value);
    public static implicit operator StepValue(DateOnly value) => new(value);
    public static implicit operator StepValue(TimeOnly value) => new(value);
    public static implicit operator StepValue(DateTimeOffset value) => new(value);
    public static implicit operator StepValue(TimeSpan value) => new(value);

    internal bool IsNull => value == null && expression == null;

    internal bool IsText => value is string;

    /// <summary>How the value stands in a formula, beside a column of a type: a day beside a column of dates is a date, beside one of dates and times one of these.</summary>
    internal string In(SourceType column) => expression ?? (value switch
    {
        null => "null",
        string text => MWriter.TextText(text),
        MValue plain => MWriter.Constant(plain),
        DateTime moment when column == SourceType.Date && moment.TimeOfDay == default => Day(DateOnly.FromDateTime(moment)),
        DateTime moment when column == SourceType.DateTimeZone => Zoned(new DateTimeOffset(DateTime.SpecifyKind(moment, DateTimeKind.Unspecified), TimeSpan.Zero)),
        DateTime moment => $"#datetime({Of(moment)}, {Of(moment.TimeOfDay)})",
        DateOnly day when column == SourceType.DateTime => $"#datetime({Of(day.ToDateTime(default))}, 0, 0, 0)",
        DateOnly day => Day(day),
        TimeOnly time => $"#time({Of(time.ToTimeSpan())})",
        DateTimeOffset moment => Zoned(moment),
        TimeSpan length => MWriter.Constant(new MDuration(length)),
        _ => throw new InvalidOperationException($"The value {value} cannot stand in a formula."),
    });

    /// <summary>The same where nothing is known of a column.</summary>
    internal string Text => In(SourceType.Any);

    static string Day(DateOnly day) => $"#date({Of(day.ToDateTime(default))})";

    static string Zoned(DateTimeOffset moment) => string.Create(CultureInfo.InvariantCulture, $"#datetimezone({Of(moment.DateTime)}, {Of(moment.TimeOfDay)}, {moment.Offset.Hours}, {moment.Offset.Minutes})");

    static string Of(DateTime day) => string.Create(CultureInfo.InvariantCulture, $"{day.Year}, {day.Month}, {day.Day}");

    static string Of(TimeSpan time) => string.Create(CultureInfo.InvariantCulture, $"{time.Hours}, {time.Minutes}, {time.Ticks % TimeSpan.TicksPerMinute / (decimal)TimeSpan.TicksPerSecond:0.#######}");
}

/// <summary>The types the query editor offers for a column.</summary>
public enum QueryColumnType
{
    Any,
    Text,
    /// <summary>A decimal number.</summary>
    Number,
    WholeNumber,
    /// <summary>A decimal number with four fixed decimals, money for instance.</summary>
    Currency,
    Percentage,
    Logical,
    Date,
    DateTime,
    DateTimeZone,
    Time,
    Duration,
    Binary,
}

/// <summary>A span of the calendar or the clock in the conditions of dates (<see cref="StepCondition.InPrevious"/>).</summary>
public enum StepPeriod
{
    Year,
    Quarter,
    Month,
    Week,
    Day,
    Hour,
    Minute,
    Second,
}

/// <summary>A condition on the values of a column, as the filters and conditional columns of the query editor offer them.</summary>
public sealed class StepCondition
{
    StepCondition(Func<string, SourceType, string> of, bool isJoined = false) => (this.of, IsJoined) = (of, isJoined);

    readonly Func<string, SourceType, string> of;

    /// <summary>What the condition is made of besides the values of the row: the least or greatest value of the column; null for nothing.</summary>
    internal (string Name, string Function)? Extreme { get; private init; }

    /// <summary>Whether it consists of others joined by a word.</summary>
    internal bool IsJoined { get; }

    /// <summary>The condition as a formula has it.</summary>
    /// <param name="field">The value of the row: [Count].</param>
    /// <param name="type">What the values of the column are.</param>
    internal string Of(string field, SourceType type) => of(field, type);

    static StepCondition Compare(string sign, StepValue value) => new((field, type) => $"{field} {sign} {value.In(type)}");

    static StepCondition Ask(string function, StepValue value, bool isNot = false) => new((field, type) => $"{(isNot ? "not " : "")}{function}({field}, {value.In(type)})");

    /// <summary>Equal to a value.</summary>
    public static StepCondition Is(StepValue value) => Compare("=", value);

    /// <summary>Not equal to a value.</summary>
    public static StepCondition IsNot(StepValue value) => Compare("<>", value);

    public static StepCondition Greater(StepValue value) => Compare(">", value);
    public static StepCondition GreaterOrEqual(StepValue value) => Compare(">=", value);
    public static StepCondition Less(StepValue value) => Compare("<", value);
    public static StepCondition LessOrEqual(StepValue value) => Compare("<=", value);

    /// <summary>From one value to another, both of them included.</summary>
    public static StepCondition Between(StepValue least, StepValue greatest) => GreaterOrEqual(least).And(LessOrEqual(greatest));

    /// <summary>Texts that begin with another one.</summary>
    public static StepCondition BeginsWith(StepValue text) => Ask("Text.StartsWith", text);
    public static StepCondition DoesNotBeginWith(StepValue text) => Ask("Text.StartsWith", text, true);
    public static StepCondition EndsWith(StepValue text) => Ask("Text.EndsWith", text);
    public static StepCondition DoesNotEndWith(StepValue text) => Ask("Text.EndsWith", text, true);
    public static StepCondition Contains(StepValue text) => Ask("Text.Contains", text);
    public static StepCondition DoesNotContain(StepValue text) => Ask("Text.Contains", text, true);

    /// <summary>Nothing (null), and texts without a letter too ("Remove Empty" leaves out what this finds).</summary>
    public static StepCondition IsEmpty { get; } = new((field, type) => type is SourceType.Text or SourceType.Any ? $"{field} = null or {field} = \"\"" : $"{field} = null", true);

    /// <summary>Anything but nothing ("Remove Empty").</summary>
    public static StepCondition IsNotEmpty { get; } = new((field, type) => type is SourceType.Text or SourceType.Any ? $"{field} <> null and {field} <> \"\"" : $"{field} <> null", true);

    /// <summary>In this year, month, day … by the clock when the query is evaluated.</summary>
    public static StepCondition InCurrent(StepPeriod period) => new((field, _) => $"{Library(period)}.IsInCurrent{period}({field})");

    /// <summary>In the next one, or the next ones.</summary>
    public static StepCondition InNext(StepPeriod period, int count = 1) => Near("Next", period, count);

    /// <summary>In the last one, or the last ones, this one not among them.</summary>
    public static StepCondition InPrevious(StepPeriod period, int count = 1) => Near("Previous", period, count);

    static StepCondition Near(string word, StepPeriod period, int count)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1);
        return new((field, _) => count == 1 ? $"{Library(period)}.IsIn{word}{period}({field})" : string.Create(CultureInfo.InvariantCulture, $"{Library(period)}.IsIn{word}N{period}s({field}, {count})"));
    }

    static string Library(StepPeriod period) => period >= StepPeriod.Hour ? "DateTime" : "Date";

    /// <summary>From the first day of this year until today.</summary>
    public static StepCondition YearToDate { get; } = new((field, _) => $"Date.IsInYearToDate({field})");

    /// <summary>The rows with the least value of the column: "Is Earliest".</summary>
    public static StepCondition IsEarliest { get; } = new((field, _) => $"{field} = earliest") { Extreme = ("earliest", "List.Min") };

    /// <summary>The rows with the greatest value of the column: "Is Latest".</summary>
    public static StepCondition IsLatest { get; } = new((field, _) => $"{field} = latest") { Extreme = ("latest", "List.Max") };

    /// <summary>Both conditions.</summary>
    public StepCondition And(StepCondition other) => Join("and", other);

    /// <summary>One of the conditions.</summary>
    public StepCondition Or(StepCondition other) => Join("or", other);

    StepCondition Join(string word, StepCondition other)
    {
        ArgumentNullException.ThrowIfNull(other);
        if (Extreme != null || other.Extreme != null)
            throw new InvalidOperationException("The rows with the least or the greatest value are a filter of its own.");
        return new((field, type) => $"{Part(this, field, type)} {word} {Part(other, field, type)}", true);

        static string Part(StepCondition one, string field, SourceType type) => one.IsJoined ? $"({one.of(field, type)})" : one.of(field, type);
    }
}
