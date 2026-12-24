namespace FreeSlate.Mashup;

/// <summary>
/// An error of a formula: raised by an operator, a function or the word error, caught by try. It carries a record with a
/// reason ("Expression.Error", "DataFormat.Error"), a message and a detail, mostly the value that was wrong.
/// </summary>
public sealed class MException : Exception
{
    static readonly MKeys Keys = MKeys.Unique(["Reason", "Message", "Detail", "Message.Format", "Message.Parameters", "ErrorCode"]);
    static readonly MMarks? Types = MMarks.Of(MRecordType.Of(Keys, [MType.Text, MType.Text.Nullable, MType.Any, MType.Text.Nullable, MType.List.Nullable, MType.Text.Nullable]), null);

    MRecord? record;

    public MException(string reason, string message, MValue? detail = null)
        : base(message) => (Reason, Detail) = (reason, detail ?? MNull.Value);

    /// <summary>An error with a record the formula itself gave.</summary>
    internal MException(string reason, string? message, MValue detail, MRecord record)
        : base(message ?? "") => (Reason, Detail, this.record) = (reason, detail, record);

    /// <summary>What sort of error it is.</summary>
    public string Reason { get; }

    /// <summary>What was wrong, where that is known: the value, or a record that says more.</summary>
    public MValue Detail { get; }

    /// <summary>The error as formulas see it: a record with the fields Reason, Message, Detail, Message.Format, Message.Parameters and ErrorCode.</summary>
    public MRecord Error => record ??= RecordOf(MText.Of(Reason), MText.Of(Message), Detail, MText.Of(Message), MNull.Value, MNull.Value);

    internal static MRecord RecordOf(MReference reason, MReference message, MReference detail, MReference format, MReference parameters, MReference code) =>
        new(Keys, [reason, message, detail, format, parameters, code], Types);

    /// <summary>
    /// Whether the formula cannot catch the error with try: functions that call each other without end would do nothing
    /// but call on. Excel's evaluation ends with such an error too.
    /// </summary>
    internal bool EndsRun { get; private init; }

    /// <summary>Whether a view was to end in the error, so that the step is not done without it (<c>Table.ViewError</c>).</summary>
    internal bool IsOfView { get; init; }

    // --- The errors the language itself raises -------------------------------------------------------------------

    internal const string ExpressionError = "Expression.Error";
    internal const string DataFormatError = "DataFormat.Error";

    internal static MException Expression(string message, MValue? detail = null) => new(ExpressionError, message, detail);

    internal static MException Format(string message, MValue? detail = null) => new(DataFormatError, message, detail);

    /// <summary>A value has another kind than is asked for.</summary>
    internal static MException NotOfType(MValue value, MType type) =>
        Expression($"The value {MWriter.Short(value)} cannot be converted to the type {MWriter.TypeText(type)}.", new MRecord(("Value", value), ("Type", type)));

    internal static MException NoField(MValue record, string name) => Expression($"The record has no field \"{name}\".", record);

    internal static MException NoColumn(string name) => Expression($"The table has no column \"{name}\".", MText.Of(name));

    /// <summary>A name comes twice where each stands for one thing.</summary>
    internal static MException Twice(string name) => Expression($"The name \"{name}\" comes twice.", new MRecord(("Name", MText.Of(name)), ("Value", MNull.Value)));

    internal static MException Operator(string sign, MValue left, MValue right) =>
        Expression($"The operator {sign} does not take the kinds {left.KindName} and {right.KindName}.", new MRecord(("Operator", MText.Of(sign)), ("Left", left), ("Right", right)));

    internal static MException Operator(string sign, MValue value) =>
        Expression($"The operator {sign} does not take the kind {value.KindName}.", new MRecord(("Operator", MText.Of(sign)), ("Value", value)));

    internal static MException Cyclic() => Expression("A value was needed to work out itself.");

    internal static MException NoMemory() => new(ExpressionError, "The formula needs more memory than there is.") { EndsRun = true };

    /// <summary>A source wants to know who asks, or does not let the user in: Excel ends the run with it and shows its dialog for permissions.</summary>
    internal static MException NotLetIn(string message, MValue detail) => new("DataSource.Error", message, detail) { EndsRun = true };

    internal static MException NoPart(string key) => new("Formula.Firewall", $"\"{key}\" is no part of a query that was taken apart.") { EndsRun = true };

    internal static MException TooDeep() => new(ExpressionError, "The functions call each other too deeply.") { EndsRun = true };
}
