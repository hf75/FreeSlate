namespace FreeSlate.Xlsx.Model;

/// <summary>What is wrong with a formula or a query in DAX.</summary>
public enum DaxError
{
    /// <summary>The text cannot be read.</summary>
    Syntax,

    /// <summary>A table, column, measure, variable or function of the name is not there, or two could be meant.</summary>
    Name,

    /// <summary>A function has the wrong number or kind of arguments, or stands where it may not stand.</summary>
    Meaning,

    /// <summary>Calculated columns, tables or measures need each other in a circle.</summary>
    Circle,

    /// <summary>
    /// The formula is right, but its values are not: a text that is no number, several values where one is expected. A cell of a pivot
    /// table or a cube function shows it as an error value; all other kinds mean that the formula gives nothing anywhere.
    /// </summary>
    Value,

    /// <summary>The engine knows the function but cannot calculate it.</summary>
    Missing,

    /// <summary>A limit of the run was passed: rows, depth or time.</summary>
    Limit,
}

/// <summary>A formula or a query in DAX that gives no result: the reason, and where in its text.</summary>
public sealed class DaxException : InvalidOperationException
{
    public DaxException(DaxError error, string message, int position = -1, int length = 0) : base(message) =>
        (Error, Position, Length) = (error, position, length);

    public DaxError Error { get; }

    /// <summary>Where in the formula the fault lies, counted from 0; -1 where no place can be named.</summary>
    public int Position { get; private set; }

    /// <summary>How many characters from there on are meant.</summary>
    public int Length { get; private set; }

    /// <summary>The measure, column or table in whose formula the place is, as it is written ("[Total]"); null for the text that was given.</summary>
    public string? Object { get; private set; }

    /// <summary>
    /// Whether it may be the fault of one row or cell alone: where many are calculated at once, each is then looked at by itself. All kinds but a
    /// limit that is passed are, also those no formula can catch: a row another part of the formula leaves out does not have them.
    /// </summary>
    internal bool IsOfOne => Error != DaxError.Limit;

    /// <summary>Whether a limit was met that many cells reach together and a few of them maybe do not.</summary>
    internal bool IsOfMany => Error == DaxError.Limit;

    /// <summary>Says where it happened, for a reason that was found without a place; the innermost place stays.</summary>
    internal DaxException At(int position, int length)
    {
        if (Position < 0 && Object == null)
            (Position, Length) = (position, length);
        return this;
    }

    /// <summary>Says in whose formula the place is.</summary>
    internal DaxException In(string name)
    {
        Object ??= name;
        return this;
    }
}
