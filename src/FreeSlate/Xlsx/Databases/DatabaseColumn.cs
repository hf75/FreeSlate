using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Databases;

/// <summary>What the values of a database's column are.</summary>
public enum DatabaseType
{
    /// <summary>Texts.</summary>
    Text,
    /// <summary>Whole numbers.</summary>
    Whole,
    /// <summary>Numbers with so many decimal places as the column says, kept to the last of them.</summary>
    Decimal,
    /// <summary>Numbers of any size, kept to some fifteen digits.</summary>
    Real,
    /// <summary>Yes or no.</summary>
    Logical,
    /// <summary>Days.</summary>
    Date,
    /// <summary>Times of a day.</summary>
    Time,
    /// <summary>Days with a time.</summary>
    Moment,
    /// <summary>Bytes: pictures and whatever else a program puts there.</summary>
    Bytes,
}

/// <summary>A column of a database's table, or of what a query or a statement gives.</summary>
public sealed record DatabaseColumn
{
    internal DatabaseColumn(string name, DatabaseType type, int digits = 0, int length = 0, bool key = false) => (Name, Type, Digits, Length, IsKey) = (name, type, digits, length, key);

    /// <summary>The column's name.</summary>
    public string Name { get; internal init; }

    /// <summary>What its values are.</summary>
    public DatabaseType Type { get; internal init; }

    /// <summary>The decimal places of its numbers.</summary>
    public int Digits { get; internal init; }

    /// <summary>How long its texts may be, or how many digits its numbers have; 0 where the database does not say.</summary>
    public int Length { get; internal init; }

    /// <summary>Whether it tells the rows of its table apart, alone or together with others.</summary>
    public bool IsKey { get; internal init; }

    /// <summary>Whether every row must have a value in it.</summary>
    public bool IsRequired { get; internal init; }

    /// <summary>Whether the database counts its values itself.</summary>
    public bool IsCounted { get; internal init; }

    /// <summary>The value a new row has, as the database's statement writes it ('red', 0, CURRENT_DATE); null for none.</summary>
    public string? Default { get; internal init; }

    /// <summary>What its author remarked on it; null for nothing.</summary>
    public string? Description { get; internal init; }

    /// <summary>The expression its values are worked out by, which are not kept; null for a column with values of its own.</summary>
    public string? Formula { get; internal init; }

    /// <summary>The type by the name the database has for it.</summary>
    internal string Kind { get; init; } = "";

    /// <summary>Whether its decimal numbers always have all their places, zeros at the end and all, as Firebird keeps them; HSQLDB keeps them as they were put in.</summary>
    internal bool IsFilled { get; init; }

    /// <summary>The number format its table shows its values in, where that is another than the one of their type: fields of forms take it over.</summary>
    internal NumberFormat? Format { get; init; }
}
