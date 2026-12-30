using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>How a value is compared with one value or with two.</summary>
public enum ComparisonOperator
{
    Between,
    NotBetween,
    Equal,
    NotEqual,
    GreaterThan,
    LessThan,
    GreaterThanOrEqual,
    LessThanOrEqual,
}

/// <summary>What a cell may be given.</summary>
public enum ValidationKind
{
    /// <summary>Anything; the rule only has a message to show.</summary>
    Any,
    /// <summary>Whole numbers.</summary>
    Whole,
    /// <summary>Numbers.</summary>
    Decimal,
    /// <summary>One of a list.</summary>
    List,
    Date,
    Time,
    /// <summary>Texts of a length.</summary>
    TextLength,
    /// <summary>What a formula says yes to.</summary>
    Custom,
}

/// <summary>What the input method for East Asian writing is switched to when a cell with the rule is selected.</summary>
public enum InputMethod
{
    /// <summary>It stays as it is.</summary>
    Unchanged,
    On,
    Off,
    Disabled,
    Hiragana,
    FullKatakana,
    HalfKatakana,
    FullAlpha,
    HalfAlpha,
    FullHangul,
    HalfHangul,
}

/// <summary>What happens when a cell is given what its rule does not allow.</summary>
public enum ValidationStyle
{
    /// <summary>It is refused.</summary>
    Stop,
    /// <summary>The user is asked whether to keep it.</summary>
    Warning,
    /// <summary>The user is told, and it stays.</summary>
    Information,
}

/// <summary>
/// A rule for what cells may be given, as Excel's Data Validation has it: what is allowed, the message shown when a cell
/// is selected and the one shown when it is given something else. Formulas are written for the first cell of the cells
/// the rule is given to, and read from each cell as a copied formula would.
/// </summary>
public sealed record DataValidation
{
    public ValidationKind Kind { get; init; }
    public ComparisonOperator Operator { get; init; }

    /// <summary>What the value is compared with, as the file writes it: a number, a formula without its equals sign, for a list a text in quotes ("\"One,Two\"") or a range ("$D$1:$D$5").</summary>
    public string? First { get; init; }

    /// <summary>The second bound of Between and NotBetween.</summary>
    public string? Second { get; init; }

    public ValidationStyle Style { get; init; }

    /// <summary>Whether an empty cell is allowed.</summary>
    public bool IgnoreBlank { get; init; } = true;

    /// <summary>Whether a list is offered at the cell.</summary>
    public bool DropDown { get; init; } = true;

    public bool ShowError { get; init; } = true;
    public string? ErrorTitle { get; init; }
    public string? ErrorMessage { get; init; }
    public bool ShowPrompt { get; init; } = true;
    public string? PromptTitle { get; init; }
    public string? PromptMessage { get; init; }

    public InputMethod InputMethod { get; init; }

    /// <summary>Whole numbers. A bound may be a formula ("=B1*2").</summary>
    public static DataValidation Whole(ComparisonOperator comparison, CellValue first, CellValue second = default) => Compared(ValidationKind.Whole, comparison, first, second);

    public static DataValidation Decimal(ComparisonOperator comparison, CellValue first, CellValue second = default) => Compared(ValidationKind.Decimal, comparison, first, second);

    /// <summary>Dates, by the numbers cells hold for them or by a formula ("=TODAY()", "=DATE(2027,1,1)").</summary>
    public static DataValidation Date(ComparisonOperator comparison, CellValue first, CellValue second = default) => Compared(ValidationKind.Date, comparison, first, second);

    /// <summary>Times of the day, as parts of it (0.5 is noon) or a formula.</summary>
    public static DataValidation Time(ComparisonOperator comparison, CellValue first, CellValue second = default) => Compared(ValidationKind.Time, comparison, first, second);

    /// <summary>Texts of so many characters.</summary>
    public static DataValidation TextLength(ComparisonOperator comparison, CellValue first, CellValue second = default) => Compared(ValidationKind.TextLength, comparison, first, second);

    /// <summary>One of the texts given. Entries with a comma Excel knows since its version of 2013; for older ones they are two.</summary>
    public static DataValidation List(params string[] items)
    {
        ArgumentNullException.ThrowIfNull(items);
        if (items.Length == 0 || items.All(string.IsNullOrEmpty))
            throw new ArgumentException("A list has an entry at least.", nameof(items));
        return new()
        {
            Kind = ValidationKind.List, First = Literal(string.Join(",", items)),
            Listed = items.Any(i => i.Contains(',')) ? string.Join(",", items.Select(i => i.AsSpan().ContainsAny(',', '"') ? Literal(i) : i)) : null,
        };
    }

    /// <summary>
    /// The entries of a list that is given as a text; none for a list that comes from cells (<see cref="Worksheet.Choices"/>
    /// tells what those offer) and for rules of other kinds.
    /// </summary>
    public IReadOnlyList<string> Entries
    {
        get
        {
            if (Kind != ValidationKind.List || First is not ['"', .., '"'])
                return [];
            if (Listed is not { } listed)
                return [.. First[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Split(',').Select(e => e.Trim())];
            var entries = new List<string>();
            for (var at = 0; at <= listed.Length;)
            {
                var entry = new StringBuilder();
                if (at < listed.Length && listed[at] == '"')
                {
                    // Between quotes, which stand doubled within.
                    for (at++; at < listed.Length && (listed[at] != '"' || at + 1 < listed.Length && listed[at + 1] == '"'); at++)
                    {
                        if (listed[at] == '"')
                            at++;
                        entry.Append(listed[at]);
                    }
                    at++;
                }
                for (; at < listed.Length && listed[at] != ','; at++)
                    entry.Append(listed[at]);
                at++;
                entries.Add(entry.ToString().Trim());
            }
            return entries;
        }
    }

    /// <summary>The entries of a list as newer files say them where one has a comma: the comma between them, such an entry in quotes. Null where none has.</summary>
    internal string? Listed { get; init; }

    /// <summary>
    /// The namespace such entries stand in, and its prefix: Excel's own, or this engine's for more than 255 characters of them. Excel writes those too, but does not open the
    /// workbook again (measured); in this engine's namespace it opens, and takes the entries apart at their commas as older versions do.
    /// </summary>
    internal static (string Prefix, string Name) ListSpace(string listed) =>
        listed.Length > 255 ? ("fs", "urn:freeslate:sheet") : ("x12ac", "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac");

    /// <summary>One of the values of cells: a range ("=$D$1:$D$5", "=Lists!$A$1:$A$9"), a name ("=Colors") or a formula that gives one.</summary>
    public static DataValidation ListFrom(string formula) => new() { Kind = ValidationKind.List, First = Bare(formula) };

    /// <summary>What a formula says yes to ("=COUNTIF($A$1:$A$10,A1)=1").</summary>
    public static DataValidation Custom(string formula) => new() { Kind = ValidationKind.Custom, First = Bare(formula) };

    /// <summary>Anything, with a message shown when a cell is selected.</summary>
    public static DataValidation Message(string message, string? title = null) => new() { PromptMessage = message, PromptTitle = title };

    static DataValidation Compared(ValidationKind kind, ComparisonOperator comparison, CellValue first, CellValue second) =>
        new() { Kind = kind, Operator = comparison, First = Written(first), Second = comparison is ComparisonOperator.Between or ComparisonOperator.NotBetween ? Written(second) : null };

    static string Bare(string formula)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(formula);
        return formula.StartsWith('=') ? formula[1..] : formula;
    }

    /// <summary>A value as a formula writes it; a text that begins with an equals sign is a formula itself.</summary>
    internal static string Written(CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
        ValueKind.Text => value.Text.StartsWith('=') ? value.Text[1..] : Literal(value.Text),
        _ => "0",
    };

    internal static string Literal(string text) => "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";

    /// <summary>What is wrong with a rule Excel would not take; null where it is fine (measured: a list without an entry, a highest value below the lowest).</summary>
    internal string? Fault()
    {
        if (Kind == ValidationKind.Any)
            return null;
        if (string.IsNullOrWhiteSpace(First) || First == "\"\"")
            return "The rule says nothing to compare with.";
        var two = Kind is not (ValidationKind.List or ValidationKind.Custom) && Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween;
        if (two && string.IsNullOrWhiteSpace(Second))
            return "The rule needs a second value.";
        if (two && double.TryParse(First, NumberStyles.Float, CultureInfo.InvariantCulture, out var low) && double.TryParse(Second, NumberStyles.Float, CultureInfo.InvariantCulture, out var high) && low > high)
            return "The lowest value lies above the highest.";
        if (ErrorTitle?.Length > 32 || PromptTitle?.Length > 32 || ErrorMessage?.Length > 255 || PromptMessage?.Length > 255)
            return "A title has no more than 32 characters and a message no more than 255.";
        return null;
    }
}

/// <summary>A rule of a sheet with the cells it is for.</summary>
public sealed record SheetValidation(IReadOnlyList<RangeRef> Ranges, DataValidation Rule);
