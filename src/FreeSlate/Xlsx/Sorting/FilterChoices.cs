namespace FreeSlate.Xlsx;

/// <summary>Which of its commands the menu of a filter's button offers.</summary>
public enum FilterMenu
{
    /// <summary>Text filters: begins with, contains and so on.</summary>
    Text,

    /// <summary>Number filters: greater than, the top 10, above the average and so on.</summary>
    Number,

    /// <summary>Date filters: before, today, this month and so on.</summary>
    Date,
}

/// <summary>A line of the list in the menu of a filter's button: a value, a year, month, day or time of the dates, or the blanks.</summary>
public sealed class FilterChoice
{
    internal FilterChoice(string text, CellValue value, DateGroup? group, bool blanks) => (Text, Value, Group, IsBlanks) = (text, value, group, blanks);

    /// <summary>What the line says: the value as the first of its cells shows it, the year, the month's name, the day, the hour (":09"), in the workbook's language; "(Blanks)" for the blanks.</summary>
    public string Text { get; }

    /// <summary>The value of the first cell of the line; nothing for a group of dates and for the blanks.</summary>
    public CellValue Value { get; }

    /// <summary>The dates the line stands for; null for a line that is none of the tree of dates.</summary>
    public DateGroup? Group { get; }

    /// <summary>Whether the line stands for the empty cells and those with nothing but blanks.</summary>
    public bool IsBlanks { get; }

    /// <summary>How many rows the line stands for.</summary>
    public int Count { get; internal set; }

    /// <summary>Whether the rows of the line are shown now, as its box is ticked: null where only some of them are.</summary>
    public bool? IsShown => shown == Count ? true : shown == 0 ? false : null;

    /// <summary>The months of a year, the days of a month, the hours of a day and so on; empty for a line without any.</summary>
    public IReadOnlyList<FilterChoice> Parts => parts;

    internal readonly List<FilterChoice> parts = [];
    internal int shown;

    public override string ToString() => Text;
}

/// <summary>
/// What the menu of a filter's button shows of its column (<see cref="Worksheet.FilterChoices(int)"/>, <see cref="Table.FilterChoices(int)"/>): the
/// values to choose from, the colors and icons that occur and the commands it offers. Rows that the filters of other columns hide are left out.
/// </summary>
public sealed class FilterChoices
{
    internal FilterChoices(IReadOnlyList<FilterChoice> values, bool complete, FilterMenu menu, IReadOnlyList<uint?> cells, IReadOnlyList<uint?> fonts, IReadOnlyList<(string Set, int Icon)?> icons) =>
        (Values, IsComplete, Menu, CellColors, FontColors, Icons) = (values, complete, menu, cells, fonts, icons);

    /// <summary>
    /// The lines of the list from the top: the dates as a tree, the latest year first; the numbers, the texts, FALSE and TRUE and the errors
    /// in the order of a sort; the blanks last. Values that look alike are one line, letters in either case alike.
    /// </summary>
    public IReadOnlyList<FilterChoice> Values { get; }

    /// <summary>Whether the list shows all there is: it ends after 10,000 values.</summary>
    public bool IsComplete { get; }

    /// <summary>The commands offered: those for the kind of value the column has most of.</summary>
    public FilterMenu Menu { get; }

    /// <summary>The colors the cells are filled with, those of conditional formats too, null for no fill; empty where all cells have none.</summary>
    public IReadOnlyList<uint?> CellColors { get; }

    /// <summary>The colors of the texts, null for the automatic one; empty where all are automatic.</summary>
    public IReadOnlyList<uint?> FontColors { get; }

    /// <summary>The icons of conditional formats, as <see cref="ColumnFilter.WithIcon"/> takes them, null for none; empty where no cell has one.</summary>
    public IReadOnlyList<(string Set, int Icon)?> Icons { get; }

    /// <summary>The filter that keeps some lines of the list, as ticking their boxes makes it; a line of the tree of dates stands for all its parts.</summary>
    /// <exception cref="ArgumentException">No line is given: at least one has to be ticked.</exception>
    public static ColumnFilter Keep(IEnumerable<FilterChoice> choices)
    {
        ArgumentNullException.ThrowIfNull(choices);
        var (values, dates, blanks) = (new List<string>(), new List<DateGroup>(), false);
        foreach (var choice in choices)
        {
            if (choice.IsBlanks)
                blanks = true;
            else if (choice.Group is { } group)
                dates.Add(group);
            else
                values.Add(choice.Text);
        }
        if (values.Count == 0 && dates.Count == 0 && !blanks)
            throw new ArgumentException("At least one line has to be chosen.", nameof(choices));
        return ColumnFilter.Equal(values, blanks, dates);
    }
}
