namespace FreeSlate.Xlsx;

/// <summary>What a column of an AutoFilter keeps (the kinds of Excel's criteria, its XlAutoFilterOperator).</summary>
public enum ColumnFilterKind
{
    /// <summary>The cells that show one of some values, are empty, or hold dates of some years, months or days.</summary>
    Values,

    /// <summary>The cells that meet one condition, or two both or either (=a*, &gt;5, &lt;&gt;x).</summary>
    Criteria,

    /// <summary>The cells with the most or least numbers, so many or so many percent of them.</summary>
    Top,

    /// <summary>Dates of a period counted from today, or of a quarter or month of any year; numbers above or below their average.</summary>
    Dynamic,

    /// <summary>The cells with a fill of a color, or with no fill.</summary>
    CellColor,

    /// <summary>The cells whose font has a color, or the automatic one.</summary>
    FontColor,

    /// <summary>The cells a conditional format gives an icon, or none.</summary>
    Icon,
}

/// <summary>The dynamic filters (Excel's XlDynamicFilterCriteria): periods of dates and the average.</summary>
public enum DynamicFilter
{
    Today,
    Yesterday,
    Tomorrow,

    /// <summary>The week of today, from Sunday to Saturday.</summary>
    ThisWeek,
    LastWeek,
    NextWeek,
    ThisMonth,
    LastMonth,
    NextMonth,
    ThisQuarter,
    LastQuarter,
    NextQuarter,
    ThisYear,
    LastYear,
    NextYear,

    /// <summary>From the first of January to today.</summary>
    YearToDate,

    /// <summary>The dates of the first quarter of any year.</summary>
    Quarter1,
    Quarter2,
    Quarter3,
    Quarter4,

    /// <summary>The dates of January of any year.</summary>
    January,
    February,
    March,
    April,
    May,
    June,
    July,
    August,
    September,
    October,
    November,
    December,

    /// <summary>The numbers above the average of the column's numbers.</summary>
    AboveAverage,

    /// <summary>The numbers below the average of the column's numbers.</summary>
    BelowAverage,
}

/// <summary>How much of time a date group of a values filter takes in (Excel's dateTimeGrouping).</summary>
public enum DateGrouping
{
    Year,
    Month,
    Day,
    Hour,
    Minute,
    Second,
}

/// <summary>A group of dates a values filter keeps: the year of a date, its month, its day and so on.</summary>
public readonly record struct DateGroup(DateGrouping Grouping, DateTime Date);

/// <summary>
/// What a column of an AutoFilter keeps (the criteria of Excel's Range.AutoFilter), made by one of the methods below
/// and given to <see cref="Worksheet.AutoFilter(RangeRef, int, ColumnFilter?)"/>. Excel writes some criteria as others
/// (measured): one condition =x without wildcards keeps the value x as <see cref="Values"/> do, = alone keeps the empty
/// cells, values with wildcards are conditions.
/// </summary>
public sealed class ColumnFilter
{
    ColumnFilter(ColumnFilterKind kind) => Kind = kind;

    public ColumnFilterKind Kind { get; }

    /// <summary>
    /// The name of the field the filter asks of the entities in the cells ("Population"), in just these letters; null for one
    /// that asks the cells themselves. A cell whose value has no such field is not kept.
    /// </summary>
    public string? Field { get; private init; }

    /// <summary>The values kept: texts as the cells show them, in their number formats, letters in either case alike.</summary>
    public IReadOnlyList<string> Values { get; private init; } = [];

    /// <summary>Whether empty cells are kept.</summary>
    public bool Blanks { get; private init; }

    /// <summary>The groups of dates kept.</summary>
    public IReadOnlyList<DateGroup> Dates { get; private init; } = [];

    /// <summary>The first condition and the second (null for none), as Excel's Criteria1 and Criteria2.</summary>
    public string? Criteria1 { get; private init; }

    /// <inheritdoc cref="Criteria1"/>
    public string? Criteria2 { get; private init; }

    /// <summary>Whether either condition keeps a cell (Excel's xlOr), rather than both (xlAnd).</summary>
    public bool Or { get; private init; }

    /// <summary>For <see cref="ColumnFilterKind.Top"/>: the least numbers instead of the most, and a count of percent rather than of cells.</summary>
    public bool Bottom { get; private init; }

    /// <inheritdoc cref="Bottom"/>
    public bool Percent { get; private init; }

    /// <summary>For <see cref="ColumnFilterKind.Top"/>: how many cells, or how many percent of them.</summary>
    public double Count { get; private init; }

    /// <summary>For <see cref="ColumnFilterKind.Top"/> of a filter that was applied: the last of the numbers it keeps, counted then; null before.</summary>
    public double? Edge { get; private init; }

    /// <summary>The same with the last of the numbers it keeps.</summary>
    internal ColumnFilter Reaching(double? edge) => new(Kind) { Count = Count, Percent = Percent, Bottom = Bottom, Edge = edge };

    public DynamicFilter Dynamic { get; private init; }

    /// <summary>
    /// For the colors: red, green and blue (0xRRGGBB); null for no fill, or for the automatic font color. What conditional
    /// formats show counts before a cell's own color, a color scale's too; the colors of table styles and of number formats
    /// (<c>[Red]</c>) do not count (measured).
    /// </summary>
    public uint? Color { get; private init; }

    /// <summary>
    /// For <see cref="ColumnFilterKind.Icon"/>: the icon set's name as files write it (3Arrows, see <see cref="IconSetLook.Sets"/>)
    /// and the icon's number in it, from 1 for the lowest values; null for the cells without an icon.
    /// </summary>
    public string? IconSet { get; private init; }

    /// <inheritdoc cref="IconSet"/>
    public int Icon { get; private init; }

    /// <summary>Keeps the cells that show one of the values (Excel's xlFilterValues); null among them keeps the empty cells.</summary>
    public static ColumnFilter Equal(params string?[] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        return new ColumnFilter(ColumnFilterKind.Values) { Values = [.. values.OfType<string>()], Blanks = values.Any(v => v == null) };
    }

    /// <summary>Keeps the cells that show one of the values, the empty cells where asked, and the dates of the groups.</summary>
    public static ColumnFilter Equal(IEnumerable<string> values, bool blanks, IEnumerable<DateGroup>? dates = null)
    {
        ArgumentNullException.ThrowIfNull(values);
        return new ColumnFilter(ColumnFilterKind.Values) { Values = [.. values], Blanks = blanks, Dates = [.. dates ?? []] };
    }

    /// <summary>
    /// The same filter by a field of the entities in the cells instead of by what the cells show (Excel's SubField):
    /// Matching("&gt;1000000").OfField("Population"). The condition &lt;&gt; and the periods of dates ask no field (measured:
    /// Excel forgets it with them); colors and icons are the cells' own.
    /// </summary>
    public ColumnFilter OfField(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (Kind is ColumnFilterKind.CellColor or ColumnFilterKind.FontColor or ColumnFilterKind.Icon)
            throw new InvalidOperationException("Only values are filtered by a field, not colors or icons.");
        return new ColumnFilter(Kind)
        {
            Field = name, Values = Values, Blanks = Blanks, Dates = Dates, Criteria1 = Criteria1, Criteria2 = Criteria2, Or = Or, Bottom = Bottom, Percent = Percent, Count = Count,
            Dynamic = Dynamic,
        };
    }

    /// <summary>
    /// Keeps the cells that meet a condition, or two (Excel's Criteria1 and Criteria2 with xlAnd or xlOr): an operator
    /// (=, &lt;&gt;, &lt;, &lt;=, &gt;, &gt;=; none is =) and a value. A value of digits, or a date as an American Excel
    /// writes it (1/31/2024, 2024-01-31), compares as a number with numbers; other values compare as texts with texts,
    /// letters in either case alike; = and &lt;&gt; take wildcards (* any characters, ? one, ~ before either for
    /// itself). = alone keeps empty cells, &lt;&gt; alone those that are not.
    /// </summary>
    public static ColumnFilter Matching(string criteria1, string? criteria2 = null, bool or = false)
    {
        ArgumentNullException.ThrowIfNull(criteria1);
        return new ColumnFilter(ColumnFilterKind.Criteria) { Criteria1 = criteria1, Criteria2 = criteria2, Or = or };
    }

    /// <summary>Keeps the cells with the most numbers: so many of them (1 to 500), or so many percent (1 to 100).</summary>
    public static ColumnFilter Top(double count, bool percent = false) => new(ColumnFilterKind.Top) { Count = count, Percent = percent };

    /// <summary>Keeps the cells with the least numbers (see <see cref="Top"/>).</summary>
    public static ColumnFilter Least(double count, bool percent = false) => new(ColumnFilterKind.Top) { Count = count, Percent = percent, Bottom = true };

    /// <summary>Keeps the dates of a period, or the numbers above or below their average.</summary>
    public static ColumnFilter Of(DynamicFilter filter) => new(ColumnFilterKind.Dynamic) { Dynamic = filter };

    /// <summary>Keeps the cells filled with a color (0xRRGGBB), or those without a fill where it is null.</summary>
    public static ColumnFilter Filled(uint? color) => new(ColumnFilterKind.CellColor) { Color = color };

    /// <summary>Keeps the cells whose font has a color (0xRRGGBB), or the automatic color where it is null.</summary>
    public static ColumnFilter Font(uint? color) => new(ColumnFilterKind.FontColor) { Color = color };

    /// <summary>
    /// Keeps the cells a conditional format gives an icon of a set (3Arrows, 5Rating), numbered from 1 for the icon of the
    /// lowest values. An icon counts by the set it is of, also where a rule picks it out of another: the same picture of
    /// another set is another icon.
    /// </summary>
    /// <exception cref="ArgumentException">There is no such icon.</exception>
    public static ColumnFilter WithIcon(string iconSet, int icon)
    {
        ArgumentException.ThrowIfNullOrEmpty(iconSet);
        Sorting.IconMarkup.Named(iconSet, icon);
        return new ColumnFilter(ColumnFilterKind.Icon) { IconSet = iconSet, Icon = icon };
    }

    /// <summary>Keeps the cells that show no icon (Excel's xlFilterNoIcon): those no icon set holds for, texts, empty cells and errors among them.</summary>
    public static ColumnFilter WithoutIcon() => new(ColumnFilterKind.Icon);
}
