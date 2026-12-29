using System.Globalization;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>What a conditional format looks at.</summary>
public enum ConditionKind
{
    /// <summary>The cell's value compared with one or two others.</summary>
    Cell,
    /// <summary>A formula that says yes.</summary>
    Formula,
    Contains,
    NotContains,
    BeginsWith,
    EndsWith,
    /// <summary>A date in a time counted from today.</summary>
    Period,
    Blanks,
    NoBlanks,
    Errors,
    NoErrors,
    /// <summary>The highest or lowest values of the cells.</summary>
    Top,
    /// <summary>Values above or below the average of the cells.</summary>
    Average,
    Duplicates,
    Uniques,
    /// <summary>A color for every value between those of thresholds.</summary>
    ColorScale,
    DataBar,
    Icons,
}

/// <summary>Times counted from today; weeks begin on Sunday.</summary>
public enum DatePeriod
{
    Today,
    Yesterday,
    Tomorrow,
    Last7Days,
    ThisWeek,
    LastWeek,
    NextWeek,
    ThisMonth,
    LastMonth,
    NextMonth,
}

public enum ThresholdKind
{
    /// <summary>The lowest value of the cells.</summary>
    Lowest,
    Highest,
    /// <summary>What a data bar takes by itself: the lowest value, or zero where all are above it.</summary>
    AutoLowest,
    AutoHighest,
    Number,
    /// <summary>A part of the way from the lowest value to the highest.</summary>
    Percent,
    /// <summary>The value so many percent of the cells lie below.</summary>
    Percentile,
    Formula,
}

/// <summary>A value a color scale, a data bar or an icon set goes by.</summary>
/// <param name="Value">The number, or the formula without its equals sign; null for the lowest and highest values.</param>
/// <param name="Above">Of an icon set: whether a value has to lie above the threshold, not only reach it.</param>
public readonly record struct Threshold(ThresholdKind Kind, string? Value = null, bool Above = false)
{
    public static Threshold Lowest => new(ThresholdKind.Lowest);
    public static Threshold Highest => new(ThresholdKind.Highest);
    public static Threshold AutoLowest => new(ThresholdKind.AutoLowest);
    public static Threshold AutoHighest => new(ThresholdKind.AutoHighest);
    public static Threshold Number(double value) => new(ThresholdKind.Number, value.ToString("R", CultureInfo.InvariantCulture));
    public static Threshold Percent(double value) => new(ThresholdKind.Percent, value.ToString("R", CultureInfo.InvariantCulture));
    public static Threshold Percentile(double value) => new(ThresholdKind.Percentile, value.ToString("R", CultureInfo.InvariantCulture));
    public static Threshold Formula(string formula) => new(ThresholdKind.Formula, formula.StartsWith('=') ? formula[1..] : formula);

    /// <summary>Whether its formula names cells by the place of the cell it is looked at for, which Excel does not take: all cells of a rule go by the same values (measured: =$B$2 is taken, =B2+1 is not).</summary>
    internal bool IsRelative => Value is { Length: > 0 } text && FormulaParser.TryParse(text, 0, 0) is { } parsed && Relative.In(parsed.Root);

    sealed class Relative : NodeRewriter
    {
        bool found;

        public static bool In(Node node)
        {
            var references = new Relative();
            references.Visit(node);
            return references.found;
        }

        protected override Node Reference(RefNode node)
        {
            found |= node.Kind switch
            {
                RefKind.Rows => !node.RowAbsolute1 || !node.RowAbsolute2,
                RefKind.Columns => !node.ColumnAbsolute1 || !node.ColumnAbsolute2,
                RefKind.Cell => !node.RowAbsolute1 || !node.ColumnAbsolute1,
                _ => !node.RowAbsolute1 || !node.ColumnAbsolute1 || !node.RowAbsolute2 || !node.ColumnAbsolute2,
            };
            return node;
        }
    }
}

/// <summary>A color of a color scale and the value that has it.</summary>
public readonly record struct ColorStop(Threshold At, StyleColor Color);

public enum DataBarAxis
{
    /// <summary>Where the values say it has to stand; none where no value is negative.</summary>
    Automatic,
    Middle,
    /// <summary>None: negative values have bars in the same direction.</summary>
    None,
}

public enum DataBarDirection
{
    /// <summary>As the sheet reads.</summary>
    Context,
    LeftToRight,
    RightToLeft,
}

/// <summary>A bar in the cell as long as its value is high.</summary>
public sealed record DataBarLook
{
    public required StyleColor Color { get; init; }
    public Threshold Lowest { get; init; } = Threshold.AutoLowest;
    public Threshold Highest { get; init; } = Threshold.AutoHighest;

    /// <summary>Whether the bar fades out towards its end.</summary>
    public bool Gradient { get; init; } = true;

    /// <summary>The color of a line around the bar; null for none.</summary>
    public StyleColor? Border { get; init; }

    /// <summary>The color of the bars of negative values; null for that of the others.</summary>
    public StyleColor? NegativeColor { get; init; } = StyleColor.FromRgb(0xFF0000);

    public StyleColor? NegativeBorder { get; init; }
    public DataBarAxis Axis { get; init; }
    public StyleColor AxisColor { get; init; } = StyleColor.FromRgb(0);
    public DataBarDirection Direction { get; init; }

    /// <summary>Whether the cell shows its value beside the bar.</summary>
    public bool ShowValue { get; init; } = true;

    /// <summary>The length of the lowest value's bar, in percent of the cell.</summary>
    public int MinLength { get; init; }

    public int MaxLength { get; init; } = 100;
}

/// <summary>
/// An icon picked for a place of an icon set, by the name of the set it is of and its number in it, from 1 for the lowest
/// values; a set of null is no icon.
/// </summary>
public readonly record struct IconPick(string? Set, int Icon)
{
    /// <summary>No icon.</summary>
    public static IconPick None => default;
}

/// <summary>An icon in the cell by where its value lies.</summary>
public sealed record IconSetLook
{
    /// <summary>The set by its name in files: "3TrafficLights1", "3Arrows", "4Rating", "5Quarters" and so on (<see cref="Sets"/>).</summary>
    public required string Set { get; init; }

    /// <summary>The values from which the second icon and those after it stand; none where the cells are parted evenly.</summary>
    public IReadOnlyList<Threshold> Thresholds { get; init; } = [];

    public bool Reverse { get; init; }

    /// <summary>
    /// The icons shown in place of the set's own, of any set or none (Excel's IconCriterion.Icon): one for each of the set's, the
    /// lowest values' first; none for the set as it is. Excel takes no picked icons for a set that is turned round.
    /// </summary>
    public IReadOnlyList<IconPick> Picks { get; init; } = [];

    /// <summary>Whether the cell shows its value beside the icon.</summary>
    public bool ShowValue { get; init; } = true;

    static readonly string[] Names =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "3Stars", "3Triangles",
        "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "5Boxes",
    ];

    /// <summary>The names of the sets there are; a set's name begins with the number of its icons.</summary>
    public static IReadOnlyList<string> Sets => Names;

    /// <summary>Whether a set came with Excel 2010, which writes it for the programs that know it alone.</summary>
    internal static bool IsNewer(string? set) => set is "3Stars" or "3Triangles" or "5Boxes";

    internal int Count => Set[0] - '0';

    /// <summary>The thresholds of all icons: the first from zero percent on, the others as given or evenly.</summary>
    internal IEnumerable<Threshold> All()
    {
        yield return Threshold.Percent(0);
        for (var i = 1; i < Count; i++)
            yield return i <= Thresholds.Count ? Thresholds[i - 1] : Threshold.Percent(Math.Round(100.0 * i / Count, MidpointRounding.AwayFromZero));
    }
}

/// <summary>
/// A rule of a conditional format: what it looks at and what it makes of the cells it holds for. Formulas are written
/// for the first cell of the range the rule is given to and read from each cell as a copied formula would.
/// </summary>
public sealed record ConditionalRule
{
    public ConditionKind Kind { get; init; }

    /// <summary>Whether it holds for a cell or not, as all but scales, bars and icons do, which show every value in its own way.</summary>
    internal bool IsCondition => Kind is not (ConditionKind.ColorScale or ConditionKind.DataBar or ConditionKind.Icons);

    public ComparisonOperator Operator { get; init; }

    /// <summary>The value compared with, or the formula, as the file writes it (without the equals sign).</summary>
    public string? First { get; init; }

    public string? Second { get; init; }

    /// <summary>The text a cell has to contain, begin or end with; a formula where it begins with an equals sign ("=$D$1").</summary>
    public string? Text { get; init; }

    public DatePeriod Period { get; init; }

    /// <summary>How many of the highest or lowest values, or how many percent of them.</summary>
    public int Rank { get; init; } = 10;

    public bool Percent { get; init; }
    public bool Bottom { get; init; }

    /// <summary>Below the average, not above it.</summary>
    public bool Below { get; init; }

    /// <summary>The average itself counts too.</summary>
    public bool OrEqual { get; init; }

    /// <summary>So many standard deviations above or below the average; 0 for the average itself.</summary>
    public int Deviations { get; init; }

    public IReadOnlyList<ColorStop> Colors { get; init; } = [];
    public DataBarLook? Bar { get; init; }
    public IconSetLook? Icons { get; init; }

    /// <summary>What the rule changes about the cells it holds for: number format, bold, italic, strike, underline, colors, fill and borders.</summary>
    public FormatChange? Look { get; init; }

    /// <summary>Whether the rules after this one are not looked at for the cells it holds for.</summary>
    public bool StopIfTrue { get; init; }

    /// <summary>The cell's value compared with one or two others: numbers, texts, or formulas ("=$D$1").</summary>
    public static ConditionalRule Cell(ComparisonOperator comparison, CellValue first, CellValue second = default) => new()
    {
        Kind = ConditionKind.Cell, Operator = comparison, First = DataValidation.Written(first),
        Second = comparison is ComparisonOperator.Between or ComparisonOperator.NotBetween ? DataValidation.Written(second) : null,
    };

    public static ConditionalRule Formula(string formula)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(formula);
        return new() { Kind = ConditionKind.Formula, First = formula.StartsWith('=') ? formula[1..] : formula };
    }

    public static ConditionalRule Contains(string text) => new() { Kind = ConditionKind.Contains, Text = text };
    public static ConditionalRule NotContains(string text) => new() { Kind = ConditionKind.NotContains, Text = text };
    public static ConditionalRule BeginsWith(string text) => new() { Kind = ConditionKind.BeginsWith, Text = text };
    public static ConditionalRule EndsWith(string text) => new() { Kind = ConditionKind.EndsWith, Text = text };
    public static ConditionalRule InPeriod(DatePeriod period) => new() { Kind = ConditionKind.Period, Period = period };
    public static ConditionalRule Blanks() => new() { Kind = ConditionKind.Blanks };
    public static ConditionalRule NoBlanks() => new() { Kind = ConditionKind.NoBlanks };
    public static ConditionalRule Errors() => new() { Kind = ConditionKind.Errors };
    public static ConditionalRule NoErrors() => new() { Kind = ConditionKind.NoErrors };

    /// <summary>The highest values: so many of them, or so many percent.</summary>
    public static ConditionalRule Top(int rank, bool percent = false) => new() { Kind = ConditionKind.Top, Rank = rank, Percent = percent };

    /// <summary>The lowest values: so many of them, or so many percent.</summary>
    public static ConditionalRule Lowest(int rank, bool percent = false) => new() { Kind = ConditionKind.Top, Rank = rank, Percent = percent, Bottom = true };

    public static ConditionalRule AboveAverage(bool orEqual = false, int deviations = 0) => new() { Kind = ConditionKind.Average, OrEqual = orEqual, Deviations = deviations };
    public static ConditionalRule BelowAverage(bool orEqual = false, int deviations = 0) => new() { Kind = ConditionKind.Average, Below = true, OrEqual = orEqual, Deviations = deviations };
    public static ConditionalRule Duplicates() => new() { Kind = ConditionKind.Duplicates };
    public static ConditionalRule Uniques() => new() { Kind = ConditionKind.Uniques };

    /// <summary>A color scale from the lowest value's color to the highest's, over a middle one where three are given.</summary>
    public static ConditionalRule ColorScale(params StyleColor[] colors) => colors.Length switch
    {
        2 => ColorScale(new ColorStop(Threshold.Lowest, colors[0]), new ColorStop(Threshold.Highest, colors[1])),
        3 => ColorScale(new ColorStop(Threshold.Lowest, colors[0]), new ColorStop(Threshold.Percentile(50), colors[1]), new ColorStop(Threshold.Highest, colors[2])),
        _ => throw new ArgumentException("A color scale has two or three colors.", nameof(colors)),
    };

    public static ConditionalRule ColorScale(params ColorStop[] stops) => new() { Kind = ConditionKind.ColorScale, Colors = stops };
    public static ConditionalRule DataBar(DataBarLook bar) => new() { Kind = ConditionKind.DataBar, Bar = bar };
    public static ConditionalRule DataBar(StyleColor color) => DataBar(new DataBarLook { Color = color });
    public static ConditionalRule IconSet(IconSetLook icons) => new() { Kind = ConditionKind.Icons, Icons = icons };
    public static ConditionalRule IconSet(string set) => IconSet(new IconSetLook { Set = set });

    const string Relative = "The values of color scales, data bars and sets of icons name cells with absolute references alone.";

    /// <summary>What is wrong with a rule Excel would not take; null where it is fine.</summary>
    internal string? Fault() => Kind switch
    {
        ConditionKind.Cell or ConditionKind.Formula when string.IsNullOrWhiteSpace(First) => "The rule has nothing to compare with.",
        ConditionKind.Cell when Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween && string.IsNullOrWhiteSpace(Second) => "The rule needs a second value.",
        ConditionKind.Contains or ConditionKind.NotContains or ConditionKind.BeginsWith or ConditionKind.EndsWith when string.IsNullOrEmpty(Text) => "The rule needs a text.",
        ConditionKind.Top when Rank < 1 || Rank > (Percent ? 100 : 1000) => "The rule takes 1 to 1000 values, or 1 to 100 percent.",
        ConditionKind.Average when Deviations is < 0 or > 3 => "The rule takes one, two or three standard deviations.",
        ConditionKind.ColorScale when Colors.Count is < 2 or > 3 => "A color scale has two or three colors.",
        ConditionKind.ColorScale when Colors.Any(c => c.At.IsRelative) => Relative,
        ConditionKind.DataBar when Bar == null => "The rule needs the look of its bar.",
        ConditionKind.DataBar when Bar!.Lowest.IsRelative || Bar.Highest.IsRelative => Relative,
        ConditionKind.Icons when Icons == null || !IconSetLook.Sets.Contains(Icons.Set) => "There is no such set of icons.",
        ConditionKind.Icons when Icons!.Thresholds.Count >= Icons.Count => "The set has fewer icons than the rule has thresholds.",
        ConditionKind.Icons when Icons!.Thresholds.Any(t => t.IsRelative) => Relative,
        ConditionKind.Icons when Icons!.Picks.Count > 0 && Icons.Picks.Count != Icons.Count => "An icon is picked for each of the set's, or for none.",
        ConditionKind.Icons when Icons!.Picks.Count > 0 && Icons.Reverse => "A set with picked icons is not turned round.",
        ConditionKind.Icons when Icons!.Picks.Any(p => p.Set != null && (!IconSetLook.Sets.Contains(p.Set) || p.Icon < 1 || p.Icon > p.Set[0] - '0')) => "There is no such icon.",
        _ => null,
    };
}

/// <summary>A rule of a sheet's conditional formats: the cells it is for and its place in the order the rules are looked at.</summary>
public sealed record ConditionalFormat(IReadOnlyList<RangeRef> Ranges, int Priority, ConditionalRule Rule)
{
    /// <summary>Where the rule stands in the sheet's markup, counted through its older and its newer part.</summary>
    internal int Place { get; init; } = -1;
}
