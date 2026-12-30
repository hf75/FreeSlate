using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

// What rules say in OpenDocument files of other programs (measured with LibreOffice 26.8 over cells of every kind): a comparison
// with a number holds for numbers alone, one with a text for texts alone, where Excel sets every text above every number. Logical
// values are 1 and 0 and errors 0 wherever numbers are asked for; an empty cell is 0 to a comparison and to the rules by rank,
// average and number of times, though it is not counted among their values.
sealed partial class SheetConditions
{
    bool ByOthers => sheet.Workbook.Said != null;

    readonly Dictionary<(int Row, int Column), Rule?> looks = [];

    /// <summary>
    /// The rule that gives a cell its look there: the first that holds, and it alone, whatever its style says, also where rules
    /// for other cells reach over it.
    /// </summary>
    Rule? LookAt(int row, int column)
    {
        if (!looks.TryGetValue((row, column), out var look))
        {
            var value = sheet[row, column];
            looks[(row, column)] = look = rules.Find(rule => rule.Kind is not (Kind.Scale or Kind.Bar or Kind.Icons) && rule.Covers(row, column) && Holds(rule, row, column, value));
        }
        return look;
    }

    /// <summary>The rank on the sheet of the rule that gives a cell its look; null where none does.</summary>
    public int? RankAt(int row, int column) => LookAt(row, column)?.Priority;

    /// <summary>The fill the first color scale gives a cell that counts it.</summary>
    CellFill? ScaleAt(int row, int column, in CellValue value)
    {
        foreach (var rule in rules)
        {
            if (rule.Kind == Kind.Scale && rule.Covers(row, column) && Holds(rule, row, column, value) && Scaled(rule, Amount(value)) is { } color)
                return new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromRgb(color) };
        }
        return null;
    }

    /// <summary>What the rules make of a cell there: a color scale goes before the style's fill, wherever it stands.</summary>
    CellFormat ApplyThere(int row, int column, CellFormat style, out DataBar? bar, out CellIcon? icon)
    {
        (bar, icon) = (null, null);
        var (value, iconed) = (sheet[row, column], false);
        foreach (var rule in rules)
        {
            if (rule.Kind is not (Kind.Bar or Kind.Icons) || !rule.Covers(row, column) || !Holds(rule, row, column, value))
                continue;
            if (rule.Kind == Kind.Bar)
                bar ??= Bar(rule, Amount(value));
            else
                (icon, iconed) = (iconed ? icon : Icon(rule, Amount(value)), true);
        }
        return FormatOverlay.Laid(style, LookAt(row, column)?.Format, ScaleAt(row, column, value));
    }

    /// <summary>The number a cell counts as there.</summary>
    static double Amount(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number,
        ValueKind.Logical => value.Logical ? 1 : 0,
        _ => 0,
    };

    /// <summary>Whether two numbers are the same there: they may differ in their last places.</summary>
    static bool Same(double a, double b) => a == b || Math.Abs(a - b) < Math.Abs(a) * 3.6e-15;

    /// <summary>Whether a rule holds for a cell of such a file; null for the rules by a formula, which mean the same everywhere.</summary>
    bool? HoldsThere(Rule rule, int row, int column, in CellValue value)
    {
        switch (rule.Kind)
        {
            case Kind.Scale or Kind.Bar or Kind.Icons:
                return value.Kind is ValueKind.Number or ValueKind.Logical or ValueKind.Error;
            case Kind.CellIs:
                rule.Operands ??= [.. rule.Formulas.Select(f => FormulaParser.TryParse(f.StartsWith('=') ? f[1..] : f, rule.Row, rule.Column))];
                if (rule.Operands is not [{ } one, ..])
                    return false;
                return Compared(rule.Operator, value, Evaluate(one, row, column), rule.Operands is [_, { } two, ..] ? Evaluate(two, row, column) : (CellValue?)null);
            case Kind.Top:
                {
                    if (value.Kind == ValueKind.Text)
                        return false;
                    // So many of the values, or so many percent of them, rounded down. Where that is all of them, what lies beyond them counts too.
                    var sorted = FiguresOf(rule, row, column).Sorted;
                    var count = (int)Math.Min(rule.Percent ? (long)sorted.Length * rule.Rank / 100 : rule.Rank, sorted.Length);
                    if (count <= 0)
                        return sorted.Length == 0;
                    var edge = rule.Bottom ? sorted[count - 1] : sorted[^count];
                    return rule.Bottom ? Amount(value) <= edge || edge == sorted[^1] : Amount(value) >= edge || edge == sorted[0];
                }
            case Kind.Average:
                {
                    var figures = FiguresOf(rule, row, column);
                    if (value.Kind == ValueKind.Text || figures.Sorted.Length == 0)
                        return false;
                    var number = Amount(value);
                    return Same(number, figures.Mean) ? rule.Equal : rule.Above ? number > figures.Mean : number < figures.Mean;
                }
            case Kind.Duplicate or Kind.Unique:
                {
                    // A text of nothing is neither.
                    if (value.Kind == ValueKind.Text && value.Text.Length == 0)
                        return false;
                    var figures = FiguresOf(rule);
                    var times = value.Kind == ValueKind.Text ? figures.Words!.GetValueOrDefault(Culture.Alike(value.Text)) : Times(figures.Sorted, Amount(value));
                    return times > 1 == (rule.Kind == Kind.Duplicate);
                }
            default:
                return null;
        }
    }

    bool Compared(string operation, in CellValue value, in CellValue first, CellValue? second)
    {
        var between = operation is "between" or "notBetween";
        var texts = first.Kind == ValueKind.Text;
        // Between a number and a text there is nothing, and nothing lies outside them.
        if (between && (second is not { } other || other.Kind == ValueKind.Text != texts))
            return false;
        if (texts ? value.Kind is not (ValueKind.Text or ValueKind.Empty) : value.Kind == ValueKind.Text)
            return operation == "notEqual";
        var culture = sheet.Workbook.Culture;
        var (text, number) = (value.Kind == ValueKind.Text ? value.Text : "", Amount(value));
        int Order(in CellValue to) => texts ? culture.Compare(text, to.Text) : Same(number, Amount(to)) ? 0 : number.CompareTo(Amount(to));
        var order = Order(first);
        if (between)
        {
            var last = Order(second!.Value);
            return (order >= 0 && last <= 0 || order <= 0 && last >= 0) == (operation == "between");
        }
        return operation switch
        {
            "equal" => order == 0,
            "notEqual" => order != 0,
            "lessThan" => order < 0,
            "lessThanOrEqual" => order <= 0,
            "greaterThan" => order > 0,
            "greaterThanOrEqual" => order >= 0,
            _ => false,
        };
    }

    /// <summary>How many of sorted numbers are the same as one.</summary>
    static int Times(double[] sorted, double number)
    {
        var at = Array.BinarySearch(sorted, number);
        if (at < 0)
            at = ~at;
        var (low, high) = (at, at);
        while (low > 0 && Same(number, sorted[low - 1]))
            low--;
        while (high < sorted.Length && Same(number, sorted[high]))
            high++;
        return high - low;
    }

    /// <summary>The lowest and the highest value of a color scale there: the first and the last limit where these say a number, else of the cells (measured).</summary>
    (double Low, double High) EndsThere(Rule rule, double[] sorted)
    {
        double? Said(Threshold limit) => limit.Type is "num" or "formula" ? Number(rule, limit.Value) : null;
        return (Said(rule.Thresholds[0]) ?? sorted[0], Said(rule.Thresholds[^1]) ?? sorted[^1]);
    }

    /// <summary>The limits of a color scale there; none, and with them no color, where the lowest value is above the highest.</summary>
    double[] ScaleThere(Rule rule, double[] sorted) =>
        rule.Thresholds.Count > 1 && EndsThere(rule, sorted) is var (low, high) && low <= high ? [.. rule.Thresholds.Select(t => Edge(rule, t, low, high, sorted))] : [];

    /// <summary>
    /// A color scale's color there, whatever the order of its limits: a number belongs to the first stretch that ends at it or above, and beyond the stretch it has the
    /// color of the nearer end. The highest number goes on to the last color where a percentile in the middle is as high.
    /// </summary>
    uint ScaledThere(Rule rule, double value, uint[] colors)
    {
        var (edges, k) = (FiguresOf(rule).Edges, 0);
        var highest = colors.Length > 2 && rule.Thresholds[1].Type == "percentile" && value == edges[1] && value == EndsThere(rule, FiguresOf(rule).Sorted).High;
        while (k + 2 < colors.Length && (highest || value > edges[k + 1]))
            k++;
        if (value <= edges[k] && !highest)
            return colors[k] & 0xFFFFFF;
        return value >= edges[k + 1] ? colors[k + 1] & 0xFFFFFF : Mixed(colors[k], colors[k + 1], (value - edges[k]) / (edges[k + 1] - edges[k]));
    }

    /// <summary>
    /// A data bar there: with an axis each side has the room of its own values, or in the middle that of the largest of either; the
    /// lengths a rule allows count only without an axis, and the longest one with an axis in the middle. Negative values always
    /// have their own color.
    /// </summary>
    DataBar BarThere(Rule rule, double value, double low, double high)
    {
        var (shortest, longest) = (rule.MinLength / 100.0, rule.MaxLength / 100.0);
        double? axis = null;
        double length;
        static double Share(double part, double whole) => whole > 0 ? Math.Clamp(part / whole, 0, 1) : 0;
        if (rule.Axis == "middle")
            (axis, length) = (0.5, Share(Math.Abs(value), Math.Max(Math.Abs(low), Math.Abs(high))) * longest);
        else if (rule.Axis == "none")
            length = shortest + Share(value - low, high - low) * (longest - shortest);
        else if (low < 0)
            (axis, length) = (high <= 0 ? 1 : -low / (high - low), value < 0 ? Share(-value, -low) : Share(value, high));
        else
            length = Share(value - low, high - low);
        var styles = sheet.Workbook.Styles;
        var fill = value < 0 && !rule.NegativeSameFill ? rule.NegativeFill is { } color ? styles.Resolve(color) ?? 0xFF0000 : 0xFF0000 : styles.Resolve(rule.Colors[0]) ?? 0x638EC6;
        return new DataBar(length, axis, value < 0, null, fill & 0xFFFFFF, null, rule.Gradient, (rule.AxisColor is { } given ? styles.Resolve(given) ?? 0 : 0) & 0xFFFFFF);
    }
}
