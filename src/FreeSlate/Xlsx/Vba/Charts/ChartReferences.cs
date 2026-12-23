using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The cells a chart shows as macros name them: ranges, texts with an equals sign, arrays.</summary>
static class ChartReferences
{
    /// <summary>The cells of a range as a chart names them: Data!$A$1:$D$5, areas with commas between.</summary>
    public static string Of(RangeObject range) => string.Join(",", range.Areas.Select(area => range.Sheet.Absolute(area)));

    /// <summary>A reference in a text, "=Data!R1C2" or "=Data!$B$1", as the chart keeps it; without its equals sign.</summary>
    public static string Read(Worksheet sheet, string text)
    {
        var given = text.Trim().TrimStart('=').Trim();
        // The recorder of old names cells by numbers.
        foreach (var candidate in new[] { given, Numbered(given) })
        {
            if (candidate == null)
                continue;
            try
            {
                return ChartSource.Absolute(sheet, candidate);
            }
            catch (Exception e) when (e is ArgumentException or FormatException)
            {
            }
        }
        throw ExcelErrors.Failed();
    }

    static string? Numbered(string text)
    {
        try
        {
            return Notation.FromNumbers("=" + text, 0, 0).TrimStart('=');
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>A reference of a chart as a property gives it, with an equals sign.</summary>
    public static string Told(Worksheet sheet, string formula, ReferenceStyle style)
    {
        var text = "=" + formula.TrimStart('=');
        if (style == ReferenceStyle.A1)
            return text;
        try
        {
            return sheet.Workbook.Sheets.FirstOrDefault(s => s.HasCells) is { } any ? any.ConvertFormula(text, ReferenceStyle.A1, ReferenceStyle.R1C1) : text;
        }
        catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException)
        {
            return text;
        }
    }

    /// <summary>Turns the letters of a piece: a number of degrees, upward, downward, one beneath the other.</summary>
    public static void Turn(ChartText text, VbaValue value, string type)
    {
        switch (value.ToInt32())
        {
            case -4105:
                text.Rotation = null;
                break;
            case -4128:
                text.Rotation = 0;
                break;
            case -4171:
                text.Rotation = 90;
                break;
            case -4170:
                text.Rotation = -90;
                break;
            case -4166:
                text.Stacked = true;
                break;
            case >= -90 and <= 90 and var degrees:
                text.Rotation = degrees;
                break;
            default:
                throw ExcelErrors.CannotSet("Orientation", type);
        }
    }

    /// <summary>Numbers and texts of a macro, as a series says them itself, and whether all are numbers; null for a reference or a range.</summary>
    public static (IReadOnlyList<string?> Points, bool Numbers)? Literal(VbaValue value)
    {
        List<VbaValue> all;
        if (value.IsArray)
        {
            var array = value.AsArray!;
            all = [.. Enumerable.Range(0, array.Length).Select(array.ElementAt)];
        }
        else if (value.IsText && value.ToText().Trim() is var text && (text.StartsWith("={", StringComparison.Ordinal) || text.StartsWith('{')) && text.EndsWith('}'))
            all = [.. Split(text.TrimStart('=')[1..^1], ',').Select(p => p.Trim()).Select(p => double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? (VbaValue)number : (VbaValue)Unquoted(p))];
        else
            return null;
        var numbers = all.All(v => v.IsEmpty || v.Kind is not (VbaKind.String or VbaKind.Object or VbaKind.Error));
        return ([.. all.Select(v => v.IsEmpty || v.Kind == VbaKind.Error ? null : numbers ? v.ToDouble().ToString("R", CultureInfo.InvariantCulture) : v.ToText())], numbers);
    }

    /// <summary>Values as the arrays of charts are: numbered from 1.</summary>
    public static VbaArray Array(IReadOnlyList<VbaValue> values)
    {
        var array = new VbaArray(VbaKind.Variant, (1, values.Count));
        for (var i = 0; i < values.Count; i++)
            array[i + 1] = values[i];
        return array;
    }

    public static string Unquoted(string text) => text.Length > 1 && text[0] == '"' && text[^1] == '"' ? text[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal) : text;

    /// <summary>The parts of a text between separators that stand in no quotes, brackets or braces.</summary>
    public static List<string> Split(string text, char separator)
    {
        var parts = new List<string>();
        var (from, depth, quote) = (0, 0, '\0');
        for (var i = 0; i < text.Length; i++)
        {
            var letter = text[i];
            if (quote != '\0')
                quote = letter == quote ? '\0' : quote;
            else if (letter is '"' or '\'')
                quote = letter;
            else if (letter is '(' or '{')
                depth++;
            else if (letter is ')' or '}')
                depth--;
            else if (letter == separator && depth == 0)
            {
                parts.Add(text[from..i]);
                from = i + 1;
            }
        }
        parts.Add(text[from..]);
        return parts;
    }
}

/// <summary>What the cells of a series hold.</summary>
static class SeriesValues
{
    static string? FormulaOf(ChartSeries series, SeriesPart part) => part switch { SeriesPart.Values => series.Values, SeriesPart.Categories => series.Categories, _ => series.Sizes };

    /// <summary>The values, categories or sizes a series shows, those it says itself included; numbers from 1 for categories where it has none.</summary>
    public static IReadOnlyList<VbaValue> Of(Worksheet sheet, ChartSeries series, SeriesPart part)
    {
        if (series.Literal(part) is var (numbers, points))
            return [.. points.Select(p => p == null ? default : numbers && double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? (VbaValue)number : (VbaValue)p)];
        if (FormulaOf(series, part) is not { } formula || ChartCells.Of(sheet, formula) is not { } cells)
            return part == SeriesPart.Categories ? [.. Enumerable.Range(1, Math.Max(1, Of(sheet, series, SeriesPart.Values).Count)).Select(i => (VbaValue)i.ToString(CultureInfo.InvariantCulture))] : [];
        cells = cells.Read(true);
        var made = new VbaValue[Math.Clamp(cells.Count, 0, 1 << 20)];
        foreach (var held in cells.Filled)
        {
            if (held.Index < made.Length)
                made[held.Index] = held.Value.Kind == ValueKind.Number ? held.Value.Number : held.Value.Kind == ValueKind.Error && part == SeriesPart.Values ? default : ChartCells.Text(held, sheet.Workbook);
        }
        return made;
    }

    /// <summary>The numbers of a series; null for what is none.</summary>
    public static IReadOnlyList<double?> Numbers(Worksheet sheet, ChartSeries series, SeriesPart part) =>
        [.. Of(sheet, series, part).Select((v, i) => v.IsEmpty ? null : v.IsText ? part == SeriesPart.Categories ? i + 1.0 : 0 : (double?)v.ToDouble())];

    /// <summary>The number format of the first cell a series shows.</summary>
    public static string FormatOf(Worksheet sheet, ChartSeries? series, SeriesPart part) =>
        series != null && FormulaOf(series, part) is { } formula && ChartCells.Of(sheet, formula) is { } cells ? cells.Read(true).FirstFormat : "General";
}
