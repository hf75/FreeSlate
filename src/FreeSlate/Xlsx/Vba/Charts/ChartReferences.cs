using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formulas;
using NumberFormat = FreeSlate.Xlsx.Formats.NumberFormat;
using FreeSlate.Xlsx.Styles;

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
    public static string Told(Worksheet sheet, string formula, ReferenceStyle style, bool local = false)
    {
        var text = "=" + formula.TrimStart('=');
        if (style == ReferenceStyle.A1)
            return text;
        try
        {
            return sheet.Workbook.Sheets.FirstOrDefault(s => s.HasCells) is { } any ? any.ConvertFormula(text, ReferenceStyle.A1, ReferenceStyle.R1C1) is var numbered && local ? Localized(sheet.Workbook.Culture, numbered) : numbered : text;
        }
        catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException)
        {
            return text;
        }
    }

    /// <summary>A reference by numbers with the letters of a language: Data!R1C2 is Data!Z1S2 in German. Names of sheets in quotes stay as they are.</summary>
    static string Localized(Culture culture, string text)
    {
        if (culture.RowLetter == 'R' && culture.ColumnLetter == 'C')
            return text;
        var written = text.ToCharArray();
        for (var (i, quoted) = (1, false); i < text.Length; i++)
        {
            if (text[i] == '\'')
                quoted = !quoted;
            if (quoted || text[i] is not ('R' or 'C') || i + 1 == text.Length || !char.IsAsciiDigit(text[i + 1]))
                continue;
            if (text[i] == 'R' ? !char.IsLetterOrDigit(text[i - 1]) : text[i - 1] is '!' or ':' or '=' or ',' or '(' || char.IsAsciiDigit(text[i - 1]))
                written[i] = text[i] == 'R' ? culture.RowLetter : culture.ColumnLetter;
        }
        return new string(written);
    }

    /// <summary>A number format a macro gives to a piece of a chart. Unlike those of cells it has the separators of the program's language beside the English words, though the property is named without a word of that (measured: "0.0" is one of thousands in German).</summary>
    public static string FormatGiven(VbaValue value, Workbook book, string type) => NumberFormat.FromMixed(value.ToText(), book.Culture) ?? throw ExcelErrors.CannotSet("NumberFormat", type);

    /// <summary>The same told.</summary>
    public static string FormatTold(string code, Workbook book) => NumberFormat.ToMixed(code, book.Culture);

    /// <summary>What the first of the cells of a reference says now; null where it leads to none.</summary>
    public static string? WordsOf(Worksheet sheet, string reference) =>
        ChartCells.Of(sheet, reference) is { } cells ? cells.Read(false).Filled is [var first, ..] ? ChartCells.Text(first, sheet.Workbook) : "" : null;

    /// <summary>
    /// HorizontalAlignment, VerticalAlignment and ReadingOrder of a text of a chart. Only the one along its lines says something: of a turned text that is VerticalAlignment, and what the other is given
    /// changes nothing, whatever it is (measured).
    /// </summary>
    public static void Aligned<T>(VbaTypeBuilder<T> t, Func<T, ChartText> text) where T : VbaObject
    {
        t.Property("HorizontalAlignment", o => IsTurned(text(o)) ? -4108 : text(o).Alignment switch { HorizontalAlignment.Left => -4131, HorizontalAlignment.Right => -4152, HorizontalAlignment.Justify => -4130, HorizontalAlignment.Distributed => -4117, _ => -4108 }, (o, value) =>
        {
            if (!IsTurned(text(o)))
                text(o).Alignment = value.ToInt32() switch { -4131 or 1 => HorizontalAlignment.Left, -4108 or 7 => HorizontalAlignment.Center, -4152 => HorizontalAlignment.Right, -4130 => HorizontalAlignment.Justify, -4117 or 5 => HorizontalAlignment.Distributed, _ => throw DrawingErrors.Failed() };
        });
        t.Property("VerticalAlignment", o => !IsTurned(text(o)) ? -4108 : text(o) is { Alignment: HorizontalAlignment.Left or HorizontalAlignment.Right } said ? said.Alignment == HorizontalAlignment.Left == said.Rotation > 0 ? -4107 : -4160 : -4108, (o, value) =>
        {
            if (IsTurned(text(o)))
                text(o).Alignment = value.ToInt32() switch { -4108 or -4117 or -4130 => HorizontalAlignment.Center, -4107 => text(o).Rotation > 0 ? HorizontalAlignment.Left : HorizontalAlignment.Right, -4160 => text(o).Rotation > 0 ? HorizontalAlignment.Right : HorizontalAlignment.Left, _ => throw DrawingErrors.Failed() };
        });
        ReadFrom(t, text);

        static bool IsTurned(ChartText text) => text.Rotation is 90 or -90;
    }

    public static void ReadFrom<T>(VbaTypeBuilder<T> t, Func<T, ChartText> text) where T : VbaObject =>
        t.Property("ReadingOrder As Long", o => text(o).RightToLeft switch { true => -5004, false => -5003, _ => -5002 }, (o, value) => text(o).RightToLeft = value.ToInt32() switch { -5002 => null, -5003 => false, -5004 => true, _ => throw DrawingErrors.Failed() });

    /// <summary>Turns the letters of a piece: a number of degrees, upward, downward, one beneath the other.</summary>
    public static void Turn(ChartText text, VbaValue value)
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
                throw DrawingErrors.Failed();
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
    /// <param name="told">Whether they are wanted as macros are told them: numbers among the categories as the texts one sees, errors but #N/A among the values as 0.</param>
    /// <param name="whole">Whether the categories that are filtered out are among them.</param>
    public static IReadOnlyList<VbaValue> Of(Worksheet sheet, ChartSeries series, SeriesPart part, bool told = false, bool whole = false)
    {
        var all = All(sheet, series, part, told);
        return !whole && series.Holder.FilteredCategories is { Count: > 0 } left ? [.. all.Where((_, i) => !left.Contains(i))] : all;
    }

    /// <summary>Whether none of the cells of a series shows: Excel leaves it out of the series then (measured: vbaexcel3/11, OddCells).</summary>
    public static bool AreHidden(Worksheet sheet, ChartSeries series) => !series.Holder.ShowsHiddenCells && !series.Holder.OfTable && series.Values is { } formula && ChartCells.Of(sheet, formula) is { } cells && (cells.Hides(true) || cells.Hides(false));

    static IReadOnlyList<VbaValue> All(Worksheet sheet, ChartSeries series, SeriesPart part, bool told)
    {
        if (series.Literal(part) is var (numbers, points))
            return [.. points.Select(p => p == null ? default : told && part == SeriesPart.Categories && double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out var written)
                ? (VbaValue)written.ToString(sheet.Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? CultureInfo.GetCultureInfo("de-DE") : CultureInfo.InvariantCulture) : numbers && double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? (VbaValue)number : (VbaValue)p)];
        if (series.Held(part) is { } kept)
            return [.. kept.Select(p => part == SeriesPart.Categories ? (VbaValue)(p ?? "") : p != null && double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : VbaValue.Empty)];
        if (FormulaOf(series, part) is not { } formula || ChartCells.Of(sheet, formula) is not { } cells)
            return part == SeriesPart.Categories ? [.. Enumerable.Range(1, Math.Max(1, All(sheet, series, SeriesPart.Values, false).Count)).Select(i => (VbaValue)i.ToString(CultureInfo.InvariantCulture))] : [];
        // Names of several levels are told in one text for each point (measured: "Q1 24").
        if (part == SeriesPart.Categories && cells is { IsPlain: true, IsBlock: true })
        {
            var down = ChartCells.Of(sheet, series.Values) is not { Down: false };
            var levels = Enumerable.Range(0, cells.Lines(down)).Select(line => cells.Read(!series.Holder.ShowsHiddenCells, down, line)).ToList();
            var names = new string[Math.Clamp(levels[0].Count, 0, 1 << 20)];
            Array.Fill(names, "");
            foreach (var level in levels)
            {
                foreach (var held in level.Filled.Where(h => h.Index < names.Length))
                    names[held.Index] += (names[held.Index].Length > 0 ? " " : "") + ChartCells.Text(held, sheet.Workbook);
            }
            return [.. names.Select(n => (VbaValue)n)];
        }
        cells = cells.Read(!series.Holder.ShowsHiddenCells);
        var made = new VbaValue[Math.Clamp(cells.Count, 0, 1 << 20)];
        // Names that are numbers throughout are told as such (measured: vbaexcel3/11, Formats, and 12, Uneven).
        told &= part != SeriesPart.Categories || cells.Filled.Count < cells.Count || cells.Filled.Exists(h => h.Value.Kind != ValueKind.Number);
        if (told && part == SeriesPart.Categories)
            Array.Fill(made, "");
        foreach (var held in cells.Filled)
        {
            if (held.Index < made.Length)
                made[held.Index] = held.Value.Kind == ValueKind.Number && !(told && part == SeriesPart.Categories) ? held.Value.Number : part == SeriesPart.Values && held.Value.Kind == ValueKind.Logical ? held.Value.Number
                    : held.Value.Kind == ValueKind.Error && part == SeriesPart.Values ? held.Value.Error == CellError.NotAvailable ? VbaValue.Empty : 0.0 : ChartCells.Text(held, sheet.Workbook);
        }
        return made;
    }

    /// <summary>The numbers of a series; null for what is none.</summary>
    public static IReadOnlyList<double?> Numbers(Worksheet sheet, ChartSeries series, SeriesPart part) =>
        [.. Of(sheet, series, part).Select((v, i) => v.IsEmpty ? null : v.IsText ? part == SeriesPart.Categories ? i + 1.0 : 0 : (double?)v.ToDouble())];

    /// <summary>The number format of the first cell a series shows.</summary>
    public static string FormatOf(Worksheet sheet, ChartSeries? series, SeriesPart part) =>
        series?.HeldFormat is { } kept ? part == SeriesPart.Values ? kept : "General" : series != null && FormulaOf(series, part) is { } formula && ChartCells.Of(sheet, formula) is { } cells ? cells.Read(!series.Holder.ShowsHiddenCells).FirstFormat : "General";
}
