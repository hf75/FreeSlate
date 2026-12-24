using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Something of a pivot table: the table itself, a field, an item. When the table goes, its members raise an error.</summary>
abstract partial class PivotPart(PivotTable table) : SheetPart(table.Sheet)
{
    /// <summary>The table, whether it is still there or not.</summary>
    protected PivotTable OriginTable { get; } = table;

    /// <exception cref="VbaException">The table is gone, with its sheet or by itself.</exception>
    public PivotTable Table => (OriginTable.OnSheet ? Sheet.PivotTables : Book.SheetlessPivotTables).Contains(OriginTable) ? OriginTable : throw ExcelErrors.Gone();

    public override VbaObject? Parent => new PivotTableObject(Table);

    /// <summary>
    /// Has the engine change the table. What it refuses is error 1004 with its reason; what a value cannot be, with Excel's words for the property.
    /// </summary>
    protected void Set(string property, Action change)
    {
        try
        {
            change();
        }
        catch (Exception e) when (e is ArgumentException or FormatException)
        {
            throw ExcelErrors.CannotSet(property, Type.Name);
        }
        Excel.Pend(Book);
    }

    /// <summary>The same for a method.</summary>
    protected void Do(string method, Action change)
    {
        try
        {
            change();
        }
        catch (Exception e) when (e is ArgumentException or FormatException)
        {
            throw ExcelErrors.MethodFailed(method, Type.Name);
        }
        Excel.Pend(Book);
    }

    /// <summary>Tells the procedures that wait for it that the table was laid out anew; the one behind a chart has no sheet to tell them.</summary>
    internal ValueTask UpdatedAsync() => !OriginTable.OnSheet ? default : Excel.RaiseAsync(Sheet, "PivotTableUpdate", "SheetPivotTableUpdate", new PivotTableObject(Table));

    /// <summary>Cells of the table's sheet.</summary>
    /// <exception cref="VbaException">Error 1004: the table stands behind a chart, on no sheet (measured).</exception>
    internal RangeObject Cells(RangeRef range) => OriginTable.OnSheet ? new(Sheet, range) : throw ExcelErrors.Failed();

    /// <summary>Several cells of the table's sheet; an error where the table shows none now.</summary>
    internal RangeObject Cells(IReadOnlyList<RangeRef> ranges, string property) => ranges.Count == 0 || !OriginTable.OnSheet ? throw ExcelErrors.CannotGet(property, Type.Name)
        : ranges.Count == 1 ? new RangeObject(Sheet, ranges[0]) : new RangeObject(Sheet, ranges);
}

/// <summary>Where pivot tables come from and go to, as macros name it.</summary>
static class PivotPlaces
{
    /// <summary>
    /// The cells a value names: a range, or a text as the recorder writes it, "Sheet2!R3C1", in the letters of the workbook's language too ("Tabelle2!Z3S1"); null where it names none.
    /// </summary>
    public static RangeObject? Read(ExcelApplication excel, Worksheet sheet, VbaValue value)
    {
        if (value.AsObject is RangeObject range)
            return range;
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        if (value.IsMissing || !value.IsText)
            return null;
        var text = value.ToText().Trim().TrimStart('=');
        if (text.Length == 0)
            return null;
        var home = sheet.HasCells ? sheet : sheet.Workbook.Sheets.FirstOrDefault(s => s.HasCells);
        if (home == null)
            return null;
        foreach (var candidate in new[] { Numbered(text), Numbered(English(text, sheet.Workbook.Culture)), text })
        {
            if (candidate == null)
                continue;
            if (Plain(home, candidate) is { } plain)
                return plain;
            try
            {
                if (excel.CellsOf(home, candidate) is { } cells)
                    return cells;
            }
            catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException)
            {
            }
        }
        return null;
    }

    /// <summary>"Sheet2!$A$3:$C$9" or "'My data'!A1": the cells of one sheet of the workbook; null for anything else.</summary>
    static RangeObject? Plain(Worksheet home, string text)
    {
        var bang = text.LastIndexOf('!');
        if (!RangeRef.TryParse(text[(bang + 1)..].Replace("$", "", StringComparison.Ordinal), out var range))
            return null;
        if (bang < 0)
            return new RangeObject(home, range);
        var name = text[..bang];
        if (name.Length > 2 && name[0] == '\'' && name[^1] == '\'')
            name = name[1..^1].Replace("''", "'", StringComparison.Ordinal);
        return home.Workbook.Sheet(name) is { HasCells: true } sheet ? new RangeObject(sheet, range) : null;
    }

    static string? Numbered(string? text)
    {
        if (text == null)
            return null;
        try
        {
            return Notation.FromNumbers("=" + text, 0, 0).TrimStart('=');
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>"Tabelle1!Z1S1:Z9S4" with the letters English has for rows and columns; null for a text that is no such range.</summary>
    static string? English(string text, Culture culture)
    {
        var at = text.LastIndexOf('!') + 1;
        var parts = text[at..].Split(':');
        if (parts.Length > 2)
            return null;
        var (row, column) = (char.ToUpperInvariant(culture.RowLetter), char.ToUpperInvariant(culture.ColumnLetter));
        var made = new List<string>();
        foreach (var part in parts)
        {
            var upper = part.ToUpperInvariant();
            var split = upper.IndexOf(column);
            if (split < 2 || upper[0] != row || !IsNumber(upper.AsSpan(1, split - 1)) || !IsNumber(upper.AsSpan(split + 1)))
                return null;
            made.Add("R" + upper[1..split] + "C" + upper[(split + 1)..]);
        }
        return text[..at] + string.Join(":", made);

        static bool IsNumber(ReadOnlySpan<char> digits) => digits.Length is > 0 and < 8 && digits.IndexOfAnyExceptInRange('0', '9') < 0;
    }

    /// <summary>What a pivot table summarizes, as the engine takes it: a table's or a name's name, or cells with their sheet.</summary>
    /// <exception cref="VbaException">Error 1004: there is no such source.</exception>
    public static string Source(ExcelApplication excel, Workbook book, VbaValue value)
    {
        if (value.AsObject is { } holder and not RangeObject)
            value = holder.GetDefault();
        if (value.IsText)
        {
            var name = value.ToText().Trim().TrimStart('=');
            if (book.Tables[name] != null || book.Names[name] != null)
                return name;
        }
        var home = book.ActiveSheet.HasCells ? book.ActiveSheet : book.Sheets.FirstOrDefault(s => s.HasCells) ?? throw ExcelErrors.Failed();
        var cells = Read(excel, home, value) ?? throw ExcelErrors.Failed("The PivotTable source is no range, table or name of the workbook.");
        if (cells.Sheet.Workbook != book || cells.Areas.Count != 1)
            throw ExcelErrors.Failed("The PivotTable source is no range, table or name of the workbook.");
        // A single cell stands for the list around it, as in Excel's window.
        var area = cells.Area.IsSingleCell ? cells.Sheet.CurrentRegion(cells.Area.Row, cells.Area.Column) : cells.Area;
        return Culture.EnUS.SheetName(cells.Sheet.Name) + "!" + area.ToString();
    }

    /// <summary>The source of a cache as its property gives it: "Sheet1!R1C1:R13C4", in the letters of the workbook's language ("Z1S1:Z13S4"), or the name of a table.</summary>
    public static VbaValue Told(PivotCache cache, Culture culture)
    {
        if (cache.SourceKind == PivotSourceKind.Consolidation)
        {
            return CellValues.List([.. cache.Ranges.Select(r =>
            {
                var parts = new List<VbaValue> { ByNumbers(r.Source, culture) };
                parts.AddRange(r.Items.Select(i => (VbaValue)(i ?? "")));
                return CellValues.List(parts);
            })]);
        }
        return cache.SourceName is { } name ? name : cache.Source is { } source ? ByNumbers(source, culture) : throw ExcelErrors.CannotGet("SourceData", "PivotCache");
    }

    static string ByNumbers(string source, Culture culture)
    {
        var at = source.LastIndexOf('!') + 1;
        return RangeRef.TryParse(source.AsSpan(at), out var range)
            ? source[..at] + string.Create(CultureInfo.InvariantCulture, $"{culture.RowLetter}{range.Row + 1}{culture.ColumnLetter}{range.Column + 1}:{culture.RowLetter}{range.LastRow + 1}{culture.ColumnLetter}{range.LastColumn + 1}") : source;
    }

    /// <summary>The names in an argument that is one name or an array of them; null where it was left out.</summary>
    public static List<string>? Names(VbaValue value)
    {
        if (value.IsMissing || value.IsEmpty)
            return null;
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        return value.AsArray is { } array ? [.. Enumerable.Range(0, array.Length).Select(i => array.ElementAt(i)).Select(v => v.AsObject is { } one ? one.GetDefault().ToText() : v.ToText())] : [value.ToText()];
    }
}
