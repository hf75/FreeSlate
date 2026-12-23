using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Puts subtotals into a list and takes them out (see <see cref="Worksheet.Subtotal(RangeRef, int, PivotFunction, IReadOnlyList{int}, bool, bool, bool)"/>).</summary>
static class Subtotals
{
    /// <summary>The numbers SUBTOTAL has for the functions, in the order of <see cref="PivotFunction"/>.</summary>
    static readonly int[] numbers = [9, 3, 1, 4, 5, 6, 2, 7, 8, 10, 11];

    /// <summary>The label of the totals over all, by function: those of English beside its names, and of German as measured.</summary>
    static readonly string[] english = ["Grand Total", "Grand Count", "Grand Average", "Grand Max", "Grand Min", "Grand Product", "Grand Count", "Grand StdDev", "Grand StdDevp", "Grand Var", "Grand Varp"];
    static readonly string[] german =
    [
        "Gesamtergebnis", "Gesamtanzahl", "Gesamtmittelwert", "Gesamtmaximum", "Gesamtminimum", "Gesamtprodukt", "Gesamtanzahl", "Gesamtstandardabweichung (Stichprobe)",
        "Gesamtstandardabweichung (Grundgesamtheit)", "Gesamtvarianz", "Gesamtvarianz",
    ];

    public static RangeRef Add(Worksheet sheet, RangeRef range, int column, PivotFunction function, IReadOnlyList<int> totals, bool replace, bool breaks, bool above)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        Refusals.Unshared(sheet.Workbook);
        if (column < range.Column || column > range.LastColumn || totals.Count == 0 || totals.Any(t => t < range.Column || t > range.LastColumn))
            throw new ArgumentException("The columns must be some of the range's.", nameof(column));
        sheet.Load();
        range = range with { LastRow = Math.Min(range.LastRow, Math.Max(range.Row, sheet.Cells.RowCount - 1)) };
        if (range.Rows < 2)
            throw new InvalidOperationException("The list needs a row of headers and a row below it.");
        if (sheet.Workbook.Tables.Any(t => t.Sheet == sheet && t.Range.Intersects(range)))
            throw new InvalidOperationException(Refusals.Table);
        if (replace)
            range = Remove(sheet, range);
        var sums = totals.Distinct().Order().ToList();

        // The label stands in the column grouped by; where that has a total itself in the nearest one before it that has
        // none, which is put in where there is no such column (measured).
        var label = column;
        while (label >= range.Column && sums.Contains(label))
            label--;
        if (label < range.Column)
        {
            sheet.InsertColumns(range.Column);
            (label, column) = (range.Column, column + 1);
            sums = [.. sums.Select(s => s + 1)];
            range = range with { LastColumn = range.LastColumn + 1 };
        }

        var culture = sheet.Workbook.Culture;
        var words = PivotWords.For(culture);
        var details = new List<int>();
        var grand = new List<int>();
        for (var r = range.Row + 1; r <= range.LastRow; r++)
        {
            if (!IsTotal(sheet, r, range))
                details.Add(r);
            else if (sheet.RowOutlineLevel(r) == 0)
                grand.Add(r);
        }
        if (details.Count == 0)
            return range;
        // A list with totals keeps them on their side.
        if (details[^1] - range.Row != details.Count)
            above = !sheet.SummaryBelow;
        else if (sheet.SummaryBelow == above)
            sheet.SummaryBelow = !above;

        // Runs of rows alike, broken by the totals there are; rows with nothing in the column get no total.
        var groups = new List<(int First, int Last)>();
        foreach (var r in details)
        {
            if (groups.Count > 0 && groups[^1].Last == r - 1 && culture.Compare(Shown(sheet, r, column), Shown(sheet, r - 1, column)) == 0)
                groups[^1] = (groups[^1].First, r);
            else
                groups.Add((r, r));
        }
        var number = numbers[(int)function];
        var overall = !grand.Any(g => sums.All(s => Total(sheet, g, s) == number));
        var word = culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? german[(int)function] : english[(int)function];
        var item = function == PivotFunction.Sum ? words.ItemTotal : "{0} " + words.Functions[(int)function];
        // A total over all stands above those of the groups in the outline: the first moves everything else one level deeper.
        // Totals above their groups are put in above those there are, and the outline follows the rows (measured): one put
        // in takes the level of the row that was there and moves what its group reaches over one level deeper, unless a
        // total stands there already that is of the same rows.
        var deeper = overall && grand.Count == 0 ? above ? 1 : 2 : above ? 0 : 1;
        if (details.Max(r => sheet.RowOutlineLevel(r)) + deeper + (above ? 1 : 0) > 7)
            throw new InvalidOperationException("An outline has no more than seven levels of groups.");
        foreach (var r in details)
            Deepen(sheet, r, deeper);
        var level = sheet.RowOutlineLevel(details[0]) - 1;
        var listed = details.ToHashSet();

        // From the end on, so that the places of the rows before stay; formulas move with their cells.
        var (from, to) = (details[0], details[^1]);
        if (overall && !above)
            Put(sheet, range.LastRow + 1 - grand.Count(g => g > to), below: true, range, 0, label, word, sums, number, from, to);
        var labelled = new List<int>();
        for (var i = groups.Count - 1; i >= 0; i--)
        {
            var (first, last) = groups[i];
            // Cells that show nothing are no group (measured: blank ones, empty texts, the format ;;;).
            if (Shown(sheet, first, column) is not { Length: > 0 } shown)
                continue;
            var text = string.Format(System.Globalization.CultureInfo.InvariantCulture, item, shown);
            var at = above ? i > 0 ? groups[i - 1].Last + 1 : range.Row + 1 + grand.Count(g => g < first) : last + 1;
            var same = at < first && !listed.Contains(last + 1);
            Put(sheet, at, !above, range, above ? sheet.RowOutlineLevel(at) : level, label, text, sums, number, above ? first + 1 : first, above ? last + 1 : last, label == column ? sheet.StyleIndex(first, column) : null);
            for (var r = at + 1; above && !same && r <= last + 1; r++)
                Deepen(sheet, r, 1);
            labelled.Insert(0, at);
        }
        if (overall && above)
            Put(sheet, range.Row + 1, below: false, range, 0, label, word, sums, number, from + labelled.Count(p => p <= from) + 1, to + labelled.Count + 1);
        range = range with { LastRow = range.LastRow + labelled.Count + (overall ? 1 : 0) };

        // Each group begins a page: a break behind its totals, for the last one behind the totals over all, or before those above it.
        if (breaks)
        {
            for (var i = 0; i < labelled.Count; i++)
            {
                if (above && i > 0)
                    sheet.AddRowBreak(labelled[i] + i + (overall ? 1 : 0));
                else if (!above)
                    sheet.AddRowBreak(i == labelled.Count - 1 ? range.LastRow + 1 : labelled[i] + i + 1);
            }
        }
        SheetSections.OutlineDepth(sheet, rows: true);
        RangeEditor.Done(sheet.Workbook, [sheet]);
        return range;
    }

    /// <summary>Puts in the row of a total: it looks like the row above it, or the one below where totals stand above.</summary>
    static void Put(Worksheet sheet, int row, bool below, RangeRef range, int level, int label, string text, List<int> sums, int number, int first, int last, int? look = null)
    {
        sheet.InsertRows(row);
        if (!below)
            Look(sheet, row + 1, row);
        // Its formats by condition are those of that row too, but what is asked of the list's entries is not asked of totals.
        var line = new RangeRef(row, range.Column, row, range.LastColumn);
        SheetMarkup.Extend(sheet, below ? line with { Row = row - 1, LastRow = row - 1 } : line with { Row = row + 1, LastRow = row + 1 }, line, down: true, SheetMarkup.Kinds.Conditions);
        sheet.CutValidations(line with { Column = 0, LastColumn = Grid.Columns - 1 });
        sheet.Cells.EnsureRow(row).OutlineLevel = (byte)level;
        sheet.SetValue(row, label, CellValue.From(text));
        // The label looks like the cell whose text it takes, the first of its group (measured), in bold.
        if (look is { } style)
            sheet.Cells.Ensure(row, label).Style = style;
        sheet.Format(new RangeRef(row, label, row, label), new FormatChange { Bold = true });
        foreach (var s in sums)
            sheet.SetFormula(row, s, $"SUBTOTAL({number},{CellRef.ColumnName(s)}{first + 1}:{CellRef.ColumnName(s)}{last + 1})");
    }

    /// <summary>Gives a row the look of another: its height and format, and the formats of its cells.</summary>
    static void Look(Worksheet sheet, int from, int to)
    {
        var cells = sheet.Cells;
        if (cells.Row(to) != null)
            cells.Drop(to);
        if (cells.Row(from) is not { } source)
            return;
        const RowFlags Own = RowFlags.CustomFormat | RowFlags.CustomHeight;
        var row = cells.EnsureRow(to);
        (row.Height, row.Style, row.Flags) = (source.Height, source.Style, row.Flags & ~Own | source.Flags & Own);
        for (var i = 0; i < source.Count; i++)
        {
            if (source.Cells[i].Style != 0)
                cells.Ensure(to, source.Cells[i].Column).Style = source.Cells[i].Style;
        }
    }

    static void Deepen(Worksheet sheet, int row, int by)
    {
        var line = sheet.Cells.EnsureRow(row);
        if (line.OutlineLevel + by > 7)
            throw new InvalidOperationException("An outline has no more than seven levels of groups.");
        line.OutlineLevel += (byte)by;
    }

    /// <summary>What a cell shows: rows that show the same in the column grouped by are of one group (measured: 1 and 1.00 are not).</summary>
    // 12.5 with a format of its own and without are one group, and so are an entity and a text alike (measured).
    static string Shown(Worksheet sheet, int row, int column) => sheet[row, column] is not { IsEmpty: false } value ? ""
        : value.Rich != null || sheet.ShowsNoText(row, column) ? sheet.Called(row, column) : sheet.Shown(value, row, column, 1 << 15, 100);

    static bool IsTotal(Worksheet sheet, int row, RangeRef range) => Enumerable.Range(range.Column, range.Columns).Any(c => Total(sheet, row, c) != null);

    /// <summary>The function a cell's SUBTOTAL has; null for a cell with anything else.</summary>
    static int? Total(Worksheet sheet, int row, int column) =>
        sheet.Formula(row, column) is { } formula && formula.StartsWith("=SUBTOTAL(", StringComparison.OrdinalIgnoreCase) && formula.IndexOf(',') is > 0 and var comma
            && int.TryParse(formula.AsSpan(10, comma - 10), out var number) ? number : null;

    /// <summary>Takes the rows of subtotals out of a range, with the outline and the page breaks they brought.</summary>
    public static RangeRef Remove(Worksheet sheet, RangeRef range)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        Refusals.Unshared(sheet.Workbook);
        sheet.Load();
        range = range with { LastRow = Math.Min(range.LastRow, Math.Max(range.Row, sheet.Cells.RowCount - 1)) };
        var totals = Enumerable.Range(range.Row, range.Rows).Where(r => IsTotal(sheet, r, range)).ToList();
        if (totals.Count == 0)
            return range;
        foreach (var r in sheet.RowBreaks.Where(b => b > range.Row && b <= range.LastRow + 1).ToList())
            sheet.RemoveRowBreak(r);
        for (var i = totals.Count - 1; i >= 0; i--)
        {
            var end = i;
            while (i > 0 && totals[i - 1] == totals[i] - 1)
                i--;
            sheet.DeleteRows(totals[i], end - i + 1);
        }
        range = range with { LastRow = range.LastRow - totals.Count };
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            if (sheet.Cells.Edit(r) is { } row)
                (row.OutlineLevel, row.Flags) = (0, row.Flags & ~RowFlags.Collapsed);
        }
        SheetSections.OutlineDepth(sheet, rows: true);
        RangeEditor.Done(sheet.Workbook, [sheet]);
        return range;
    }
}
