using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Slicers;

// What slicers do to their filter: items are chosen, or all are shown again. A table's column gets a filter of values, as
// Excel's slicers write it; the field of pivot tables hides its other items, in all tables of the filter at once.
public sealed partial class SlicerCache
{
    /// <summary>
    /// Lets these items through and no others, as a click on a button or a drag over several does: rows of the table are
    /// hidden, the pivot tables laid out anew. Where all are named, or none, the filter lets everything through again
    /// (measured: taking the last item away shows all).
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet of the table or a pivot table is protected, or the items are those of an OLAP source.</exception>
    public void Choose(IEnumerable<SlicerItem> items)
    {
        ArgumentNullException.ThrowIfNull(items);
        if (IsOnModel)
        {
            var named = items.ToList();
            if (named.Find(i => i.Cache != this) is { } other)
                throw new ArgumentException($"{other.Caption} is an item of another filter.", nameof(items));
            SetMembers([.. named.Select(i => i.UniqueName!).Distinct()], named.Count > 0 ? named[0].Level : 1);
            return;
        }
        var chosen = new HashSet<int>();
        foreach (var item in items)
        {
            if (item.Cache != this)
                throw new ArgumentException($"{item.Caption} is an item of another filter.", nameof(items));
            if (Now(item) is { } now)
                chosen.Add(now.Index);
        }
        Set(chosen);
    }

    /// <summary>Lets the items of these captions through and no others: Choose("North", "East").</summary>
    /// <exception cref="ArgumentException">The filter has no item of a caption.</exception>
    /// <inheritdoc cref="Choose(IEnumerable{SlicerItem})"/>
    public void Choose(params string[] captions)
    {
        ArgumentNullException.ThrowIfNull(captions);
        Choose(captions.Select(c => Item(c) ?? throw new ArgumentException($"The filter {Name} has no item {c}.", nameof(captions))).ToList());
    }

    /// <summary>
    /// Lets all items through again, as the button in the slicers' header does: of a table's column also what a filter of
    /// another kind kept away; a pivot field keeps its filters by labels, values and dates, as in Excel (measured).
    /// </summary>
    /// <inheritdoc cref="Choose(IEnumerable{SlicerItem})"/>
    public void ClearFilter()
    {
        if (IsOnModel)
            SetMembers([], 1);
        else
            Set([]);
    }

    /// <summary>What an item is by now: one asked for before the cells or the filters changed; null where there is none such any more.</summary>
    internal SlicerItem? Now(SlicerItem item) =>
        ItemsOf(item.Level) is var items && items.FirstOrDefault(i => i.Index == item.Index && i.Caption == item.Caption) is { } same ? same : items.FirstOrDefault(i => i.Caption == item.Caption);

    /// <summary>Lets an item through or keeps it away, the others as they are.</summary>
    internal void Set(SlicerItem item, bool chosen)
    {
        Changeable();
        if (Now(item) is not { } now)
            throw new InvalidOperationException($"The filter {Name} no longer has an item {item.Caption}.");
        if (IsOnModel)
        {
            // Where all are chosen the others stay so.
            var names = ItemsOf(now.Level).Where(i => i.Chosen && i.UniqueName != now.UniqueName || chosen && i.UniqueName == now.UniqueName).Select(i => i.UniqueName!).ToList();
            SetMembers(names, now.Level);
            return;
        }
        var all = Items.Where(i => i.Chosen).Select(i => i.Index).ToHashSet();
        if (chosen ? all.Add(now.Index) : all.Remove(now.Index))
            Set(all);
        else if (!chosen && all.Count == 0)
            // No item is chosen under a filter of another kind: taking one away shows all (measured).
            Set([]);
    }

    /// <summary>Refuses to change a filter whose items only a server knows.</summary>
    void Changeable()
    {
        Editing.Refusals.Unshared(Workbook);
        if (IsOlap && !IsOnModel)
            throw new InvalidOperationException("The filter is one of an OLAP source, whose server alone could answer another choice.");
    }

    /// <summary>Lets the items of these numbers through; none stands for all.</summary>
    void Set(HashSet<int> chosen)
    {
        Changeable();
        if (OfTable)
            SetTable(chosen);
        else
            SetPivot(chosen);
    }

    // ---------------------------------------------------------------- tables

    void SetTable(HashSet<int> chosen)
    {
        // A table without filter buttons is left as it is (measured).
        if (IsOutOfDate)
            return;
        if (Column is not { } column || Table is not { } table)
            throw new InvalidOperationException($"The table of the filter {Name} is gone.");
        var items = Items;
        var picked = items.Where(i => chosen.Contains(i.Index)).ToList();
        Filtering.Filter(table, column.Index + 1, picked.Count == 0 || picked.Count == items.Count ? null : Values(table, column.Index, picked));
    }

    /// <summary>
    /// The filter of a column that lets items through, as Excel's slicers write it: the texts the cells show, in the order
    /// of texts, wildcards as they are; the blank ones as a mark; dates behind them, those of the last year first, by the
    /// day, or down to the second where the cells show a time (measured with -2.5, #DIV/0!, ~a?, Center, TRUE, x*y, 6 May
    /// 2024 and 6 May 2024 7:30). An item may stand for several dates, "2025" in cells that show the year alone: Excel
    /// writes the first of them, so that the rows of the others are hidden though their item is chosen (measured); all of
    /// them are written here.
    /// </summary>
    XElement Values(Table table, int index, List<SlicerItem> picked)
    {
        var (culture, date1904) = (Workbook.Culture, Workbook.Date1904);
        XNamespace main = table.Sheet.MainNamespace;
        var filters = new XElement(main + "filters");
        if (picked.Exists(i => i.Value.IsMissing))
            filters.SetAttributeValue("blank", "1");
        var texts = picked.Where(i => i.Value.Kind is not (PivotValueKind.Missing or PivotValueKind.Date)).Select(i => i.Caption).ToHashSet(new Captions(culture));
        var dates = picked.Where(i => i.Value.Kind == PivotValueKind.Date).Select(i => i.Caption).ToHashSet(new Captions(culture));
        var groups = new HashSet<DateGroup>();
        if (dates.Count > 0)
        {
            var (sheet, range) = (table.Sheet, table.DataRange);
            var last = Math.Min(range.LastRow, sheet.Cells.Bounds() is { } bounds ? bounds.LastRow : -1);
            for (var r = range.Row; r <= last; r++)
            {
                var value = sheet[r, range.Column + index];
                if (value.IsEmpty || Shown(sheet, r, range.Column + index, value) is var shown && !dates.Contains(shown))
                    continue;
                var format = sheet.Style(r, range.Column + index).NumberFormat(culture);
                if (value.IsNumber && format.IsDateTime && DateSerial.ToDateTime(value.Number, date1904) is { } date)
                    groups.Add(ShowsTime(format) && date.TimeOfDay != TimeSpan.Zero ? new DateGroup(DateGrouping.Second, date) : new DateGroup(DateGrouping.Day, date.Date));
                else
                    // A number or a text that reads as the date does.
                    texts.Add(shown);
            }
        }
        var sorted = texts.ToList();
        sorted.Sort((a, b) => culture.Compare(a, b) is var order and not 0 ? order : string.CompareOrdinal(a, b));
        filters.Add(sorted.Select(t => new XElement(main + "filter", new XAttribute("val", PivotMarkup.Encode(t)))));
        filters.Add(groups.OrderByDescending(g => g.Date.Year).ThenBy(g => g.Date).ThenBy(g => g.Grouping).Select(g => FilterColumns.Item(main, g)));
        return new XElement(main + "filterColumn", new XAttribute("colId", index.ToString(CultureInfo.InvariantCulture)), filters);
    }

    /// <summary>Whether a number format shows hours, minutes or seconds.</summary>
    static bool ShowsTime(NumberFormat format) => format.NumberSections.Any(s => s.SystemTime || s.Tokens.Any(t => t.Kind is TokenKind.Hour or TokenKind.Minute or TokenKind.Second
        or TokenKind.SubSecond or TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds or TokenKind.AmPm));

    // ---------------------------------------------------------------- pivot tables

    /// <summary>
    /// Hides the other items in the field of every pivot table of the filter. A filter that no table is tied to takes the
    /// choice and does nothing with it (measured).
    /// </summary>
    void SetPivot(HashSet<int> chosen)
    {
        var tables = PivotTables;
        if (tables.Count == 0)
            return;
        if (PivotField is not { } field)
            throw new InvalidOperationException($"The field of the filter {Name} is gone.");
        if (!field.Cache.HasRecords)
            throw new InvalidOperationException(PivotTable.NoData);
        var known = Items.Select(i => i.Index).ToHashSet();
        var all = !known.Overlaps(chosen) || known.IsSubsetOf(chosen);
        var index = field.Index;
        PivotChange.Run(Workbook, tables, null, () =>
        {
            foreach (var table in tables)
                table.Pick(index, all ? null : chosen);
        });
    }
}
