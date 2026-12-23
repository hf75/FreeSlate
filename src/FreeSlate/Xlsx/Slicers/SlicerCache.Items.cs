using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Slicers;

// The items: of a table's column from its cells and the table's filters, of pivot tables from what the file says of them.
public sealed partial class SlicerCache
{
    /// <summary>
    /// The items in the order their buttons stand: numbers and dates by their value, texts, logical values, errors, the
    /// blank one last, whichever way they are sorted; those without data behind the others where
    /// <see cref="CrossFilter"/> says so. Items the slicers do not show (<see cref="SlicerCrossFilter.Hidden"/>) are among
    /// them; <see cref="Slicer.Items"/> has the others alone.
    /// </summary>
    public IReadOnlyList<SlicerItem> Items => ItemsOf(IsOlap ? Slicers.FirstOrDefault()?.Level ?? 0 : 0);

    /// <summary>An item by its caption (letters in either case); null where the filter has none such.</summary>
    public SlicerItem? Item(string caption)
    {
        ArgumentNullException.ThrowIfNull(caption);
        var (items, culture) = (Items, Workbook.Culture);
        return items.FirstOrDefault(i => i.Caption == caption) ?? items.FirstOrDefault(i => i.Caption.Length == caption.Length && culture.SameStretch(i.Caption, caption));
    }

    (int Revision, int Writes, Culture Culture) known;
    readonly Dictionary<int, (IReadOnlyList<SlicerItem> All, IReadOnlyList<SlicerItem> Shown)> lists = [];

    internal IReadOnlyList<SlicerItem> ItemsOf(int level) => Lists(level).All;

    /// <summary>The items slicers have buttons for: without those that are not to be shown.</summary>
    internal IReadOnlyList<SlicerItem> ShownOf(int level) => Lists(level).Shown;

    (IReadOnlyList<SlicerItem> All, IReadOnlyList<SlicerItem> Shown) Lists(int level)
    {
        // The cells and the filters are looked through once for all slicers and all of what is drawn of them.
        var now = (Workbook.Revision, Workbook.Parts.Writes, Workbook.Culture);
        if (known != now)
        {
            lists.Clear();
            known = now;
        }
        if (!lists.TryGetValue(level, out var items))
        {
            var all = OfTable ? TableItems() : IsOlap ? OlapItems(level) : PivotItems();
            var (hides, lost) = (CrossFilter == SlicerCrossFilter.Hidden, !ShowsLostItems);
            lists[level] = items = (all, hides || lost ? all.FindAll(i => (!hides || i.HasData) && (!lost || !i.IsLost)) : all);
        }
        return items;
    }

    // ---------------------------------------------------------------- tables

    /// <summary>
    /// The values of the table's column, each once by the text its first cell shows (letters in either case and blanks
    /// around it alike), as the list of the table's filter has them. Chosen are those the column's filter names; a filter
    /// of another kind (a condition, the top ones, a color) chooses none (measured: with more than 5 all items of the
    /// column are bare). With data are those in a row that all other columns' filters let through. A table without the
    /// buttons of its filter has no items for slicers (Excel shows a bar in their place that calls the slicer out of date).
    /// </summary>
    List<SlicerItem> TableItems()
    {
        if (Column is not { } column || Table is not { } table || Filtering.Markup(table) == null)
            return [];
        var (sheet, culture) = (table.Sheet, Workbook.Culture);
        sheet.Load();
        var range = table.DataRange;
        var place = range.Column + column.Index;
        var (own, others) = Filters(table, column.Index);
        var values = new List<(string Caption, PivotValue Value, int Row, bool HasData)>();
        var places = new Dictionary<string, int>(new Captions(culture));
        var blank = -1;
        var last = Math.Min(range.LastRow, sheet.Cells.Bounds() is { } bounds ? bounds.LastRow : -1);
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            // Below the last cell that holds anything are blanks alone: one of them stands for all.
            if (r > last && blank >= 0 && values[blank].HasData)
                break;
            var value = r > last ? CellValue.Empty : sheet[r, place];
            var caption = value.IsEmpty ? "" : Shown(sheet, r, place, value);
            int at;
            if (caption.Length == 0)
            {
                if (blank < 0)
                {
                    blank = values.Count;
                    values.Add((PivotWords.For(culture).Blank, PivotValue.Missing, r, false));
                }
                at = blank;
            }
            else if (!places.TryGetValue(caption, out at))
            {
                places[caption] = at = values.Count;
                var dates = value.IsNumber && sheet.Style(r, place).NumberFormat(culture).IsDateTime;
                // An entity, a picture or a number with a format of its own stands among the texts by what it shows (measured:
                // 12.5, "#FIELD!", "12.500", "A flag", "Berlin", TRUE, #VALUE!, #N/A).
                values.Add((caption, value.Rich != null || value.IsRichError ? PivotValue.FromText(caption) : dates ? PivotValue.FromDate(value.Number) : PivotValue.FromCell(value), r, false));
            }
            if (!values[at].HasData && others.TrueForAll(test => test(r)))
                values[at] = values[at] with { HasData = true };
        }
        var order = Order(values.ConvertAll(v => v.Value));
        var chosen = own.Values ? own.Test : _ => false;
        return Placed(order.Select(i => new SlicerItem(this, i, values[i].Caption, values[i].Value, chosen == null || chosen(values[i].Row), values[i].HasData, values[i].Row)));
    }

    /// <summary>The text of a cell as filters know it: as its number format shows it, without the blanks around it.</summary>
    internal static string Shown(Worksheet sheet, int row, int column, in CellValue value)
    {
        if (value.Rich != null || value.IsRichError)
            return FilterColumns.Shown(sheet, row, column);
        var book = sheet.Workbook;
        var text = value.IsText ? value.Text : sheet.Style(row, column).NumberFormat(book.Culture).Format(value, book.Culture, book.Date1904).Text;
        return text.Trim(' ');
    }

    /// <summary>What a table filters: the column's own filter, and the tests of the others.</summary>
    static ((bool Values, Func<int, bool>? Test) Own, List<Func<int, bool>> Others) Filters(Table table, int index)
    {
        (bool Values, Func<int, bool>? Test) own = (true, null);
        var others = new List<Func<int, bool>>();
        if (Filtering.Markup(table) is not { } filter || Filtering.Range(table) is not { } area)
            return (own, others);
        foreach (var element in filter.Children("filterColumn"))
        {
            if (PivotMarkup.Int(element, "colId") is not { } id || id < 0 || id >= area.Columns)
                continue;
            Func<int, bool>? test;
            try
            {
                // The filters that count from the data write what they found into their markup: that of a copy.
                test = FilterColumns.Test(table.Sheet, area, area.Column + id, new XElement(element));
            }
            catch (NotSupportedException)
            {
                // By the icons of a format by condition: what it hid is hidden.
                test = row => !table.Sheet.IsRowHidden(row);
            }
            if (id == index)
                own = (IsValues(element), test);
            else if (test != null)
                others.Add(test);
        }
        return (own, others);
    }

    /// <summary>Whether a column's filter names values, as slicers write it, or asks something else.</summary>
    static bool IsValues(XElement column) => !column.HasElements || column.Descendants().Any(e => e.Name.LocalName == "filters");

    /// <summary>Texts as the lists of filters tell them apart: letters in either case are the same.</summary>
    sealed class Captions(Culture culture) : IEqualityComparer<string>
    {
        public bool Equals(string? a, string? b) => a!.Length == b!.Length && culture.SameStretch(a, b);

        // Texts with other letters than those of ASCII may be the same though they are written in another way.
        public int GetHashCode(string text) => System.Text.Ascii.IsValid(text) ? string.GetHashCode(text, StringComparison.OrdinalIgnoreCase) : text.Length;
    }

    // ---------------------------------------------------------------- the order

    /// <summary>
    /// The places of values in the order of the buttons: numbers and dates together by their value, texts (those of the
    /// program's lists in the lists' order), logical values, errors, and the blank one last (measured: -3, 0, 12.5, a date,
    /// *, Center, west, FALSE, TRUE, #DIV/0!, blank). Descending the blank one of a table's column is still the last, that
    /// of a pivot field the first (measured). Groups are texts, too, whatever they are groups of: 10-12, 1-3, 4-6; Jan, Feb,
    /// Mar by the list of the months.
    /// </summary>
    int[] Order(IReadOnlyList<PivotValue> values)
    {
        var plain = values.Select(v => v.Kind == PivotValueKind.Date ? PivotValue.FromNumber(v.Number) : v).ToList();
        var order = PivotItemOrder.Sorted(plain, Workbook.Culture, SortByLists, SortOrder == SlicerSortOrder.Descending);
        return OfTable ? [.. order.OrderBy(i => values[i].IsMissing)] : order;
    }

    /// <summary>The items in the order of their buttons, those without data last where they are to be.</summary>
    List<SlicerItem> Placed(IEnumerable<SlicerItem> items) => CrossFilter is SlicerCrossFilter.WithDataFirst or SlicerCrossFilter.Hidden ? [.. items.OrderBy(i => !i.HasData)] : [.. items];

    // ---------------------------------------------------------------- pivot tables

    /// <summary>The items the file has of a field of pivot tables, in its order: the shared items of the cache by their places, chosen (s) or not, without data (nd).</summary>
    List<SlicerItem> PivotItems()
    {
        var items = new List<SlicerItem>();
        if (PivotField is not { } field)
            return items;
        var values = field.TableItems;
        var names = Names(field);
        var seen = new HashSet<int>();
        foreach (var element in Data.Child("items").Children("i"))
        {
            if (PivotMarkup.Int(element, "x") is not { } index || (uint)index >= (uint)values.Count || !seen.Add(index))
                continue;
            var caption = names.GetValueOrDefault(index) ?? PivotText.Label(values[index], Workbook, field.NumberFormatId);
            items.Add(new SlicerItem(this, index, caption, values[index], PivotMarkup.Flag(element, "s", false), !PivotMarkup.Flag(element, "nd", false), lost: field.IsLost(index)));
        }
        return items;
    }

    /// <summary>
    /// The names the first of the pivot tables gives the field's items, by their places among the cache's. All others have
    /// their values as names, numbers and dates in the number format of the source's column (measured: that of the field in
    /// the report plays no part).
    /// </summary>
    Dictionary<int, string> Names(PivotCacheField field)
    {
        var names = new Dictionary<int, string>();
        foreach (var item in PivotTables.FirstOrDefault()?.Definition.Fields.ElementAtOrDefault(field.Index)?.Items ?? [])
        {
            if (item is { Type: "data", Caption: { } name })
                names.TryAdd(item.Index, name);
        }
        return names;
    }

    /// <summary>The field of the pivot cache the items are of; null where the cache or the field is gone.</summary>
    internal PivotCacheField? PivotField => PivotCache is { } cache && SourceName is var name ? cache.Fields.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    // ---------------------------------------------------------------- OLAP

    /// <summary>The element of a level of an OLAP hierarchy; null where the file has none.</summary>
    XElement? Level(int level) => Data.Child("levels").Children("level").ElementAtOrDefault(level);

    /// <summary>The captions of the levels of an OLAP hierarchy, the one of all its members first; none for other filters.</summary>
    public IReadOnlyList<string> Levels => IsOlap ? [.. Data.Child("levels").Children("level").Select(l => SlicerMarkup.Text(l, "sourceCaption") ?? "")] : [];

    /// <summary>
    /// The members of a level the file keeps. Chosen is one that the filter names, or an ancestor of it; all of them where
    /// it names the member of all, whose name in the hierarchy has no key: [Region].[Region].[All] beside
    /// [Region].[Region].&amp;[East].
    /// </summary>
    List<SlicerItem> OlapItems(int level)
    {
        var chosen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var all = false;
        foreach (var selection in Data.Child("selections").Children("selection"))
        {
            if (SlicerMarkup.Text(selection, "n") is not { } name)
                continue;
            chosen.Add(name);
            all |= !name.Contains(".&", StringComparison.Ordinal) && !selection.Children("p").Any();
        }
        var items = new List<SlicerItem>();
        foreach (var element in Level(level).Child("ranges").Children("range").SelectMany(r => r.Children("i")))
        {
            if (SlicerMarkup.Text(element, "n") is not { } name)
                continue;
            var caption = SlicerMarkup.Text(element, "c") ?? name;
            var picked = all || chosen.Count == 0 || chosen.Contains(name) || element.Children("p").Any(p => SlicerMarkup.Text(p, "n") is { } parent && chosen.Contains(parent));
            items.Add(new SlicerItem(this, items.Count, caption, PivotValue.FromText(caption), picked, !PivotMarkup.Flag(element, "nd", false), unique: name, level: level));
        }
        return items;
    }

    // ---------------------------------------------------------------- the state

    /// <summary>Whether the filter filters anything: whether an item is not chosen.</summary>
    public bool IsFiltered => Items.Any(i => !i.Chosen);
}
