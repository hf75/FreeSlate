using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Ods;

// The pivot tables of a spreadsheet (table:data-pilot-tables). Excel makes live pivot tables of them whose cells stay as
// the file has them (measured with 38 files of LibreOffice and of its own): their place is the one the file names without
// the filter button and the filters above it; the fields come with their items, their order, form and subtotals; the data
// fields get the names Excel gives them. Where Excel takes less than the file says (which items a period has, what
// LibreOffice adds to the format) the file counts. What lies in a database or comes from a service stays as cells.
sealed partial class OdsReader
{
    /// <summary>The most values pivot tables may take from their sources in all, and the most work with them: a hostile file has a thousand tables summarize whole sheets.</summary>
    const long MaxPivotValues = 20_000_000, MaxPivotWork = 400_000_000;

    /// <summary>The most fields a table may show, and the most tables: each new one looks at all there are.</summary>
    const int MaxPivotFields = 512, MaxPivots = 500;

    static readonly XName Pilot = OdsNs.XTable + "data-pilot-table", PilotField = OdsNs.XTable + "data-pilot-field", PilotGroups = OdsNs.XTable + "data-pilot-groups";

    readonly List<XElement> pivots = [];
    long pivotValues = MaxPivotValues, pivotWork = MaxPivotWork;

    static string? Told(XElement element, string name) => (string?)element.Attribute(OdsNs.XTable + name);

    void Pivots(Workbook book)
    {
        var caches = new Dictionary<string, PivotCache>(StringComparer.Ordinal);
        foreach (var pivot in pivots.Take(MaxPivots))
            Try(() => Pivot(book, pivot, caches));
        // A cache no table came to use.
        foreach (var cache in caches.Values.Where(c => c.PivotTables.Count == 0))
            PivotMaker.Take(cache);
    }

    /// <summary>The sheet a name of the file stands for; null for none.</summary>
    Worksheet? Home(Workbook book, string source) => sheets.FindIndex(s => s.Source == source) is >= 0 and var at && at < book.Sheets.Count ? book.Sheets[at] : null;

    void Pivot(Workbook book, XElement from, Dictionary<string, PivotCache> caches)
    {
        var fields = from.Elements(PilotField).ToList();
        var shown = fields.Count(f => Told(f, "orientation") is "row" or "column" or "page" or "data");
        if (shown is 0 or > MaxPivotFields || OdsReferences.Address(Told(from, "target-range-address")) is not var (named, area) || Home(book, named) is not { HasCells: true } sheet
            || from.Element(OdsNs.XTable + "source-cell-range") is not { } origin || Source(book, origin) is not var (source, values, records, headers))
            return;
        var grouped = fields.Where(f => f.Element(PilotGroups) != null).ToList();
        var key = string.Join('\n', grouped.Select(g => Told(g, "source-field-name") + g.Element(PilotGroups)).Prepend(source.ToString()));
        if (!caches.TryGetValue(key, out var cache))
        {
            if (pivotValues < values)
                return;
            pivotValues -= values;
            var main = source.Name.Namespace;
            // LibreOffice calls a column without a header by its letters, in the words of its own language ("Column C", "Spalte C"; measured).
            string Unnamed(int column)
            {
                var letters = " " + CellRef.ColumnName(column);
                return fields.Select(f => Told(f, "source-field-name")).FirstOrDefault(n => n?.EndsWith(letters, StringComparison.Ordinal) == true && !headers.Contains(n)) ?? "Column" + letters;
            }
            cache = PivotMaker.AddCache(book, main, new XElement(main + "cacheSource", new XAttribute("type", "worksheet"), source), Unnamed);
            caches.Add(key, cache);
            // Values that cannot be grouped as the file says (a text among days) stand for themselves; without the field that is made of the groups there is no table.
            if (!Group(cache, grouped) && grouped.Exists(g => Grouped(g) != (Told(g, "source-field-name") ?? "")))
                return;
        }
        var work = (long)shown * shown * records;
        if (pivotWork < work)
            return;
        pivotWork -= work;

        var range = RangeRef.Parse(area.Replace("$", "", StringComparison.Ordinal));
        var above = fields.Count(f => Told(f, "orientation") == "page") + (Told(from, "show-filter-button") != "false" ? 1 : 0);
        var place = range with { Row = Math.Min(above > 0 ? range.Row + above + 1 : range.Row, range.LastRow) };
        PivotMaker.Put(sheet, cache, place, Told(from, "name") ?? "", table => Fill(table, from, fields, ByExcel, opens: ByExcel || Ours));
    }

    /// <summary>What a table summarizes, how many values that are and how many records, and the texts of its first row; null where it is nowhere in the workbook.</summary>
    (XElement Source, long Values, long Records, HashSet<string> Headers)? Source(Workbook book, XElement from)
    {
        var main = XNamespace.Get(book.Sheets[0].MainNamespace);
        XElement source;
        Worksheet sheet;
        RangeRef range;
        if (Told(from, "name") is { Length: > 0 } name && PivotSource.Named(book, name, null) is var (its, all))
        {
            source = new XElement(main + "worksheetSource", new XAttribute("name", name));
            (sheet, range) = (its, all);
        }
        else if (OdsReferences.Address(Told(from, "cell-range-address")) is var (named, area) && Home(book, named) is { HasCells: true } home)
        {
            (sheet, range) = (home, RangeRef.Parse(area.Replace("$", "", StringComparison.Ordinal)));
            source = new XElement(main + "worksheetSource", new XAttribute("ref", range.ToMarkup()), new XAttribute("sheet", sheet.Name));
        }
        else
            return null;
        var records = Math.Max(1L, Math.Min(range.LastRow, sheet.UsedRange?.LastRow ?? 0) - range.Row + 1);
        return (source, records * range.Columns, records, Enumerable.Range(range.Column, range.Columns).Select(c => sheet.Called(range.Row, c)).ToHashSet(StringComparer.Ordinal));
    }

    // ----------------------------------------------------------------------------------------------------------
    // Groups

    static int Index(PivotCache cache, string name) => cache.Fields.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase))?.Index ?? -1;

    /// <summary>The name of the field whose values a field groups: its own where the file names no other one.</summary>
    static string Grouped(XElement field) => Told(field.Element(PilotGroups)!, "source-field-name") is { Length: > 0 } other ? other : Told(field, "source-field-name") ?? "";

    /// <summary>Gives a cache the groups of a table's fields: periods from the shortest to the longest, as Excel has them, groups of groups after those. False where that cannot be done.</summary>
    static bool Group(PivotCache cache, List<XElement> fields)
    {
        string[] periods = ["seconds", "minutes", "hours", "days", "months", "quarters", "years"];
        var left = fields.OrderBy(f => Array.IndexOf(periods, Told(f.Element(PilotGroups)!, "grouped-by"))).ToList();
        while (left.Count > 0)
        {
            var at = left.FindIndex(f => Index(cache, Grouped(f)) >= 0);
            if (at < 0 || !Group(cache, left[at]))
                return false;
            left.RemoveAt(at);
        }
        return true;
    }

    static bool Group(PivotCache cache, XElement field)
    {
        var groups = field.Element(PilotGroups)!;
        var (name, of) = (Told(field, "source-field-name") ?? "", Grouped(field));
        var (own, index) = (name == of, Index(cache, of));
        // A field that is on an axis and summarized too stands in the file twice.
        if (!own && Index(cache, name) >= 0)
            return true;
        var named = groups.Elements(OdsNs.XTable + "data-pilot-group").ToList();
        if (named.Count > 0)
        {
            if (own)
                return false;
            cache.Share(index);
            var places = Names(cache.Fields[index].TableItems.Select((v, i) => (v, i)), cache.Workbook, cache.Fields[index].NumberFormatId);
            // LibreOffice calls the members of a group as it calls those of a field.
            return cache.GroupItems(index, name, [.. named.Select(g => (Told(g, "name") ?? "", (IReadOnlyCollection<int>)[.. g.Elements()
                .Where(m => m.Name.LocalName is "data-pilot-group-member" or "data-pilot-member").Select(m => places.GetValueOrDefault(Told(m, "name") ?? "", -1)).Where(p => p >= 0)]))]);
        }
        var by = Told(groups, "grouped-by") ?? (Told(groups, "date-start") ?? Told(groups, "date-end")) switch { null => null, _ => "days" };
        var step = Amount(Told(groups, "step")) ?? 0;
        var range = new XElement(cache.Main + "rangePr");
        Bound("start", "autoStart", by != null ? "startDate" : "startNum");
        Bound("end", "autoEnd", by != null ? "endDate" : "endNum");
        if (by != null)
            range.SetAttributeValue("groupBy", by);
        if (by == "days" ? step > 1 : by == null)
            range.SetAttributeValue("groupInterval", PivotMarkup.Text(step > 0 ? step : 1));
        return cache.GroupRanges(index, range, own ? null : name);

        void Bound(string bound, string automatic, string written)
        {
            var date1904 = cache.Workbook.Date1904;
            var text = Told(groups, "date-" + bound) ?? Told(groups, bound);
            var number = Amount(text) ?? (by != null && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var day) ? DateSerial.FromDateTime(day, date1904) : null);
            if (number is not { } value)
                return;
            range.SetAttributeValue(automatic, "0");
            range.SetAttributeValue(written, by != null ? PivotValue.DateText(value, date1904) : PivotMarkup.Text(value));
        }
    }

    static double? Amount(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number : null;

    /// <summary>
    /// The items by what a file may call them: as a pivot table shows them, as their numbers, in the format of their
    /// column, a date as the standard writes one, a blank one by no name at all.
    /// </summary>
    static Dictionary<string, int> Names(IEnumerable<(PivotValue Value, int Place)> items, Workbook book, int format)
    {
        var all = items.ToList();
        var names = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var (value, place) in all)
            names.TryAdd(value.Kind == PivotValueKind.Missing ? "" : PivotText.Label(value, book), place);
        foreach (var (value, place) in all)
        {
            if (value.Kind is not (PivotValueKind.Number or PivotValueKind.Date))
                continue;
            names.TryAdd(value.Number.ToString("R", CultureInfo.InvariantCulture), place);
            if (format != 0)
                names.TryAdd(PivotText.Label(value, book, format), place);
            if (value.Kind == PivotValueKind.Date)
                names.TryAdd(PivotValue.DateText(value.Number, book.Date1904).Replace("T00:00:00", "", StringComparison.Ordinal), place);
        }
        return names;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Fields

    /// <param name="opens">Whether the program that wrote the file shows the signs that open and close items without saying so.</param>
    static void Fill(PivotTable table, XElement from, List<XElement> fields, bool byExcel, bool opens)
    {
        if (Told(from, "drill-down-on-double-click") == "false")
            table.AllowDetails = false;
        // LibreOffice shows the signs that open and close items only where a file asks for them, Excel always.
        if ((string?)from.Attribute(OdsNs.XLoext + "show-drill-down-buttons") is var signs && (signs == "false" || signs == null && !opens))
            table.ShowButtons = false;
        // The one of the two that is there: a row of totals below the table, or a column of them beside it (as Excel writes it; reading it takes them the other way about).
        var totals = Told(from, "grand-total") ?? "both";
        (table.RowGrandTotals, table.ColumnGrandTotals) = (totals is not ("none" or "row"), totals is not ("none" or "column"));
        foreach (var total in from.Elements(OdsNs.XTableOoo + "data-pilot-grand-total"))
        {
            var (there, which) = (Told(total, "display") != "false", Told(total, "orientation"));
            if (which is "column" or "both")
                table.RowGrandTotals = there;
            if (which is "row" or "both")
                table.ColumnGrandTotals = there;
            if ((string?)total.Attribute(OdsNs.XTableOoo + "display-name") is { Length: > 0 } called)
                Try(() => table.GrandTotalCaption = called);
        }

        (PivotAxis Axis, int Position)? values = null;
        var data = new List<(XElement Field, PivotDataField Made)>();
        var placed = new List<(XElement Field, PivotField Made)>();
        foreach (var field in fields)
        {
            var orientation = Told(field, "orientation");
            var axis = orientation switch { "row" => PivotAxis.Row, "column" => PivotAxis.Column, "page" => PivotAxis.Page, _ => PivotAxis.None };
            if (Told(field, "is-data-layout-field") == "true")
            {
                if (axis is PivotAxis.Row or PivotAxis.Column)
                    values = (axis, placed.Count(p => p.Made.Orientation == axis) + 1);
                continue;
            }
            if (axis == PivotAxis.None && orientation != "data")
                continue;
            var name = Told(field, "source-field-name") ?? "";
            var own = table.Fields.FirstOrDefault(f => string.Equals(f.SourceName, name, StringComparison.OrdinalIgnoreCase)) ?? throw new InvalidOperationException($"The pivot table's source has no field {name}.");
            var called = (string?)field.Attribute(OdsNs.XTableOoo + "display-name");
            if (axis == PivotAxis.None)
            {
                var made = table.AddDataField(own.SourceName, Function(Told(field, "function"), field));
                if (called is { Length: > 0 })
                    Try(() => made.Caption = called);
                data.Add((field, made));
                continue;
            }
            own.Orientation = axis;
            if (called is { Length: > 0 })
                Try(() => own.Caption = called);
            placed.Add((field, own));
        }
        if (values is var (side, position))
            table.Place(-2, side, position);
        foreach (var (field, own) in placed)
            Level(table, own, field, data);
        foreach (var (field, made) in data)
            Relative(table, made, field.Element(OdsNs.XTable + "data-pilot-field-reference"));
        Fit(table, byExcel);
    }

    /// <summary>The function a field is summarized by; null for the one Excel chooses. The median, which it does not have, is its sum (measured).</summary>
    static PivotFunction? Function(string? name, XElement field) => name switch
    {
        "sum" or "median" => PivotFunction.Sum,
        "count" => PivotFunction.Count,
        "average" => PivotFunction.Average,
        "max" => PivotFunction.Max,
        "min" => PivotFunction.Min,
        "product" => PivotFunction.Product,
        "countnums" => PivotFunction.CountNumbers,
        "stdev" => PivotFunction.StdDev,
        "stdevp" => PivotFunction.StdDevP,
        "var" => PivotFunction.Var,
        "varp" => PivotFunction.VarP,
        "auto" when field.Descendants(OdsNs.XTable + "data-pilot-subtotal").Select(s => Told(s, "function")).FirstOrDefault(f => f != "auto") is { } other => Function(other, field),
        _ => null,
    };

    /// <summary>How a field on an axis shows its items: its form, its subtotals, the items' order, which are hidden or closed.</summary>
    static void Level(PivotTable table, PivotField own, XElement field, List<(XElement Field, PivotDataField Made)> data)
    {
        var level = field.Element(OdsNs.XTable + "data-pilot-level") ?? new XElement(OdsNs.XTable + "data-pilot-level");
        var layout = level.Element(OdsNs.XTable + "data-pilot-layout-info");
        // LibreOffice has a word of its own for the compact form.
        var mode = (string?)layout?.Attribute(OdsNs.XLoext + "layout-mode") ?? (layout == null ? null : Told(layout, "layout-mode"));
        if (mode is "outline-subtotals-top" or "outline-subtotals-bottom" or "compact-layout")
        {
            own.Form = mode == "compact-layout" ? PivotForm.Compact : PivotForm.Outline;
        }
        own.SubtotalsAtTop = mode is "outline-subtotals-top" or "compact-layout";
        own.BlankLines = layout != null && Told(layout, "add-empty-lines") == "true";
        own.ShowAllItems = Told(level, "show-empty") == "true";
        own.RepeatLabels = (string?)level.Attribute(OdsNs.XCalcext + "repeat-item-labels") == "true";
        var subtotals = level.Descendants(OdsNs.XTable + "data-pilot-subtotal").Select(s => Told(s, "function")).ToList();
        own.AutomaticSubtotal = subtotals.Contains("auto");
        if (subtotals.Select(s => s == "auto" ? null : Function(s, level)).OfType<PivotFunction>().Distinct().ToList() is { Count: > 0 } functions)
            own.Subtotals = functions;

        var sort = level.Element(OdsNs.XTable + "data-pilot-sort-info");
        var mode2 = sort == null ? null : Told(sort, "sort-mode");
        var order = sort != null && Told(sort, "order") == "descending" ? PivotSortOrder.Descending : PivotSortOrder.Ascending;
        if (mode2 == "name")
            own.Sort(order);
        else if (mode2 == "data" && Summary(data, Told(sort!, "data-field")) is { } by)
            own.Sort(order, by);
        Members(table, own, field, level.Element(OdsNs.XTable + "data-pilot-members"), byHand: mode2 is null or "manual" or "none");
        if (level.Element(OdsNs.XTable + "data-pilot-display-info") is { } display && Told(display, "enabled") == "true" && own.Orientation != PivotAxis.Page
            && Summary(data, Told(display, "data-field")) is { } most && Amount(Told(display, "member-count")) is >= 1 and var count)
            own.FilterTop(most, Math.Floor(count), bottom: Told(display, "display-member-mode") == "from-bottom");
    }

    /// <summary>The data field a name stands for: that of the field it summarizes, or its own.</summary>
    static PivotDataField? Summary(List<(XElement Field, PivotDataField Made)> data, string? name) =>
        data.Find(d => string.Equals(Told(d.Field, "source-field-name"), name, StringComparison.OrdinalIgnoreCase)).Made
            ?? data.Find(d => string.Equals((string?)d.Field.Attribute(OdsNs.XTableOoo + "display-name") ?? d.Made.Caption, name, StringComparison.OrdinalIgnoreCase)).Made;

    static void Members(PivotTable table, PivotField own, XElement field, XElement? members, bool byHand)
    {
        var items = own.Definition!.Items;
        var listed = members?.Elements(OdsNs.XTable + "data-pilot-member").ToList() ?? [];
        var page = own.Orientation == PivotAxis.Page && (string?)field.Attribute(OdsNs.XLoext + "ignore-selected-page") != "true" ? Told(field, "selected-page") : null;
        if (listed.Count == 0 && page == null)
            return;
        var values = own.CacheField!.TableItems;
        var places = Names(items.Select((i, p) => (i, p)).Where(x => x.i.Type == "data" && (uint)x.i.Index < (uint)values.Count).Select(x => (values[x.i.Index], x.p)), table.Workbook, own.CacheField!.NumberFormatId);
        var chosen = page != null && places.TryGetValue(page, out var at) ? at : -1;
        var known = new List<int>();
        var seen = new HashSet<int>();
        foreach (var member in listed)
        {
            if (!places.TryGetValue(Told(member, "name") ?? "", out var place) || !seen.Add(place))
                continue;
            known.Add(place);
            var element = items[place].Element!;
            if (Told(member, "display") == "false" && chosen < 0)
                element.SetAttributeValue("h", "1");
            if (Told(member, "show-details") == "false")
                element.SetAttributeValue("sd", "0");
            if ((string?)member.Attribute(OdsNs.XTableOoo + "display-name") is { Length: > 0 } called)
                element.SetAttributeValue("n", PivotMarkup.Encode(called));
        }
        if (known.Count > 0 && known.TrueForAll(p => items[p].Element!.Attribute("h") != null) && known.Count == places.Values.Distinct().Count())
            throw new InvalidOperationException("A pivot field shows at least one of its items.");
        if (chosen >= 0)
            table.PageElement(own.Index)!.SetAttributeValue("item", PivotMarkup.Text(chosen));
        else if (own.Orientation == PivotAxis.Page && items.Any(i => i.Element!.Attribute("h") != null))
            own.Definition!.Element!.SetAttributeValue("multipleItemSelectionAllowed", "1");
        // Sorted by hand the items stand as they are listed; where only some are, for what is said of them, all keep their order.
        if (byHand && chosen < 0 && known.Count == items.Count(i => i.Type == "data") && !known.SequenceEqual(known.Order()))
        {
            var others = items.Where(i => i.Type != "data").Select(i => i.Element!).ToList();
            own.Definition!.Element!.Element(table.Main + "items")!.ReplaceNodes(known.Select(p => items[p].Element!).ToList().Concat(others));
        }
        table.Changed();
    }

    /// <summary>What a data field's values are shown relative to.</summary>
    static void Relative(PivotTable table, PivotDataField data, XElement? to)
    {
        if (to == null)
            return;
        var kind = Told(to, "type") switch
        {
            "member-difference" => PivotShowAs.Difference,
            "member-percentage" => PivotShowAs.Percent,
            "member-percentage-difference" => PivotShowAs.PercentDifference,
            "running-total" => PivotShowAs.RunningTotal,
            "row-percentage" => PivotShowAs.PercentOfRow,
            "column-percentage" => PivotShowAs.PercentOfColumn,
            "total-percentage" => PivotShowAs.PercentOfTotal,
            "index" => PivotShowAs.Index,
            _ => PivotShowAs.Normal,
        };
        if (kind == PivotShowAs.Normal)
            return;
        var name = Told(to, "field-name");
        var field = table.Fields.FirstOrDefault(f => string.Equals(f.SourceName, name, StringComparison.OrdinalIgnoreCase));
        Try(() =>
        {
            if (kind is not (PivotShowAs.Difference or PivotShowAs.Percent or PivotShowAs.PercentDifference))
                data.Show(kind, field);
            else if (field != null && Told(to, "member-type") == "previous")
                data.ShowToPrevious(kind, field);
            else if (field != null && Told(to, "member-type") == "next")
                data.ShowToNext(kind, field);
            else if (field != null)
            {
                table.ListItems(field.Index);
                var values = field.CacheField!.TableItems;
                var places = Names(field.Definition!.Items.Select((i, p) => (i, p)).Where(x => x.i.Type == "data" && (uint)x.i.Index < (uint)values.Count).Select(x => (values[x.i.Index], x.p)), table.Workbook, field.CacheField.NumberFormatId);
                if (places.TryGetValue(Told(to, "member-name") ?? "", out var place))
                    data.Show(kind, field, new PivotItem(field, place));
            }
        });
    }

    /// <summary>
    /// Excel writes the compact form as the outlined one and a table without the row that holds the name of its values as
    /// any other, and programs do not agree which of the totals "row" and "column" are: the cells the table has tell.
    /// Where nothing fits them, since the source has changed after the table was laid out, the file's words stay.
    /// </summary>
    static void Fit(PivotTable table, bool byExcel)
    {
        PivotLayout.Fits(table);
        var row = table.Definition.ColumnFields is [-2];
        var (sheet, place) = (table.Sheet, table.Location);
        // The names of the row fields stand in the last row above the labels, the first where none holds the name of the values.
        var onRows = sheet.Text(place.Row, place.Column) is { Length: > 0 } first && row ? first : sheet.Text(place.Row + Math.Max(table.FirstDataRow, 1) - 1, place.Column);
        var onColumns = sheet.Text(place.Row, place.Column + table.FirstDataColumn);
        var (rows, columns) = (Outlined(table.RowFields), Outlined(table.ColumnFields));
        var loose = byExcel ? rows.Concat(columns).ToList() : [];
        // In compact form the fields share a caption that is none of theirs.
        var shared = Shared(onRows, rows) || Shared(onColumns, columns);

        var form = loose.Count > 0 && table.RowFields.Count > 1;
        var (across, down) = (table.RowGrandTotals, table.ColumnGrandTotals);
        var one = across != down;
        for (var way = 0; way < 8; way++)
        {
            if ((way & 1) != 0 && !form || (way & 2) != 0 && !row || (way & 4) != 0 && !one)
                continue;
            Set(way);
            if (PivotLayout.Fits(table))
            {
                Formats(table);
                return;
            }
        }
        Set(0);
        PivotLayout.Fits(table);

        static List<PivotField> Outlined(IReadOnlyList<PivotField> fields) => [.. fields.Where(f => f.Definition is { Outline: true })];

        static bool Shared(string text, List<PivotField> fields) => text.Length > 0 && fields.Count > 0 && !fields.Exists(f => f.Caption == text || f.SourceName == text);

        void Set(int way)
        {
            var own = shared != ((way & 1) != 0) ? PivotForm.Compact : PivotForm.Outline;
            loose.ForEach(f => f.Form = own);
            var compact = rows.Concat(columns).Any(f => f.Form == PivotForm.Compact);
            table.ValuesForm = compact ? PivotForm.Compact : rows.Count + columns.Count > 0 ? PivotForm.Outline : PivotForm.Tabular;
            table.RowHeaderCaption = compact && Shared(onRows, rows) && !PivotWords.Known.Any(w => w.RowLabels == onRows) ? onRows : null;
            table.ColumnHeaderCaption = compact && Shared(onColumns, columns) && !PivotWords.Known.Any(w => w.ColumnLabels == onColumns) ? onColumns : null;
            if (row)
                table.ShowValuesRow = (way & 2) == 0;
            if (one)
                (table.RowGrandTotals, table.ColumnGrandTotals) = (way & 4) != 0 ? (down, across) : (across, down);
        }
    }

    /// <summary>Gives each data field the number format of its cells: the file has no word for it.</summary>
    static void Formats(PivotTable table)
    {
        var (frame, data) = (new PivotFrame(table), table.DataFields);
        var onRows = table.Definition.RowFields.Contains(-2);
        for (var i = 0; i < data.Count; i++)
        {
            for (var at = 0; at < Math.Min(frame.Data.Count, 1000); at++)
            {
                var (row, column) = (at / frame.Data.Columns, at % frame.Data.Columns);
                var (lines, line) = onRows ? (frame.Rows, row) : (frame.Columns, column);
                if (data.Count > 1 && (line >= lines.Length || lines[line].Data != i) || !table.Sheet[frame.Data.Row + row, frame.Data.Column + column].IsNumber)
                    continue;
                if (table.Sheet.Style(frame.Data.Row + row, frame.Data.Column + column).NumberFormatId is not 0 and var format)
                    data[i].Definition.Element!.SetAttributeValue("numFmtId", PivotMarkup.Text(format));
                break;
            }
        }
        table.Changed();
    }
}
