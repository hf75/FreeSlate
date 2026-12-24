using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>The view a sheet is shown in, in place of itself.</summary>
/// <param name="Id">The view's number in the file; empty for the temporary one.</param>
/// <param name="Markup">What the temporary view filters and sorts, which no file keeps; null for the others.</param>
/// <param name="Hidden">The rows the sheet itself hides under its filters: they are hidden again when the view is left, and in the file.</param>
sealed record EnteredView(string Id, string? Markup, IReadOnlySet<int> Hidden)
{
    readonly IReadOnlyList<IReadOnlyList<int>> sorted = [];

    /// <summary>
    /// The rows of each filter the view sorts, in its order: as the cells were when the view was entered or they were last filtered
    /// or sorted, for a cell that changes moves no row before that.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<int>> Sorted
    {
        get => sorted;
        init => (sorted, Order) = (value, Painting.RowOrder.Of(value));
    }

    /// <summary>Which row shows at which place; null where each shows at its own.</summary>
    public Painting.RowOrder? Order { get; private init; }
}

/// <summary>
/// The part of a sheet with its named views (MS-XLSX 2.1.19 and 2.3.8): each has filters and sorts of its own for the
/// sheet's filter and those of its tables. Excel 16 enters views only of workbooks in the cloud, so what entering one does
/// follows from the specification; how the part is written and what edits do to it is measured (scratch files, and
/// tests/corpus/xlsx/questions/make/32-named-views).
/// </summary>
static class NamedViewPart
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    const string RelationshipType = "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView";
    const string ContentType = "application/vnd.ms-excel.namedsheetviews+xml";

    static readonly XNamespace Views = "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews";
    static readonly XNamespace Cells = Main;

    // ---------------------------------------------------------------- the part

    static Relationship? Part(Worksheet sheet) => sheet.Part == null ? null
        : sheet.Workbook.Package.Relationships(sheet.Part).FirstOrDefault(r => r.Is("namedSheetView") && !r.External && sheet.Workbook.Package.Exists(r.Target));

    /// <summary>The views in the order of their names, as Excel writes them.</summary>
    public static List<XElement> All(Worksheet sheet) =>
        Part(sheet) is { } part ? Sorted(sheet.Workbook, sheet.Workbook.Package.ReadXml(part.Target).Root!.Elements(Views + "namedSheetView").Where(v => IdOf(v).Length > 0)) : [];

    static List<XElement> Sorted(Workbook book, IEnumerable<XElement> views) =>
        [.. views.OrderBy(NameOf, Comparer<string>.Create((a, b) => book.Culture.Compare(a, b) is var order and not 0 ? order : string.CompareOrdinal(a, b)))];

    public static string IdOf(XElement view) => (string?)view.Attribute("id") ?? "";

    public static string NameOf(XElement view) => XString.Decode((string?)view.Attribute("name") ?? "");

    public static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>A view by its number, the temporary one by none; null for one that is gone.</summary>
    public static XElement? Find(Worksheet sheet, string id) =>
        id.Length > 0 ? All(sheet).Find(v => IdOf(v) == id) : sheet.EnteredView is { Markup: { } markup } ? XElement.Parse(markup) : null;

    /// <summary>Changes the views of a sheet, puts them in the order of their names, and takes the part away where none is left.</summary>
    public static void Change(Worksheet sheet, Action<XElement> change)
    {
        var (book, package, part) = (sheet.Workbook, sheet.Workbook.Package, Part(sheet));
        var document = part != null ? package.ReadXml(part.Target)
            : new XDocument(new XElement(Views + "namedSheetViews", new XAttribute(XNamespace.Xmlns + "x", Main), new XAttribute(XNamespace.Xmlns + "mc", Compatibility),
                new XAttribute(XName.Get("Ignorable", Compatibility), "x14"), new XAttribute(XNamespace.Xmlns + "x14", X14)));
        var root = document.Root!;
        change(root);
        var views = root.Elements(Views + "namedSheetView").ToList();
        if (views.Count == 0)
        {
            if (part != null)
                SheetParts.Remove(package, sheet.Part!, part);
        }
        else
        {
            views.ForEach(v => v.Remove());
            root.AddFirst(Sorted(book, views));
            var bytes = PackageParts.Bytes(document);
            if (part != null)
                package.Replace(part.Target, bytes);
            else
                SheetParts.Add(package, sheet.Part!, SheetParts.Free(package, "/xl/namedSheetViews/namedSheetView", ".xml"), bytes, RelationshipType, ContentType);
        }
        book.Touched();
        book.Revision++;
    }

    /// <summary>Changes one view, wherever it is kept.</summary>
    public static void Change(Worksheet sheet, string id, Action<XElement> change)
    {
        if (id.Length == 0)
        {
            var view = Find(sheet, id) ?? throw new InvalidOperationException(NamedSheetViews.Gone);
            change(view);
            sheet.EnteredView = sheet.EnteredView! with { Markup = view.ToString(SaveOptions.DisableFormatting) };
            return;
        }
        Change(sheet, root => change(root.Elements(Views + "namedSheetView").FirstOrDefault(v => IdOf(v) == id) ?? throw new InvalidOperationException(NamedSheetViews.Gone)));
    }

    public static XElement New(string id, string name) => new(Views + "namedSheetView", new XAttribute("name", XString.Encode(name)), new XAttribute("id", id));

    // ---------------------------------------------------------------- the filters of a sheet

    /// <summary>A filter of the sheet: its own, or a table's.</summary>
    /// <param name="Columns">The table's columns by the numbers the file gives them.</param>
    internal sealed record Target(Table? Table, int TableId, RangeRef Range, string? Uid, List<string?> Columns);

    static string? Uid(XElement element) => (string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "uid" && a.Name.NamespaceName.Length > 0);

    static int Number(XElement element, string name) => int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0;

    static RangeRef? RangeOf(XElement element) => RangeRef.TryParse((string?)element.Attribute("ref") ?? "", out var range) ? range : null;

    public static List<Target> Targets(Worksheet sheet)
    {
        var found = new List<Target>();
        if (Filtering.Own(sheet) is { } own && RangeOf(own.Element) is { } range)
            found.Add(new Target(null, 0, range, Uid(own.Element), []));
        foreach (var table in sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null))
        {
            var root = sheet.Workbook.Package.ReadXml(table.Part!).Root!;
            if (root.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter && RangeOf(filter) is { } area)
                found.Add(new Target(table, Number(root, "id"), area, Uid(filter), [.. root.Elements().Where(e => e.Name.LocalName == "tableColumns").Elements().Select(Uid)]));
        }
        return found;
    }

    /// <summary>
    /// The filter of the sheet a filter of a view belongs to (MS-XLSX 2.3.8.2): the one with its number, else the one of the
    /// table with the number it names, else the sheet's own where it names table 0.
    /// </summary>
    static Target? TargetOf(XElement filter, List<Target> targets)
    {
        var id = (string?)filter.Attribute("filterId") ?? "";
        if (targets.Find(t => t.Uid != null && string.Equals(t.Uid, id, StringComparison.OrdinalIgnoreCase)) is { } same)
            return same;
        return int.TryParse((string?)filter.Attribute("tableId"), NumberStyles.None, CultureInfo.InvariantCulture, out var table) ? targets.Find(t => t.TableId == table) : null;
    }

    static IEnumerable<XElement> FiltersOf(XElement view) => view.Elements(Views + "nsvFilter");

    /// <summary>What a view says of a filter of the sheet; null where it says nothing.</summary>
    public static XElement? Of(XElement view, Target target, List<Target> targets) => FiltersOf(view).FirstOrDefault(f => ReferenceEquals(TargetOf(f, targets), target));

    /// <summary>The place in the filter's range of a column a view names: by the number the table's column has, else by the place itself.</summary>
    static int? Place(XElement rule, Target target)
    {
        var at = (string?)rule.Attribute("id") is { } id ? target.Columns.FindIndex(c => string.Equals(c, id, StringComparison.OrdinalIgnoreCase)) : -1;
        if (at < 0 && !int.TryParse((string?)rule.Attribute("colId"), NumberStyles.None, CultureInfo.InvariantCulture, out at))
            return null;
        return at < target.Range.Columns ? at : null;
    }

    static XElement Made(XElement view, Target target)
    {
        var made = new XElement(Views + "nsvFilter", new XAttribute("filterId", target.Uid ?? NewId()), new XAttribute("ref", target.Range.ToMarkup()), new XAttribute("tableId", target.TableId));
        if (FiltersOf(view).LastOrDefault() is { } last)
            last.AddAfterSelf(made);
        else
            view.AddFirst(made);
        return made;
    }

    /// <summary>A view that filters and sorts as the sheet itself does; its number and name are for others to give.</summary>
    public static XElement Own(Worksheet sheet)
    {
        var view = New("", "");
        foreach (var target in Targets(sheet))
        {
            var filter = target.Table == null ? Filtering.Own(sheet)!.Value.Element
                : sheet.Workbook.Package.ReadXml(target.Table.Part!).Root!.Elements().First(e => e.Name.LocalName == "autoFilter");
            Made(view, target).Add(filter.Elements().Where(c => IsColumn(c) && c.HasElements).Select(c => Rule(sheet.Workbook, c, target)));
        }
        return view;
    }

    /// <summary>The places in a filter's range of the columns a view filters.</summary>
    public static IEnumerable<int> Columns(XElement own, Target target) =>
        own.Elements(Views + "columnFilter").Where(r => r.Elements(Views + "filter").Any(f => f.HasElements)).Select(r => Place(r, target)).OfType<int>().Distinct().Order();

    /// <summary>The rows a view shows of a filter's range, in its order. A color it filters by becomes one of the workbook's formats.</summary>
    public static List<int> Rows(Worksheet sheet, XElement? own, Target target)
    {
        var filter = new XElement(XNamespace.Get(sheet.MainNamespace) + "autoFilter", new XAttribute("ref", target.Range.ToMarkup()));
        if (own != null)
            filter.Add(Columns(sheet.Workbook, own, target, filter.Name.Namespace));
        var rows = Filtering.Shown(sheet, target.Range, filter);
        return own != null && Sorts(own, target) is { Count: > 0 } keys ? Sorter.Ordered(sheet, rows, keys, MatchCase(own)) : rows;
    }

    /// <summary>Puts the rows of the view the sheet is shown in into its order, as the cells are now.</summary>
    public static void Arrange(Worksheet sheet)
    {
        if (sheet.EnteredView is not { } entered || Find(sheet, entered.Id) is not { } view)
            return;
        var (targets, sorted) = (Targets(sheet), new List<IReadOnlyList<int>>());
        foreach (var target in targets)
        {
            if (Of(view, target, targets) is { } own && Sorts(own, target).Count > 0)
                sorted.Add(Rows(sheet, own, target));
        }
        Sort(sheet, sorted);
    }

    static void Sort(Worksheet sheet, List<IReadOnlyList<int>> sorted)
    {
        var entered = sheet.EnteredView!;
        if (sorted.Count != entered.Sorted.Count || !sorted.Zip(entered.Sorted).All(p => p.First.SequenceEqual(p.Second)))
            sheet.EnteredView = entered with { Sorted = sorted };
    }

    // ---------------------------------------------------------------- columns

    static bool IsColumn(XElement element) => element.Name.LocalName == "filterColumn";

    /// <summary>Whether a column of a filter has its button left out, which it keeps in every view.</summary>
    static List<XAttribute> Looks(XElement column) => [.. column.Attributes().Where(a => a.Name.LocalName is "hiddenButton" or "showButton")];

    /// <summary>Puts what the view the sheet is shown in filters in place of what a filter of the sheet filters itself.</summary>
    public static void Show(Worksheet sheet, Table? table, XElement filter)
    {
        var targets = Targets(sheet);
        var target = targets.Find(t => t.Table?.Part == table?.Part);
        Put(filter, target != null && Find(sheet, sheet.EnteredView!.Id) is { } view && Of(view, target, targets) is { } own ? Columns(sheet.Workbook, own, target, filter.Name.Namespace) : []);
    }

    /// <summary>Gives a filter other columns, those without a button among them staying without.</summary>
    static void Put(XElement filter, List<XElement> columns)
    {
        foreach (var old in filter.Elements().Where(IsColumn).ToList())
        {
            var looks = Looks(old);
            old.Remove();
            if (looks.Count == 0)
                continue;
            var column = columns.Find(c => Number(c, "colId") == Number(old, "colId"));
            if (column == null)
                columns.Add(column = new XElement(old.Name, new XAttribute("colId", Number(old, "colId"))));
            looks.ForEach(l => column.SetAttributeValue(l.Name, l.Value));
        }
        filter.AddFirst(columns.OrderBy(c => Number(c, "colId")));
    }

    /// <summary>The columns of a view's filter as those of a sheet's: a color, which a view holds itself, is one of the workbook's formats.</summary>
    static List<XElement> Columns(Workbook book, XElement own, Target target, XNamespace main)
    {
        var columns = new List<XElement>();
        foreach (var rule in own.Elements(Views + "columnFilter"))
        {
            if (Place(rule, target) is not { } place || columns.Exists(c => Number(c, "colId") == place) || rule.Elements(Views + "filter").FirstOrDefault(f => f.HasElements) is not { } said)
                continue;
            var column = new XElement(main + "filterColumn", new XAttribute("colId", place), said.Elements().Select(e => Renamed(e, main)));
            if (rule.Element(Views + "dxf") is { } format && column.Element(main + "colorFilter") is { } color)
                color.SetAttributeValue("dxfId", book.Styles.AddDifferentialFormat(string.Concat(format.Elements().Select(Plain))));
            columns.Add(column);
        }
        return columns;
    }

    static XElement Renamed(XElement element, XNamespace main) =>
        new(element.Name.Namespace == Cells ? main + element.Name.LocalName : element.Name, element.Attributes().Where(a => !a.IsNamespaceDeclaration), element.HasElements ? element.Elements().Select(e => Renamed(e, main)) : element.Value.Length > 0 ? element.Value : null);

    /// <summary>The markup of an element without the namespaces of the part it is from.</summary>
    static string Plain(XElement element) => Renamed(element, XNamespace.None).ToString(SaveOptions.DisableFormatting);

    /// <summary>
    /// Keeps what a filter filters now in the view the sheet is shown in, and gives the filter its own columns back, which the
    /// file holds for all others.
    /// </summary>
    public static void Keep(Worksheet sheet, Table? table, XElement filter)
    {
        var columns = filter.Elements().Where(c => IsColumn(c) && c.HasElements).ToList();
        columns.ForEach(c => c.Remove());
        var targets = Targets(sheet);
        // A filter turned on now is none of the sheet's yet.
        var target = targets.Find(t => t.Table?.Part == table?.Part)
            ?? new Target(table, table == null ? 0 : Number(sheet.Workbook.Package.ReadXml(table.Part!).Root!, "id"), RangeOf(filter) ?? default, Uid(filter), []);
        var before = table == null ? Filtering.Own(sheet)?.Element : sheet.Workbook.Package.ReadXml(table.Part!).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter");
        filter.Elements().Where(IsColumn).Remove();
        filter.AddFirst(before?.Elements().Where(IsColumn).Select(c => new XElement(c)));
        Change(sheet, sheet.EnteredView!.Id, view =>
        {
            var own = Of(view, target, targets) ?? Made(view, target);
            own.Elements(Views + "columnFilter").Remove();
            own.AddFirst(columns.Select(c => Rule(sheet.Workbook, c, target)));
        });
    }

    static XElement Rule(Workbook book, XElement column, Target target)
    {
        var place = Number(column, "colId");
        var filter = new XElement(Views + "filter", new XAttribute("colId", place), column.Elements().Select(e => Renamed(e, Cells)));
        var rule = Named("columnFilter", place, target);
        if (filter.Element(Cells + "colorFilter") is { } color)
        {
            rule.Add(Format(ColorFormats.FilterMarkup(book, Number(color, "dxfId"), (string?)color.Attribute("cellColor") is "0" or "false")));
            color.SetAttributeValue("dxfId", null);
        }
        rule.Add(filter);
        return rule;
    }

    static XElement Named(string name, int place, Target target) => new(Views + name, new XAttribute("colId", place),
        target.Columns.ElementAtOrDefault(place) is { } id ? new XAttribute("id", id) : null);

    static XElement Format(string markup) => new(Views + "dxf", XElement.Parse($"<dxf xmlns=\"{Main}\">{markup}</dxf>").Elements());

    // ---------------------------------------------------------------- sorts

    /// <summary>What a view sorts the rows of a filter by.</summary>
    public static List<SortField> Sorts(XElement own, Target target)
    {
        var fields = new List<SortField>();
        foreach (var rule in own.Elements(Views + "sortRules").Elements(Views + "sortRule").Take(Sorter.MostKeys))
        {
            if (Place(rule, target) is not { } place || Condition(rule) is not { } condition)
                continue;
            if (condition.Name.LocalName == "richSortCondition")
            {
                if ((string?)condition.Attribute("richSortKey") is { Length: > 0 } field)
                    fields.Add(new SortField(target.Range.Column + place, SheetSections.Flag(condition, "descending", false)) { Field = XString.Decode(field) });
                continue;
            }
            var on = (string?)condition.Attribute("sortBy") switch { "cellColor" => SortOn.CellColor, "fontColor" => SortOn.FontColor, "icon" => SortOn.Icon, _ => SortOn.Values };
            // An icon of no set there is, as only a damaged file names it, sorts nothing.
            var icon = on == SortOn.Icon ? IconMarkup.Of(condition) : null;
            if (icon is { } known && !(IconSetLook.Sets.Contains(known.Set) && known.Index >= 0 && known.Index < known.Set[0] - '0'))
                continue;
            var color = rule.Element(Views + "dxf")?.Descendants().FirstOrDefault(e => e.Name.LocalName == (on == SortOn.FontColor ? "color" : "fgColor"));
            fields.Add(new SortField(target.Range.Column + place, SheetSections.Flag(condition, "descending", false))
            {
                On = on,
                Color = uint.TryParse((string?)color?.Attribute("rgb"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var argb) ? argb & 0xFFFFFF : null,
                CustomOrder = (string?)condition.Attribute("customList") is { Length: > 0 } list ? list.Split(',') : null,
                IconSet = icon?.Set, Icon = icon is { } shown ? shown.Index + 1 : 0,
            });
        }
        return fields;
    }

    /// <summary>What a rule sorts by: a condition, one of a field of rich values, or one in a choice for programs that know the newer sets of icons.</summary>
    static XElement? Condition(XElement rule) =>
        rule.Elements().SelectMany(e => e.Name.LocalName == "AlternateContent" ? IconMarkup.Chosen(e)?.Elements() ?? [] : [e]).FirstOrDefault(e => e.Name.LocalName is "sortCondition" or "richSortCondition");

    public static bool MatchCase(XElement own) => own.Element(Views + "sortRules") is { } rules && SheetSections.Flag(rules, "caseSensitive", false);

    /// <summary>
    /// Keeps a sort in the view the sheet is shown in, whose cells stay where they are for all others. False for a range that is
    /// none of the sheet's filters: it is sorted itself.
    /// </summary>
    public static bool Sort(Worksheet sheet, Table? table, RangeRef range, IReadOnlyList<SortField> keys, bool matchCase)
    {
        var targets = Targets(sheet);
        var target = table != null ? targets.Find(t => t.Table?.Part == table.Part) : targets.Find(t => t.Range == range || t.Range with { Row = t.Range.Row + 1 } == range);
        if (target == null)
            return false;
        Change(sheet, sheet.EnteredView!.Id, view =>
        {
            var own = Of(view, target, targets) ?? Made(view, target);
            own.Elements(Views + "sortRules").Remove();
            var rules = new XElement(Views + "sortRules", matchCase ? new XAttribute("caseSensitive", "1") : null, keys.Select(key =>
            {
                var rule = Named("sortRule", key.Index - target.Range.Column, target);
                if (key.On is SortOn.CellColor or SortOn.FontColor)
                    rule.Add(Format(key.On == SortOn.CellColor ? ColorFormats.SortFillMarkup(key.Color) : ColorFormats.SortFontMarkup(sheet.Workbook, key.Color)));
                var (line, turned) = (new XAttribute("ref", (target.Range with { Column = key.Index, LastColumn = key.Index }).ToMarkup()), key.Descending ? new XAttribute("descending", "1") : null);
                if (key.Field != null)
                {
                    rule.Add(new XElement(Views + "richSortCondition", turned, line, new XAttribute("richSortKey", XString.Encode(key.Field))));
                    return rule;
                }
                var icon = IconMarkup.Named(key.On == SortOn.Icon ? key.IconSet : null, key.Icon);
                rule.Add(new XElement(Views + "sortCondition", turned,
                    key.On switch { SortOn.CellColor => new XAttribute("sortBy", "cellColor"), SortOn.FontColor => new XAttribute("sortBy", "fontColor"), SortOn.Icon => new XAttribute("sortBy", "icon"), _ => null },
                    line, icon is { } shown ? new object[] { new XAttribute("iconSet", shown.Set), new XAttribute("iconId", shown.Index) } : null,
                    key.CustomOrder != null ? new XAttribute("customList", string.Join(",", key.CustomOrder)) : null));
                return rule;
            }));
            if (own.Elements(Views + "columnFilter").LastOrDefault() is { } last)
                last.AddAfterSelf(rules);
            else
                own.AddFirst(rules);
        });
        return true;
    }

    // ---------------------------------------------------------------- entering and leaving

    /// <summary>Shows the sheet in a view, the temporary one with the markup given: the rows its filters let through.</summary>
    public static void Enter(Worksheet sheet, string id, string? markup)
    {
        var hidden = sheet.EnteredView?.Hidden ?? Targets(sheet).SelectMany(t => Data(sheet, t.Range)).Where(sheet.IsRowHidden).ToHashSet();
        sheet.EnteredView = new EnteredView(id, markup, hidden);
        Filtering.Refresh(sheet);
    }

    /// <summary>Shows the sheet itself again, with the rows hidden it hid when the view was entered.</summary>
    public static void Leave(Worksheet sheet)
    {
        if (sheet.EnteredView is not { } entered)
            return;
        sheet.EnteredView = null;
        foreach (var target in Targets(sheet))
            Filtering.Hide(sheet, target.Range, [.. entered.Hidden]);
        Filtering.Done(sheet);
    }

    static IEnumerable<int> Data(Worksheet sheet, RangeRef area) => Enumerable.Range(area.Row + 1, Math.Max(0, Filtering.Last(sheet, area) - area.Row));

    /// <summary>Which rows the file hides of a sheet shown in a view: those the sheet itself does.</summary>
    public static Func<int, bool, bool>? OwnRows(Worksheet sheet)
    {
        if (sheet.EnteredView is not { } entered)
            return null;
        var areas = Targets(sheet).Select(t => t.Range).ToList();
        return (row, hidden) => areas.Exists(a => row > a.Row && row <= a.LastRow) ? entered.Hidden.Contains(row) : hidden;
    }

    // ---------------------------------------------------------------- edits

    /// <summary>
    /// Has the views follow an edit (measured: ranges and places move with the filter's; a column taken out takes its rules with
    /// it, a filter turned off, a table made a range or cells cleared everything the views said of it).
    /// </summary>
    public static void Rewrite(CellEdit edit)
    {
        var sheet = edit.Sheet;
        if (sheet.EnteredView is { } entered && edit is LineEdit { Rows: true, Whole: true } rows)
        {
            // The rows a view sorts keep their order; a row put in stands at its own place until they are sorted again.
            sheet.EnteredView = entered with
            {
                Hidden = entered.Hidden.Select(r => rows.Line(r)).Where(r => r >= 0).ToHashSet(),
                Sorted = [.. entered.Sorted.Select(o => o.Select(r => rows.Line(r)).Where(r => r >= 0).ToArray())],
            };
        }
        if (Part(sheet) == null && sheet.EnteredView is not { Markup: not null })
            return;
        void Follow(XElement view)
        {
            foreach (var filter in FiltersOf(view).ToList())
            {
                if (RangeOf(filter) is not { } range)
                    continue;
                var (named, area) = (sheet, range);
                if (edit.Map(ref named, ref area, false) == Fate.Lost || !ReferenceEquals(named, sheet))
                {
                    filter.Remove();
                    continue;
                }
                Settle(filter, place =>
                {
                    var (on, row, column) = (sheet, range.Row, range.Column + place);
                    return edit.Place(ref on, ref row, ref column) ? column - area.Column : -1;
                }, area);
            }
        }
        if (Part(sheet) != null)
            Change(sheet, root => root.Elements(Views + "namedSheetView").ToList().ForEach(Follow));
        if (sheet.EnteredView is { Markup: not null })
            Change(sheet, "", Follow);
        Settle(sheet);
    }

    /// <summary>Gives the rules of a view's filter their places in a range it covers now, and takes those away that have none.</summary>
    static void Settle(XElement filter, Func<int, int> place, RangeRef area)
    {
        filter.SetAttributeValue("ref", area.ToMarkup());
        foreach (var rule in filter.Elements(Views + "columnFilter").Concat(filter.Elements(Views + "sortRules").Elements(Views + "sortRule")).ToList())
        {
            var at = place(Number(rule, "colId"));
            if (at < 0 || at >= area.Columns)
            {
                rule.Remove();
                continue;
            }
            rule.SetAttributeValue("colId", at);
            foreach (var said in rule.Elements(Views + "filter"))
                said.SetAttributeValue("colId", at);
            foreach (var condition in rule.Descendants().Where(e => e.Name.LocalName is "sortCondition" or "richSortCondition"))
                condition.SetAttributeValue("ref", (area with { Column = area.Column + at, LastColumn = area.Column + at }).ToMarkup());
        }
        filter.Elements(Views + "sortRules").Where(r => !r.Elements(Views + "sortRule").Any()).Remove();
    }

    /// <summary>Has what the views say of the sheet's filters name them as they are: those that are gone leave the views.</summary>
    public static void Settle(Worksheet sheet)
    {
        if (Part(sheet) == null && sheet.EnteredView is not { Markup: not null })
            return;
        var targets = Targets(sheet);
        bool Settled(XElement view) => FiltersOf(view).All(f => TargetOf(f, targets) is { } target && RangeOf(f) == target.Range && Number(f, "tableId") == target.TableId);
        void Follow(XElement view)
        {
            foreach (var filter in FiltersOf(view).ToList())
            {
                if (TargetOf(filter, targets) is not { } target)
                {
                    filter.Remove();
                    continue;
                }
                filter.SetAttributeValue("tableId", target.TableId);
                var before = RangeOf(filter) ?? target.Range;
                if (before != target.Range)
                    Settle(filter, place => before.Column + place - target.Range.Column, target.Range);
            }
        }
        if (!All(sheet).TrueForAll(Settled))
            Change(sheet, root => root.Elements(Views + "namedSheetView").ToList().ForEach(Follow));
        if (sheet.EnteredView is { Markup: not null } && !Settled(Find(sheet, "")!))
            Change(sheet, "", Follow);
        // Rows are sorted by a filter there is.
        if (sheet.EnteredView is { Sorted.Count: > 0 } entered)
            Sort(sheet, [.. entered.Sorted.Where(o => targets.Exists(t => o.All(r => r > t.Range.Row && r <= t.Range.LastRow)))]);
    }

    /// <summary>Gives the views on a copy of a sheet numbers of their own and the numbers of the copied tables (measured).</summary>
    public static void Copied(Workbook book, string copy, Dictionary<string, string> copies)
    {
        var package = book.Package;
        var part = package.Relationships(copy).FirstOrDefault(r => r.Is("namedSheetView") && !r.External && package.Exists(r.Target))?.Target;
        if (part == null)
            return;
        var tables = new Dictionary<int, int>();
        foreach (var (from, to) in copies.Where(c => package.Exists(c.Key) && package.Exists(c.Value) && c.Key.Contains("/tables/", StringComparison.OrdinalIgnoreCase)))
            tables[Number(package.ReadXml(from).Root!, "id")] = Number(package.ReadXml(to).Root!, "id");
        var document = package.ReadXml(part);
        foreach (var view in document.Root!.Elements(Views + "namedSheetView"))
        {
            view.SetAttributeValue("id", NewId());
            foreach (var filter in FiltersOf(view))
            {
                if (tables.TryGetValue(Number(filter, "tableId"), out var id))
                    filter.SetAttributeValue("tableId", id);
            }
        }
        package.Replace(part, PackageParts.Bytes(document));
    }
}
