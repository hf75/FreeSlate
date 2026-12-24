using System.Xml.Linq;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Mdx;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>What a pivot table on the data model shows, told by the names of the model instead of places among the fields of its cache: read from its definition.</summary>
sealed class ModelView
{
    internal static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    /// <summary>A hierarchy on the rows, the columns or the filters.</summary>
    public sealed class Part
    {
        /// <summary>The hierarchy; null for the values, which stand among the others.</summary>
        public ModelEntry? Entry;

        /// <summary>For each of its levels the field of the table.</summary>
        public int[] Fields = [];

        public FieldDefinition[] Levels = [];

        /// <summary>For each level the members opened one by one, and those closed, of a column.</summary>
        public List<string>[] Open = [], Closed = [];

        /// <summary>The members chosen by hand, whether they are those left out, and whether several may be chosen where the hierarchy is a filter above the table.</summary>
        public List<string> Chosen = [];
        public bool Except, Several;

        /// <summary>The member a filter above the table shows, and its caption.</summary>
        public string Page = "", PageCaption = "";

        /// <summary>The only member chosen where several may be: the filter above the table shows it by its name (measured: "a slicer of a filter above the table").</summary>
        public string? Alone => Several && !Except && Chosen.Count == 1 ? Chosen[0] : null;

        /// <summary>What the filter above the table says is chosen; null where that are several members, "" for the blank one.</summary>
        public string? Shown(Workbook book) => Alone is { } one ? PivotTable.Members(book, Entry!, ModelRenewal.LevelOf(Entry!, one)).Find(m => m.UniqueName == one)?.Caption ?? ""
            : Several && Chosen.Count > 0 ? null : PageCaption;

        /// <summary>Whether no item of a column shows anything of the fields inside it (measured: "items closed altogether").</summary>
        public bool AllClosed => ClosedAtFirst && Open[0].Count == 0;

        /// <summary>Whether the items of a column are closed but for those opened one by one, those that will come, too (measured: make 56, "a year of those by themselves opened").</summary>
        public bool ClosedAtFirst => Entry is { IsMade: false } && Levels.Length > 0 && Levels[0].Element!.Attribute("dataSourceSort") != null && !PivotMarkup.Flag(Levels[0].Element!, "defaultAttributeDrillState", false);

        /// <summary>Whether all members of a level (from 1) show what is below them.</summary>
        public bool Opened(int level) => level < Levels.Length && PivotMarkup.Flag(Levels[level].Element!, "allDrilled", false);
    }

    /// <summary>A filter of labels, dates or values.</summary>
    /// <param name="Level">The level of the hierarchy it filters.</param>
    /// <param name="Measure">The measure it asks; null for labels and dates.</param>
    public sealed record Filter(ModelEntry Entry, int Level, ModelEntry? Measure, FilterDefinition Definition);

    public List<Part> Rows = [], Columns = [], Pages = [];
    public List<ModelEntry> Data = [];
    public List<Filter> Filters = [];

    /// <summary>The hierarchies slicers choose members of that the table does not show.</summary>
    public List<Part> Sliced = [];

    /// <summary>The names of the hierarchies slicers filter the table by, and those of timelines.</summary>
    public List<string> OfSlicers = [], OfTimelines = [];

    public bool IsTimed(ModelEntry entry) => OfTimelines.Contains(entry.Unique, StringComparer.OrdinalIgnoreCase);

    /// <summary>What the definition says of the hierarchies beside their fields (pivotHierarchy), by their names.</summary>
    public Dictionary<string, XElement> Hierarchies = new(StringComparer.OrdinalIgnoreCase);

    public required PivotDefinition Definition;

    /// <summary>The workbook, whose clock tells the periods that move with the day.</summary>
    public required Workbook Book;

    /// <summary>Whether the table shows nothing yet.</summary>
    public bool IsEmpty => Rows.Count + Columns.Count + Pages.Count + Data.Count == 0;

    /// <summary>Whether the data fields are told apart on the rows, or on the columns; neither with a single one.</summary>
    public bool ValuesOnRows => Rows.Exists(p => p.Entry == null);
    public bool ValuesOnColumns => Columns.Exists(p => p.Entry == null);

    /// <summary>The unique names of the members a field of a cache holds as its items; "" for one that has none. Not to be changed.</summary>
    public static string[] Names(PivotCacheField field) => field.Members ??= Read(field);

    /// <summary>
    /// The names a file lists (cachedUniqueNames), or those that follow from the values. Excel lists them for a field only where they do not follow
    /// (measured in one workbook: columns of texts, logical values and decimal numbers have no list, days have none either; one of whole numbers has,
    /// whose 5 is &amp;[5] while a decimal 5 is &amp;[5.], and so have days with a time and the levels of a hierarchy).
    /// </summary>
    static string[] Read(PivotCacheField field)
    {
        var names = new string[field.Items.Count];
        Array.Fill(names, "");
        var listed = false;
        foreach (var name in field.Element.Descendants(X15 + "cachedUniqueName"))
        {
            listed = true;
            if (PivotMarkup.Int(name, "index") is { } index && (uint)index < (uint)names.Length)
                names[index] = PivotMarkup.Decode((string?)name.Attribute("name")) ?? "";
        }
        if (listed || ModelFields.OwnHierarchy(field.Name) is not { } hierarchy)
            return names;
        for (var i = 0; i < names.Length; i++)
        {
            var value = field.Items[i];
            // The items of a server are the names themselves, with captions beside them.
            if (field.ItemCaption(i) != null)
                names[i] = value.Kind == PivotValueKind.Text ? value.Text : "";
            else if (value.Kind != PivotValueKind.Error)
            {
                names[i] = hierarchy + "." + Member.Key(value.Kind switch
                {
                    PivotValueKind.Number => ModelValue.Of(value.Number),
                    PivotValueKind.Logical => ModelValue.Of(value.Logical),
                    PivotValueKind.Date => ModelValue.OfDate(value.Number + (field.Cache.Workbook.Date1904 ? 1462 : 0)),
                    PivotValueKind.Text => ModelValue.Of(value.Text),
                    _ => ModelValue.Blank,
                });
            }
        }
        return names;
    }

    /// <summary>The markup of the names of a field's items.</summary>
    public static XElement Named(XNamespace main, IEnumerable<string> names) => new(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{4F2E5C28-24EA-4eb8-9CBF-B6C8F9C3D259}"),
        new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName), new XElement(X15 + "cachedUniqueNames", names.Select((n, i) => new XElement(X15 + "cachedUniqueName", new XAttribute("index", i), new XAttribute("name", PivotMarkup.Encode(n)))))));

    /// <summary>The hierarchies and measures a cache lists, by their places.</summary>
    public static List<string> Listed(PivotCache cache) =>
        [.. (cache.Root.Element(cache.Main + "cacheHierarchies")?.Elements(cache.Main + "cacheHierarchy") ?? []).Select(h => PivotMarkup.Decode((string?)h.Attribute("uniqueName")) ?? "")];

    /// <param name="fields">What the model has now; what a table shows that is gone is left out.</param>
    public static ModelView Read(PivotTable table, ModelFields fields)
    {
        var (definition, cache, main) = (table.Definition, table.Cache, table.Main);
        var view = new ModelView { Definition = definition, Book = table.Workbook };
        var listed = Listed(cache);
        var place = 0;
        foreach (var hierarchy in table.Root.Element(main + "pivotHierarchies")?.Elements(main + "pivotHierarchy") ?? [])
        {
            if (place < listed.Count)
                view.Hierarchies[listed[place]] = hierarchy;
            place++;
        }
        var places = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in cache.Fields)
            places.TryAdd(field.Name, field.Index);

        view.Rows = Axis(definition.RowFields);
        view.Columns = Axis(definition.ColumnFields);
        foreach (var page in definition.PageFields)
        {
            if (Of(page.Field) is not { Entry: { IsMeasure: false } entry } || view.Pages.Exists(p => p.Entry == entry))
                continue;
            var part = Make(entry);
            part.Page = page.Name is { Length: > 0 } name ? name : entry.All;
            part.PageCaption = page.Caption ?? "All";
            view.Pages.Add(part);
        }
        foreach (var data in definition.DataFields)
        {
            if (Of(data.Field) is { Entry: { IsMeasure: true } entry })
                view.Data.Add(entry);
        }
        (view.OfSlicers, view.OfTimelines) = (Slicers.SlicerSync.Hierarchies(table), Slicers.SlicerSync.Hierarchies(table, timelines: true));
        foreach (var name in view.OfSlicers)
        {
            if (fields[name] is { IsMeasure: false } entry && !view.Rows.Concat(view.Columns).Concat(view.Pages).Concat(view.Sliced).Any(p => p.Entry == entry))
                view.Sliced.Add(Make(entry));
        }
        foreach (var filter in definition.Filters)
        {
            if (Of(filter.Field) is not { Entry: { IsMeasure: false } entry, Level: var level } || filter.Criteria == null)
                continue;
            // What the table does not show is filtered by timelines alone.
            if (!view.Rows.Concat(view.Columns).Any(p => p.Entry == entry) && !view.IsTimed(entry))
                continue;
            ModelEntry? measure = null;
            if (filter.OfValues)
            {
                var asked = PivotMarkup.Int(filter.Element!, "iMeasureHier") is { } hierarchy ? (uint)hierarchy < (uint)listed.Count ? listed[hierarchy] : ""
                    : filter.Data < definition.DataFields.Count && Of(definition.DataFields[filter.Data].Field) is { } of ? of.Entry.Unique : "";
                if ((measure = fields[asked]) == null)
                    continue;
            }
            view.Filters.Add(new Filter(entry, level, measure, filter));
        }
        return view;

        (ModelEntry Entry, int Level)? Of(int field) => (uint)field < (uint)cache.Fields.Count ? fields.Find(cache.Fields[field].Name) : null;

        List<Part> Axis(List<int> list)
        {
            var parts = new List<Part>();
            foreach (var field in list)
            {
                if (field == -2)
                    parts.Add(new Part());
                else if (Of(field) is { Entry: { IsMeasure: false } entry } && !parts.Exists(p => p.Entry == entry))
                    parts.Add(Make(entry));
            }
            return parts;
        }

        Part Make(ModelEntry entry)
        {
            var part = new Part { Entry = entry };
            var levels = new List<int>();
            for (var level = 1; level <= entry.Depth && places.TryGetValue(entry.Field(level), out var field) && field < definition.Fields.Count; level++)
                levels.Add(field);
            part.Fields = [.. levels];
            part.Levels = [.. levels.Select(f => definition.Fields[f])];
            (part.Open, part.Closed) = (new List<string>[levels.Count], new List<string>[levels.Count]);
            var marked = new List<string>();
            for (var i = 0; i < levels.Count; i++)
            {
                (part.Open[i], part.Closed[i]) = ([], []);
                var names = Names(cache.Fields[levels[i]]);
                foreach (var item in part.Levels[i].Items)
                {
                    if (item.Type != "data" || (uint)item.Index >= (uint)names.Length)
                        continue;
                    var name = names[item.Index];
                    // An item is closed as those of other tables are, too.
                    var closed = !PivotMarkup.Flag(item.Element!, "e", true) || !item.ShowDetail;
                    if (entry.IsMade ? PivotMarkup.Flag(item.Element!, "d", false) : !closed)
                        part.Open[i].Add(name);
                    if (closed)
                        part.Closed[i].Add(name);
                    if (PivotMarkup.Flag(item.Element!, "s", false))
                        marked.Add(name);
                }
            }
            part.Chosen = marked;
            if (view.Hierarchies.TryGetValue(entry.Unique, out var hierarchy))
            {
                part.Except = PivotMarkup.Flag(hierarchy, "includeNewItemsInFilter", false);
                part.Several = PivotMarkup.Flag(hierarchy, "multipleItemSelectionAllowed", false);
                // Those that stand among the items are not named again, but for the marks beside them.
                part.Chosen.AddRange(hierarchy.Elements(main + "members").Elements(main + "member").Select(m => PivotMarkup.Decode((string?)m.Attribute("name")) ?? "").Where(n => n.Length > 0 && !marked.Contains(n)).ToList());
            }
            return part;
        }
    }
}
