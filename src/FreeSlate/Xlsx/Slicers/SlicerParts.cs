using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Pivot;
using static FreeSlate.Xlsx.Slicers.SlicerMarkup;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>What a filter and what shows it are of: each kind has a list of its own in the workbook and on a sheet.</summary>
enum FilterKind { PivotSlicer, TableSlicer, Timeline }

/// <summary>
/// Makes the parts of filters, slicers and timelines and takes them away, with the relationships, the lists in the
/// extensions and the names of the workbook that go with them, as Excel 16 writes them.
/// </summary>
static class SlicerParts
{
    /// <summary>The extensions of a workbook in the order Excel writes them (measured in a workbook with filters of all kinds).</summary>
    static readonly string[] BookOrder =
    [
        KeptCaches, PivotCaches, "{79F54976-1DA5-4618-B147-4CDE4B953A38}", KeptTimelineCaches, TimelineCaches, TableCaches, ChartCaches, ChartTables,
        "{140A7094-0E35-4892-8432-C4D2E57EDEB5}", "{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}", "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}", "{D14903EA-33C4-47F7-8F05-3474C54BE107}",
    ];

    /// <summary>The extensions of a sheet: [MS-XLSX] 2.2.6's order, the slicers of tables before the timelines (measured).</summary>
    static readonly string[] SheetOrder =
    [
        "{78C0D931-6437-407d-A8EE-F0AAD7539E65}", "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}", PivotSlicers,
        "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}", "{01252117-D84E-4E92-8308-4BE1C098FCBB}", "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}", TableSlicers, Timelines,
    ];

    static string Uri(FilterKind kind, bool sheet) => kind switch
    {
        FilterKind.PivotSlicer => sheet ? PivotSlicers : PivotCaches,
        FilterKind.TableSlicer => sheet ? TableSlicers : TableCaches,
        _ => sheet ? Timelines : TimelineCaches,
    };

    // ---------------------------------------------------------------- lists in extensions

    /// <summary>Adds an entry with a relationship to a list among extensions; what is missing on the way is made at its place.</summary>
    public static void List(XElement extensions, string uri, string[] order, XName list, XName entry, string relationship, string? number = null)
    {
        var ext = extensions.Children("ext").FirstOrDefault(e => Is(e, uri));
        if (ext == null)
        {
            // The list of the slicers of tables is one of 2013 around the entries of 2010.
            var own = uri is TableCaches or TableSlicers ? X15 : list.Namespace;
            ext = new XElement(extensions.Name.Namespace + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + (own == X15 ? "x15" : "x14"), own.NamespaceName));
            var rank = Rank(order, uri);
            if (extensions.Children("ext").FirstOrDefault(e => Rank(order, (string?)e.Attribute("uri")) > rank) is { } next)
                next.AddBeforeSelf(ext);
            else
                extensions.Add(ext);
        }
        var target = ext.Element(list);
        if (target == null)
        {
            ext.Add(target = new XElement(list));
            if (uri is TableCaches or TableSlicers)
                target.Add(new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName));
        }
        target.Add(new XElement(entry, number == null ? null : new XAttribute("cacheId", number), new XAttribute(Office + "id", relationship)));
    }

    static bool Is(XElement ext, string uri) => string.Equals((string?)ext.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase);

    static int Rank(string[] order, string? uri) => Array.FindIndex(order, u => string.Equals(u, uri, StringComparison.OrdinalIgnoreCase));

    /// <summary>Takes the entry of a relationship out of the lists of slicers and timelines, and what is empty then.</summary>
    public static void Unlist(XElement extensions, string relationship)
    {
        foreach (var ext in extensions.Children("ext").ToList())
        {
            var entries = ext.Descendants().Where(e => e.Name.LocalName is "slicerCache" or "timelineCacheRef" or "slicer" or "timelineRef" or "pivotCache" or "pivotTableReference" && (string?)e.Attribute(Office + "id") == relationship).ToList();
            foreach (var entry in entries)
            {
                var list = entry.Parent!;
                entry.Remove();
                if (!list.HasElements)
                    list.Remove();
            }
            if (entries.Count > 0 && !ext.HasElements)
                ext.Remove();
        }
    }

    // ---------------------------------------------------------------- filters

    const string Unknown = "#N/A";

    /// <summary>Adds a filter's part to the workbook, its entry in the workbook's list, and its name; the part.</summary>
    public static string AddCache(Workbook book, FilterKind kind, XElement root)
    {
        var timeline = kind == FilterKind.Timeline;
        var part = SheetParts.Free(book.Package, timeline ? "/xl/timelineCaches/timelineCache" : "/xl/slicerCaches/slicerCache", ".xml");
        var relationship = SheetParts.Add(book.Package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), timeline ? TimelineCacheRelationship : CacheRelationship, timeline ? TimelineCacheType : CacheType);
        book.ChangeExtensions(e => List(e, Uri(kind, false), BookOrder, kind switch { FilterKind.PivotSlicer => X14 + "slicerCaches", FilterKind.TableSlicer => X15 + "slicerCaches", _ => X15 + "timelineCacheRefs" },
            timeline ? X15 + "timelineCacheRef" : X14 + "slicerCache", relationship));
        // A filter is one of the workbook's names, which stands for nothing.
        book.Names.Put(SlicerMarkup.Text(root, "name")!, Unknown, null);
        return part;
    }

    public static void RemoveCache(Workbook book, string part, string name)
    {
        foreach (var relationship in book.Package.Relationships(book.PartName).Where(r => !r.External && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            SheetParts.Remove(book.Package, book.PartName, relationship);
            book.ChangeExtensions(e => Unlist(e, relationship.Id));
        }
        if (book.Names[name] is { Sheet: null } defined && defined.Text == Unknown)
            book.Names.Remove(name);
        book.ForgetFilter(part);
    }

    /// <summary>Does what changes a filter's part and pivot tables at once; where it is refused, the part is as it was before.</summary>
    public static void Whole(Workbook book, string part, Action change)
    {
        var bytes = book.Package.ReadBytes(part, keep: true);
        try
        {
            change();
        }
        catch
        {
            book.Package.Replace(part, bytes);
            book.Parts.Renewed();
            throw;
        }
    }

    /// <summary>Refuses to tie a pivot table to a filter that is of other records.</summary>
    /// <param name="id">The number of the pivot cache the filter is of; null for a filter of a table.</param>
    public static void CheckTie(Workbook book, PivotTable table, uint? id, string name)
    {
        if (table.Workbook != book)
            throw new ArgumentException($"{table.Name} is a pivot table of another workbook.", nameof(table));
        if (id == null || table.CacheOrNull is not { } cache || cache.Identifier != id)
            throw new InvalidOperationException($"The pivot table {table.Name} does not summarize the records the filter {name} is of.");
        if (!cache.HasRecords)
            throw new InvalidOperationException(PivotTable.NoData);
    }

    /// <summary>Adds a pivot table to those a filter's part names.</summary>
    public static void Tie(Workbook book, string part, XElement root, PivotTable table)
    {
        Enter(book, root, table);
        book.Parts.Write(part, root.Document!);
    }

    const string SheetlessUri = "{03082B11-2C62-411c-B77F-237D8FCFBE4C}";

    /// <summary>The list of pivot tables on no sheet, behind charts, that a slicers' part has in an extension; null for none.</summary>
    static XElement? Sheetless(XElement root) => root.Child("extLst").Children("ext").Select(e => e.Child("slicerCachePivotTables")).FirstOrDefault(l => l != null);

    /// <summary>All entries for pivot tables a filter's part has: with the numbers of their sheets and their names; Excel gives one on no sheet the greatest number there is.</summary>
    public static IEnumerable<XElement> Entries(XElement root) => root.Child("pivotTables").Children("pivotTable").Concat(Sheetless(root).Children("pivotTable"));

    /// <summary>The entries for a pivot table.</summary>
    public static IEnumerable<XElement> Entries(Workbook book, XElement root, PivotTable table)
    {
        var (id, name) = (table.OnSheet ? book.IdOf(table.Sheet) : default(int?), table.Name);
        return Entries(root).Where(e => PivotMarkup.Int(e, "tabId") == id && SlicerMarkup.Text(e, "name") == name);
    }

    /// <summary>Names a pivot table in the markup of a filter's part.</summary>
    public static void Enter(Workbook book, XElement root, PivotTable table)
    {
        var ns = root.Name.Namespace;
        // A timeline has one list for all tables.
        var among = table.OnSheet || ns == X15;
        var list = among ? root.Child("pivotTables") : Sheetless(root);
        if (list == null && among)
        {
            root.AddFirst(list = new XElement(ns + "pivotTables"));
        }
        else if (list == null)
        {
            var extensions = root.Child("extLst");
            if (extensions == null)
                root.Add(extensions = new XElement(ns + "extLst"));
            extensions.AddFirst(new XElement(SlicerMarkup.Main + "ext", new XAttribute("uri", SheetlessUri), new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName), list = new XElement(X15 + "slicerCachePivotTables")));
        }
        list.Add(new XElement(ns + "pivotTable", new XAttribute("tabId", table.OnSheet ? PivotMarkup.Text(book.IdOf(table.Sheet)) : "4294967295"), new XAttribute("name", PivotMarkup.Encode(table.Name))));
    }

    /// <summary>Takes an entry out of its list, and with the last one the list and the extension it stands in.</summary>
    public static void Drop(XElement entry)
    {
        XElement? emptied = entry.Parent;
        entry.Remove();
        while (emptied is { HasElements: false, Parent: { } above })
        {
            emptied.Remove();
            emptied = above;
        }
    }

    /// <summary>Takes pivot tables from those a filter's part names, and lays out anew those the filter kept records from.</summary>
    public static void Release(Workbook book, string part, XElement root, IReadOnlyList<PivotTable> tables, IReadOnlyList<PivotTable> filtered)
    {
        if (filtered.Count > 0)
            PivotChange.Run(book, filtered, null, Go);
        else
            Go();

        void Go()
        {
            foreach (var entry in tables.SelectMany(t => Entries(book, root, t)).ToList())
                Drop(entry);
            book.Parts.Write(part, root.Document!);
        }
    }

    /// <summary>A filter is gone: the pivot cache goes with it where neither a pivot table nor another filter needs it.</summary>
    public static void Settle(PivotCache? cache)
    {
        if (cache != null && cache.PivotTables.Count == 0 && !SlicerSync.Keeps(cache))
            PivotMaker.Take(cache);
    }

    /// <summary>Lists a pivot cache no pivot table summarizes any more, but slicers show, among the workbook's extensions.</summary>
    public static void KeepCache(XElement extensions, string relationship, string number, bool timelines) =>
        List(extensions, timelines ? KeptTimelineCaches : KeptCaches, BookOrder, timelines ? X15 + "timelineCachePivotCaches" : X14 + "pivotCaches", extensions.Name.Namespace + "pivotCache", relationship, number);

    /// <summary>Lists the cache of a pivot table that stands behind a chart alone, and the table itself.</summary>
    public static void ListChartCache(XElement extensions, string relationship, string number) =>
        List(extensions, ChartCaches, BookOrder, X15 + "pivotCaches", extensions.Name.Namespace + "pivotCache", relationship, number);

    public static void ListChartTable(XElement extensions, string relationship) =>
        List(extensions, ChartTables, BookOrder, X15 + "pivotTableReferences", X15 + "pivotTableReference", relationship);

    /// <summary>Refuses a name no filter can have, one the workbook has given already, and any in a shared workbook.</summary>
    /// <param name="own">The name the filter has now; its letters may change from small ones to capitals.</param>
    public static void CheckName(Workbook book, string name, string own)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        Editing.Refusals.Unshared(book);
        if (!Formulas.FormulaParser.IsName(name, book.Culture))
            throw new ArgumentException($"'{name}' cannot be the name of a filter: it has to begin with a letter or an underscore, have no spaces, and not read as a cell.", nameof(name));
        if (!string.Equals(name, own, StringComparison.OrdinalIgnoreCase) && Taken(book, name))
            throw new InvalidOperationException($"The workbook has a filter or a name {name} already.");
    }

    /// <summary>A filter has another name: the workbook's names have the new one in place of the old.</summary>
    public static void Renamed(Workbook book, string before, string now)
    {
        if (book.Names[before] is { Sheet: null } defined && defined.Text == Unknown)
            book.Names.Remove(before);
        book.Names.Put(now, Unknown, null);
    }

    /// <summary>
    /// A name for a filter as Excel makes it (measured): the word for one and the name of its column, _ for signs no name
    /// has, none at its end: "Net sales" gives Slicer_Net_sales, "A&amp;B (x)" Slicer_A_B__x, "$" Slicer; numbers from 1
    /// behind it where the name is taken.
    /// </summary>
    public static string CacheName(Workbook book, FilterKind kind, string source, bool olap = false)
    {
        // The words of a German Excel are measured, the English ones known from its files.
        var german = book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
        var word = kind != FilterKind.Timeline ? german ? "Datenschnitt" : "Slicer" : (olap ? "" : "Native") + (german ? "Zeitachse" : "Timeline");
        var stem = (word + "_" + string.Concat(source.Select(c => char.IsLetterOrDigit(c) || c is '.' or '_' ? c : '_'))).TrimEnd('_');
        if (stem.Length > 250)
            stem = stem[..250];
        var name = stem;
        for (var n = 1; Taken(book, name); n++)
            name = stem + n.ToString(CultureInfo.InvariantCulture);
        return name;
    }

    /// <summary>Whether the workbook has a filter or a name of a name.</summary>
    public static bool Taken(Workbook book, string name) => book.Names[name] != null
        || book.SlicerCaches.Any(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) || book.TimelineCaches.Any(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));

    // ---------------------------------------------------------------- slicers and timelines

    /// <summary>The name of a slicer or a timeline no other has: the one wanted, or with a number from 1 behind it ("Region 1").</summary>
    public static string FreeName(Workbook book, string wanted)
    {
        var name = wanted;
        for (var n = 1; NameTaken(book, name); n++)
            name = $"{wanted} {n.ToString(CultureInfo.InvariantCulture)}";
        return name;
    }

    /// <summary>
    /// The name of a copy: a number at the end of the name gives way to the next one after it that is free (measured: the
    /// copy of "One 5" is "One 6"; copies of "Region" and "Region 1" are "Region 2" and "Region 3"; "Two7" gives "Two7 1").
    /// </summary>
    public static string CopyName(Workbook book, string name)
    {
        var digits = name.Length;
        while (digits > 0 && char.IsAsciiDigit(name[digits - 1]))
            digits--;
        if (digits < 2 || name[digits - 1] != ' ' || !int.TryParse(name.AsSpan(digits), NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number > 1_000_000)
            return FreeName(book, name);
        string copy;
        do
            copy = string.Create(CultureInfo.InvariantCulture, $"{name.AsSpan(0, digits)}{++number}");
        while (NameTaken(book, copy));
        return copy;
    }

    public static bool NameTaken(Workbook book, string name) => book.Slicer(name) != null || book.Timeline(name) != null;

    /// <summary>Adds a slicer or a timeline to its sheet's part of them, which is made where the sheet has none of the kind; the part.</summary>
    public static string AddEntry(Worksheet sheet, FilterKind kind, XElement element)
    {
        var package = sheet.Workbook.Package;
        var timeline = kind == FilterKind.Timeline;
        sheet.Load();
        var id = SheetSections.Find(sheet, "extLst").Children("ext").FirstOrDefault(e => Is(e, Uri(kind, true)))?.Descendants().Select(e => (string?)e.Attribute(Office + "id")).FirstOrDefault(i => i != null);
        if (id != null && package.Relationship(sheet.Part!, id) is { External: false } known && Read(sheet.Workbook, known.Target, timeline ? "timelines" : "slicers") is { } there)
        {
            there.Add(element);
            sheet.Workbook.Parts.Write(known.Target, there.Document!);
            return known.Target;
        }
        var part = SheetParts.Free(package, timeline ? "/xl/timelines/timeline" : "/xl/slicers/slicer", ".xml");
        var root = Root(timeline ? "timelines" : "slicers", timeline ? X15 : X14);
        root.Add(element);
        var relationship = SheetParts.Add(package, sheet.Part!, part, PackageParts.Bytes(new XDocument(root)), timeline ? TimelinesRelationship : SlicersRelationship, timeline ? TimelinesType : SlicersType);
        SheetSections.Change(sheet, "extLst", e => List(e, Uri(kind, true), SheetOrder, timeline ? X15 + "timelineRefs" : X14 + "slicerList", timeline ? X15 + "timelineRef" : X14 + "slicer", relationship));
        return part;
    }

    /// <summary>Takes a slicer or a timeline out of its part; the last one takes the part with it.</summary>
    public static void RemoveEntry(Worksheet sheet, string part, XElement element)
    {
        var (package, root) = (sheet.Workbook.Package, element.Parent!);
        element.Remove();
        if (root.HasElements)
        {
            sheet.Workbook.Parts.Write(part, root.Document!);
            return;
        }
        foreach (var relationship in package.Relationships(sheet.Part!).Where(r => !r.External && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            SheetParts.Remove(package, sheet.Part!, relationship);
            if (SheetSections.Find(sheet, "extLst") != null)
                SheetSections.Change(sheet, "extLst", e => Unlist(e, relationship.Id));
        }
        sheet.Workbook.Parts.Renewed();
    }

    /// <summary>The root of a part of these kinds with the names Excel declares in it.</summary>
    public static XElement Root(string name, XNamespace own)
    {
        // Of a timeline's filter the names of the main format are declared where they are used.
        var apart = name == "timelineCacheDefinition";
        return new XElement(own + name, new XAttribute("xmlns", own.NamespaceName), apart ? new XAttribute(XNamespace.Xmlns + "x15", own.NamespaceName) : null,
            new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName), new XAttribute(Mc + "Ignorable", apart ? "xr10" : "x xr10"),
            apart ? null : new XAttribute(XNamespace.Xmlns + "x", Main.NamespaceName), new XAttribute(XNamespace.Xmlns + "xr10", Xr10.NamespaceName));
    }

    /// <summary>Gives the entry of a copy another name, another filter and another number.</summary>
    public static void Become(XElement element, string name, string cache)
    {
        element.SetAttributeValue("name", PivotMarkup.Encode(name));
        element.SetAttributeValue("cache", PivotMarkup.Encode(cache));
        if (Uid(element) != null)
            element.SetAttributeValue(Xr10 + "uid", NewUid());
    }

    /// <summary>A number no other element of the world has, as files write them.</summary>
    public static string NewUid() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>Sets an attribute, put in at its place among the names in order; null takes it away.</summary>
    public static void Set(XElement element, string[] order, string name, string? value)
    {
        if (value == null || element.Attribute(name) != null)
        {
            element.SetAttributeValue(name, value);
            return;
        }
        var rank = Array.IndexOf(order, name);
        var all = element.Attributes().ToList();
        var at = all.FindLastIndex(a => a.IsNamespaceDeclaration || Array.IndexOf(order, a.Name.LocalName) is >= 0 and var r && r < rank) + 1;
        all.Insert(at, new XAttribute(name, value));
        element.ReplaceAttributes(all);
    }
}
