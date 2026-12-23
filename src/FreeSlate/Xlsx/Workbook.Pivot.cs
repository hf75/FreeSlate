using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate;

public sealed partial class Workbook
{
    readonly Dictionary<string, PivotCache> pivotCaches = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, PivotTable> pivotTables = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> laidOutPivots = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The name of the workbook part.</summary>
    internal string PartName => part;

    /// <summary>
    /// The workbook's pivot caches, in the order the workbook lists them: the records its pivot tables summarize, one
    /// cache for each source (tables may share one).
    /// </summary>
    public IReadOnlyList<PivotCache> PivotCaches
    {
        get
        {
            var list = new List<PivotCache>();
            var relationships = Package.Relationships(part).Where(r => r.Is("pivotCacheDefinition") && !r.External).ToList();
            var root = markup.Root!;
            var main = root.Name.Namespace;
            var listed = new HashSet<string>(StringComparer.Ordinal);
            foreach (var entry in root.Element(main + "pivotCaches")?.Elements(main + "pivotCache") ?? [])
            {
                var id = RelationshipId(entry);
                if (id == null || !listed.Add(id) || relationships.FirstOrDefault(r => r.Id == id) is not { } relationship || !Package.Exists(relationship.Target))
                    continue;
                list.Add(CacheOf(relationship.Target));
            }
            // Caches the workbook names by relationship only.
            foreach (var relationship in relationships.Where(r => !listed.Contains(r.Id) && Package.Exists(r.Target)))
                list.Add(CacheOf(relationship.Target));
            return list;
        }
    }

    /// <summary>The pivot tables of all sheets, sheet by sheet.</summary>
    public IReadOnlyList<PivotTable> PivotTables => sheets.SelectMany(s => s.PivotTables).ToList();

    /// <summary>The pivot table of a name on any sheet (letters in either case); null where there is none.</summary>
    public PivotTable? PivotTable(string name) => PivotTables.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Refreshes every pivot cache whose source is in the workbook, and lays out the pivot tables that summarize them;
    /// those of other sources stay as they are, and so do those that are not to be refreshed (<see cref="PivotCache.AllowRefresh"/>).
    /// </summary>
    /// <exception cref="InvalidOperationException">A cache could not be refreshed (<see cref="PivotCache.Refresh()"/>); those before it are.</exception>
    public void RefreshPivotTables()
    {
        foreach (var cache in PivotCaches)
        {
            if (cache.AllowRefresh && (cache.SourceKind is PivotSourceKind.Range or PivotSourceKind.Table or PivotSourceKind.Name || cache.SourceKind == PivotSourceKind.Consolidation && !cache.HasRangesOutside))
                cache.Refresh();
        }
    }

    /// <summary>
    /// Adds an empty worksheet before another for a command that makes several: it is named like something, with a number in
    /// brackets where another sheet has that name, and else as Excel names new sheets, with the first number from one on that
    /// no sheet has. The number goes on with each sheet, whatever it is called.
    /// </summary>
    internal Worksheet AddSheet(string? name, ref int number, Worksheet before)
    {
        var index = Place(before, null, false);
        CheckStructure();
        var word = SheetWord();
        while (Sheet(word + PivotMarkup.Text(number)) != null)
            number++;
        var own = word + PivotMarkup.Text(number++);
        return Add(!IsSheetName(name) ? own : Sheet(name) == null ? name : CopyName(name), index);
    }

    internal PivotCache CacheOf(string cachePart)
    {
        if (!pivotCaches.TryGetValue(cachePart, out var cache))
            pivotCaches[cachePart] = cache = new PivotCache(this, cachePart);
        return cache;
    }

    internal PivotTable TableOf(Worksheet sheet, string tablePart)
    {
        if (!pivotTables.TryGetValue(tablePart, out var table) || table.Sheet != sheet)
            pivotTables[tablePart] = table = new PivotTable(sheet, tablePart);
        return table;
    }

    /// <summary>Forgets a pivot table or cache whose part was taken away.</summary>
    internal void ForgetPivot(string gone)
    {
        pivotCaches.Remove(gone);
        pivotTables.Remove(gone);
    }

    /// <summary>Notes that a pivot table was laid out since the workbook was opened, from when on it gives its sheet the print titles it asks for.</summary>
    internal void LaidOut(PivotTable table) => laidOutPivots.Add(table.Part);

    internal bool WasLaidOut(PivotTable table) => laidOutPivots.Contains(table.Part);

    static string? RelationshipId(XElement element) =>
        element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;

    /// <summary>The workbook's entry for a pivot cache (pivotCaches/pivotCache), by the relationship that names the cache.</summary>
    internal XElement? PivotCacheEntry(string relationshipId)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        return root.Element(main + "pivotCaches")?.Elements(main + "pivotCache").FirstOrDefault(e => RelationshipId(e) == relationshipId) ?? KeptCacheEntry(relationshipId);
    }

    /// <summary>The type of a relationship of the workbook's parts as the workbook part's namespace has it.</summary>
    internal string PivotRelationship(string name) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + name;

    /// <summary>
    /// Adds a pivot cache to the workbook's list of them, with the number tables name it by, and writes the workbook part
    /// into the package; the number given.
    /// </summary>
    /// <param name="given">The number of a cache that had one before; null for the next one free.</param>
    internal int AddPivotCacheEntry(string relationshipId, string? given = null)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var caches = root.Element(main + "pivotCaches");
        if (caches == null)
        {
            caches = new XElement(main + "pivotCaches");
            // The schema's place: behind the sheets, names and calculation properties, before what follows them.
            XElement? after = null;
            foreach (var name in new[] { "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews" })
                after = root.Element(main + name) ?? after;
            if (after != null)
                after.AddAfterSelf(caches);
            else
                root.Add(caches);
        }
        // Those that slicers alone show have numbers, too.
        var ids = root.Descendants(main + "pivotCache").Select(e => int.TryParse((string?)e.Attribute("cacheId"), out var id) ? id : 0).DefaultIfEmpty(0).Max();
        // Excel numbers new caches from where the last one ended; a first cache it gives a number of its own.
        var number = int.TryParse(given, out var before) ? before : ids + 1;
        XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        caches.Add(new XElement(main + "pivotCache", new XAttribute("cacheId", number), new XAttribute(relationships + "id", relationshipId)));
        Package.Replace(part, WorkbookPart());
        return number;
    }

    /// <summary>Takes a pivot cache from the workbook's list of them (the part itself is taken away by the caller).</summary>
    internal void RemovePivotCacheEntry(string relationshipId)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        root.Element(main + "pivotCaches")?.Elements(main + "pivotCache").Where(e => RelationshipId(e) == relationshipId).Remove();
        if (root.Element(main + "pivotCaches") is { HasElements: false } empty)
            empty.Remove();
        if (KeptCacheEntry(relationshipId) != null)
            ChangeExtensions(e => Xlsx.Slicers.SlicerParts.Unlist(e, relationshipId));
        Package.Replace(part, WorkbookPart());
    }
}
