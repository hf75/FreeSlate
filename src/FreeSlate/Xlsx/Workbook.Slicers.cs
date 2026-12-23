using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate;

// Slicers and timelines: the filters of the workbook, and the slicers on its sheets that show them.
public sealed partial class Workbook
{
    readonly Dictionary<string, SlicerCache> slicerCaches = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, TimelineCache> timelineCaches = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The filters slicers show, in the order the workbook lists them: those of pivot tables, then those of tables.</summary>
    public IReadOnlyList<SlicerCache> SlicerCaches => Listed("slicerCache", "slicerCacheDefinition", slicerCaches, name => new SlicerCache(this, name));

    /// <summary>The filters timelines show, in the order the workbook lists them.</summary>
    public IReadOnlyList<TimelineCache> TimelineCaches => Listed("timelineCache", "timelineCacheDefinition", timelineCaches, name => new TimelineCache(this, name));

    /// <summary>The slicer of a name on any sheet (letters in either case); null where there is none.</summary>
    public Slicer? Slicer(string name) => sheets.SelectMany(s => s.Slicers).FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The timeline of a name on any sheet (letters in either case); null where there is none.</summary>
    public Timeline? Timeline(string name) => sheets.SelectMany(s => s.Timelines).FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>What the workbook names by relationships of a kind: in the order its extensions list them, then the others. A part that cannot be read is left out.</summary>
    IReadOnlyList<T> Listed<T>(string kind, string root, Dictionary<string, T> known, Func<string, T> make)
    {
        var related = Package.Relationships(part).Where(r => r.Is(kind) && !r.External).ToList();
        if (related.Count == 0)
            return [];
        var order = new List<string>();
        foreach (var entry in markup.Root!.Child("extLst")?.Descendants().Where(e => e.Name.LocalName == kind || e.Name.LocalName == kind + "Ref") ?? [])
        {
            if (RelationshipId(entry) is { } id)
                order.Add(id);
        }
        var list = new List<T>();
        foreach (var relationship in related.OrderBy(r => order.IndexOf(r.Id) is >= 0 and var at ? at : int.MaxValue))
        {
            if (SlicerMarkup.Read(this, relationship.Target, root) == null)
                continue;
            if (!known.TryGetValue(relationship.Target, out var made))
                known[relationship.Target] = made = make(relationship.Target);
            if (!list.Contains(made))
                list.Add(made);
        }
        return list;
    }

    /// <summary>The number files name a sheet by (sheetId), which stays the same when it is moved or renamed.</summary>
    internal int IdOf(Worksheet sheet)
    {
        SheetsChanging();
        // A sheet that is new gets its number where the list of sheets is written.
        if (!sheetEntries!.ContainsKey(sheet))
            WriteSheets();
        return sheetEntries.TryGetValue(sheet, out var entry) && int.TryParse((string?)entry.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : 0;
    }

    /// <summary>The sheet of a number files name it by; null where there is none.</summary>
    internal Worksheet? SheetOf(int id) => sheets.Find(s => IdOf(s) == id);
}
