using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

// The settings of a filter, the pivot tables tied to it, and its end.
public sealed partial class SlicerCache
{
    /// <summary>The attributes of what ties a filter to a column of a table, and of what it says of pivot tables, in the order Excel writes them.</summary>
    static readonly string[] SettingOrder = ["tableId", "column", "pivotCacheId", "sortOrder", "customListSort", "showMissing", "crossFilter"];

    void Write() => Workbook.Parts.Write(Part, Root.Document!);

    void Set(string name, string? value, int? only = null)
    {
        Changeable();
        if (Settings is not { } settings)
            throw new InvalidOperationException($"The filter {Name} filters nothing.");
        if (IsOlap)
        {
            // The members of the model have no lists they come in the order of, and none is lost.
            if (name is "customListSort" or "showMissing")
                throw new InvalidOperationException("The items of a filter of the data model have no such setting.");
            // The level of the member of all has none of them (measured).
            foreach (var (at, level) in Data.Child("levels").Children("level").Index())
            {
                if (at > 0 && (only == null || only == at))
                    level.SetAttributeValue(name, value);
            }
            Write();
            RenewMembers();
            return;
        }
        SlicerParts.Set(settings, SettingOrder, name, value);
        Write();
        Renew();
    }

    /// <summary>The column it filters has another name: so has the filter's source, and with it the captions that were the old one.</summary>
    internal void Follow(string column)
    {
        var before = SourceName;
        if (before == column)
            return;
        var slicers = Slicers;
        Root.SetAttributeValue("sourceName", PivotMarkup.Encode(column));
        Write();
        foreach (var slicer in slicers)
            slicer.Follow(before, column);
    }

    const string HidesUri = "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}";

    /// <summary>Has the slicers leave out the items without data, which is an extension of the part, or show them; of a hierarchy at one level or at all of them.</summary>
    void Hide(bool value, int? only)
    {
        var root = Root;
        if (IsOlap)
        {
            var levels = Data.Child("levels").Children("level").Index().Skip(1).Where(l => only != null && only != l.Index ? HidesItems(l.Index) : value).Select(l => (string)l.Item.Attribute("uniqueName")!).ToList();
            if (Hides is { } before)
                SlicerParts.Drop(before);
            if (levels.Count > 0)
            {
                Extend().Add(new XAttribute("count", levels.Count), levels.Select(l => new XElement(SlicerMarkup.X15 + HiddenLevel, new XAttribute("uniqueName", l), new XAttribute("count", 0))));
                CountHidden();
            }
        }
        else if (value == (Hides != null))
            return;
        else if (value)
            Extend();
        else
            SlicerParts.Drop(Hides!);
        Write();

        XElement Extend()
        {
            var list = root.Child("extLst");
            if (list == null)
                root.Add(list = new XElement(root.Name.Namespace + "extLst"));
            var made = new XElement(SlicerMarkup.X15 + "slicerCacheHideItemsWithNoData");
            list.Add(new XElement(SlicerMarkup.Main + "ext", new XAttribute("uri", HidesUri), new XAttribute(XNamespace.Xmlns + "x15", SlicerMarkup.X15.NamespaceName), made));
            return made;
        }
    }

    /// <summary>Says at each level whose items without data are left out how many these are; whether any number was another.</summary>
    bool CountHidden()
    {
        var changed = false;
        foreach (var named in Hides.Children(HiddenLevel).ToList())
        {
            var count = Level(LevelOf(named)).Child("ranges").Children("range").SelectMany(r => r.Children("i")).Count(i => PivotMarkup.Flag(i, "nd", false));
            if (PivotMarkup.Int(named, "count") == count)
                continue;
            named.SetAttributeValue("count", count);
            changed = true;
        }
        return changed;
    }

    // ---------------------------------------------------------------- pivot tables

    /// <summary>
    /// Has the filter filter another pivot table too: it hides the items the slicers do not show as chosen, whatever it
    /// hid before. It has to summarize the same records.
    /// </summary>
    /// <exception cref="InvalidOperationException">The pivot table summarizes other records, its sheet is protected, or the filter is one of a table or an OLAP source.</exception>
    public void AddPivotTable(PivotTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        Changeable();
        if (PivotTables.Contains(table))
            return;
        if (IsOnModel)
        {
            AddModelTable(table);
            return;
        }
        SlicerParts.CheckTie(Workbook, table, CacheId, Name);
        if (PivotField is not { } field)
            throw new InvalidOperationException($"The field of the filter {Name} is gone.");
        var items = Items;
        var picked = items.All(i => i.Chosen) ? null : items.Where(i => i.Chosen).Select(i => i.Index).ToHashSet();
        SlicerParts.Whole(Workbook, Part, () => PivotChange.Run(Workbook, [table], null, () =>
        {
            SlicerParts.Tie(Workbook, Part, Root, table);
            table.Pick(field.Index, picked);
        }));
    }

    /// <summary>
    /// Lets go of a pivot table: it keeps the items hidden that the filter hid as long as it shows the field, and shows
    /// everything again where it does not (measured). The filter keeps its choice, also without any table.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet of the pivot table is protected, or the filter is one of an OLAP source.</exception>
    public void RemovePivotTable(PivotTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        Changeable();
        if (!PivotTables.Contains(table))
            return;
        SlicerParts.Whole(Workbook, Part, () => Untie([table]));
        if (IsOlap)
            RenewMembers();
        else
            Renew();
    }

    /// <summary>Takes the entries of tables out of the part; those it alone kept records from are laid out anew.</summary>
    void Untie(IReadOnlyList<PivotTable> tables)
    {
        if (IsOlap)
        {
            var entry = Entry;
            SlicerParts.Release(Workbook, Part, Root, tables, entry == null ? [] : [.. tables.Where(t => t.IsSliced(entry))]);
            return;
        }
        var field = PivotField?.Index ?? -1;
        var filtered = field < 0 ? [] : tables.Where(t => t.Definition.Fields[field].Axis == PivotAxis.None && t.Picked(field) != null).ToList();
        SlicerParts.Release(Workbook, Part, Root, tables, filtered);
    }

    // ---------------------------------------------------------------- the end

    /// <summary>
    /// Takes the filter out of the workbook, with all slicers that show it, its name among the workbook's, and the pivot
    /// cache where neither a pivot table nor another filter needs it. A table keeps the filter of the column with the rows
    /// it hides; a pivot table keeps its items hidden where it shows the field, and shows everything where it does not.
    /// </summary>
    /// <exception cref="InvalidOperationException">A slicer is locked on a protected sheet, or a pivot table that has to be laid out anew stands on one.</exception>
    public void Delete()
    {
        foreach (var slicer in Slicers)
            slicer.Changeable();
        if ((!IsOlap || IsOnModel) && PivotTables is { Count: > 0 } tables)
            SlicerParts.Whole(Workbook, Part, () => Untie(tables));
        Remove();
    }

    /// <summary>Takes away what the file has of the filter and its slicers; whatever it filters stays as it is.</summary>
    internal void Remove()
    {
        // On the data model slicers have a cache of their own.
        var cache = IsOlap ? Workbook.PivotCaches.FirstOrDefault(c => c.Identifier == CacheId) : PivotCache;
        foreach (var slicer in Slicers)
            slicer.Take();
        SlicerParts.RemoveCache(Workbook, Part, Name);
        SlicerParts.Settle(cache);
    }
}
