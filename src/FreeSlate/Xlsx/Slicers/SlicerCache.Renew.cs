using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

// What the part of a filter of pivot tables says of its items: their order, which are chosen and which have data.
public sealed partial class SlicerCache
{
    /// <summary>
    /// Writes what the pivot tables show of the field's items now. An item has data where any of the tables has some of it
    /// under the filters of its other fields: items hidden one by one, an item chosen above the table, labels and dates;
    /// filters of values do not count (measured). Excel looks for the data anew only when items are chosen or hidden: after
    /// a filter of labels or dates its slicers show what they showed until the next choice in one of them; ours show the
    /// same as Excel's then at once. Without a table left all stays as it is.
    /// </summary>
    internal void Renew()
    {
        var tables = PivotTables;
        if (tables.Count == 0 || Data is not { } data)
            return;
        if (PivotField is not { } field)
        {
            Remove();
            return;
        }
        var picked = tables[0].Picked(field.Index);
        var values = field.TableItems;
        HashSet<int>? found = null;
        if (CrossFilter != SlicerCrossFilter.None && field.Cache.HasRecords)
        {
            found = [];
            foreach (var table in tables)
                found.UnionWith(PivotLayout.WithData(table, field.Index));
        }
        // Those the tables list: an item new in the source is one of them, and one that is lost.
        var listed = tables[0].Definition.Fields[field.Index].Items.Where(i => i.Type == "data" && (uint)i.Index < (uint)values.Count).Select(i => i.Index).Distinct().ToList();
        if (listed.Count == 0)
            listed = [.. Enumerable.Range(0, values.Count)];
        else
            listed.Sort();
        List<int> ordered = [.. Order([.. listed.Select(i => values[i])]).Select(i => listed[i])];
        if (found != null && CrossFilter is SlicerCrossFilter.WithDataFirst or SlicerCrossFilter.Hidden)
            ordered = [.. ordered.OrderBy(i => !found.Contains(i))];
        var ns = data.Name.Namespace;
        var items = new XElement(ns + "items", new XAttribute("count", ordered.Count));
        foreach (var index in ordered)
        {
            var item = new XElement(ns + "i", new XAttribute("x", index));
            if (picked == null || picked.Contains(index))
                item.SetAttributeValue("s", "1");
            if (found != null && !found.Contains(index))
                item.SetAttributeValue("nd", "1");
            items.Add(item);
        }
        if (data.Child("items") is { } before && XNode.DeepEquals(before, items))
            return;
        data.Children("items").ToList().ForEach(e => e.Remove());
        data.AddFirst(items);
        Write();
    }
}
