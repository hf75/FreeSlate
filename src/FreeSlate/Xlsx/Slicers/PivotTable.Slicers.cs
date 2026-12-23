using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Pivot;

// What slicers and timelines do in a pivot table: a field hides items or has a filter of dates, whether the table shows the
// field or not (measured: scratch cases "choose", "page field", "field moves").
public sealed partial class PivotTable
{
    /// <summary>The items of a field that are not hidden one by one, by their places in the cache; null where none is hidden.</summary>
    internal HashSet<int>? Picked(int index)
    {
        var definition = Definition;
        var items = definition.Fields[index].Items;
        // A filter above the table may show one item alone.
        var page = definition.PageFields.Find(p => p.Field == index)?.Item ?? -1;
        var all = true;
        var picked = new HashSet<int>();
        for (var place = 0; place < items.Count; place++)
        {
            if (items[place].Type != "data")
                continue;
            if (page >= 0 ? place == page : !items[place].Hidden)
                picked.Add(items[place].Index);
            else
                all = false;
        }
        return all ? null : picked;
    }

    /// <summary>Hides the items of a field but those picked, or none; part of a change.</summary>
    internal void Pick(int index, HashSet<int>? picked)
    {
        ListItems(index);
        foreach (var item in Definition.Fields[index].Items.Where(i => i.Type == "data"))
            item.Element!.SetAttributeValue("h", picked != null && !picked.Contains(item.Index) ? "1" : null);
        if (PageElement(index) is { } page)
        {
            // The filter shows several items from then on, also once all are shown again (measured).
            page.SetAttributeValue("item", null);
            if (picked != null)
                FieldElement(index).SetAttributeValue("multipleItemSelectionAllowed", "1");
        }
        Changed();
    }

    /// <summary>
    /// Brings the items of a field the table does not show into their order, as Excel keeps them where a slicer filters it
    /// (measured: an item new in the source stands among the others, not behind them); part of a change.
    /// </summary>
    internal void Arrange(int index)
    {
        var field = Definition.Fields[index];
        var before = field.Items.Select(i => i.Element!).ToList();
        var values = Cache.Fields[index].TableItems;
        var data = field.Items.Where(i => i.Type == "data").ToList();
        if (data.Exists(i => (uint)i.Index >= (uint)values.Count) || Cache.Fields[index].Group is { By: not PivotGroupBy.Items })
            return;
        var order = PivotItemOrder.Sorted([.. data.Select(i => Label(i.Element!, values[i.Index]))], Workbook.Culture, CustomLists).Select(i => data[i].Element!).ToList();
        order.AddRange(before.Where((_, p) => field.Items[p].Type != "data"));
        if (order.SequenceEqual(before))
            return;
        field.Element!.Element(Main + "items")!.ReplaceNodes(order);
        Moved(index, [.. before.Select(e => order.IndexOf(e))]);
    }

    /// <summary>The filter of dates a field has, whichever way it was set; null for none.</summary>
    internal XElement? DateFilter(int index) => Root.Element(Main + "filters")?.Elements(Main + "filter").FirstOrDefault(f => PivotMarkup.Int(f, "fld") == index && TimelineCache.IsOfDates((string?)f.Attribute("type") ?? ""));

    /// <summary>All items of the fields slicers filter are shown again; part of a change that empties the table.</summary>
    void Unpick()
    {
        foreach (var field in SlicerSync.Fields(this, timelines: false))
            Pick(field, null);
    }

    /// <summary>
    /// Gives a field another filter of dates in place of the one it has, or none; part of a change. Its filters of labels
    /// go, and where a field has but one filter those of values too.
    /// </summary>
    /// <param name="index">The field's place.</param>
    /// <param name="filter">The filter, with what it asks.</param>
    /// <param name="step">How much higher than the highest its number is: two for one a timeline sets, one for a field that comes above the table (measured: 2, 4, 6; 3).</param>
    internal void FilterDates(int index, XElement? filter, int step = 2)
    {
        var filters = Root.Element(Main + "filters")?.Elements(Main + "filter").ToList() ?? [];
        var number = filters.Select(f => PivotMarkup.Int(f, "id") ?? 0).DefaultIfEmpty(0).Max() + step;
        var several = PivotMarkup.Flag(Root, "multipleFieldFilters", true);
        RemoveFilters(index, t => filter == null ? TimelineCache.IsOfDates(t) : !several || !FilterDefinition.IsOfValues(t));
        if (filter != null)
        {
            filter.SetAttributeValue("fld", PivotMarkup.Text(index));
            filter.SetAttributeValue("id", PivotMarkup.Text(number));
            var list = PivotMarkup.Child(Root, "filters", PivotMarkup.TableOrder);
            list.Add(filter);
            list.SetAttributeValue("count", list.Elements().Count());
        }
        Changed();
    }
}
