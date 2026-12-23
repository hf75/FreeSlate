using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Where the fields of a cache and their items went when it was refreshed, grouped or given other fields: what the
/// definitions of its tables have to follow, which name fields and items by their places.
/// </summary>
sealed class PivotRemap
{
    /// <summary>For each field the cache had, its place now; -1 for one it has no more.</summary>
    public required int[] Fields { get; init; }

    /// <summary>For each field the cache had, the place of each of its items now (-1 for one gone); null where they are where they were.</summary>
    public required int[]?[] Items { get; init; }

    /// <summary>The map of a cache whose fields and items stay, to which others may have been added.</summary>
    public static PivotRemap Same(int fields) => new() { Fields = [.. Enumerable.Range(0, fields)], Items = new int[]?[fields] };

    public int Field(int old) => (uint)old < (uint)Fields.Length ? Fields[old] : -1;
}

// A table's definition following its cache.
public sealed partial class PivotTable
{
    /// <summary>
    /// Rewrites the definition for the fields and items the cache has now: fields the cache lost leave the table, new ones
    /// join it off its axes; items lost are marked, new ones come last or at their place in a field that is sorted, hidden
    /// where the field hides items one by one (measured: p098, p099, p119, p124, p132 to p139).
    /// </summary>
    /// <param name="map">Where fields and items went.</param>
    /// <param name="listing">Whether every field goes on listing its items that did, as in a table given another source (make p13, "another source, dates in groups").</param>
    internal void Follow(PivotRemap map, bool listing = false)
    {
        var root = Root;
        var main = Main;
        var cacheFields = Cache.Fields;
        var old = PivotDefinition.Read(root);
        var elements = new XElement[cacheFields.Count];
        var places = new int[]?[old.Fields.Count];
        var missing = new List<int>();
        for (var f = 0; f < old.Fields.Count; f++)
        {
            var now = map.Field(f);
            if (now < 0)
                continue;
            elements[now] = old.Fields[f].Element!;
            // The table lists the items of the fields on its axes, of those it shows values relative to, and of groups made by
            // hand and what they group, and of those slicers filter; of others no longer (measured: p119, p132, p188 and the
            // corpus's refreshed tables).
            var lists = listing && old.Fields[f].Items.Count > 0 && cacheFields[now].Shares || old.Fields[f].Axis != PivotAxis.None || Slicers.SlicerSync.Filters(this, cacheFields[now].Name) || cacheFields[now].Group is { Discrete.Length: > 0 } || old.DataFields.Exists(d => d.ShowAs != PivotShowAs.Normal && d.BaseField == f)
                || cacheFields.Any(c => c.Index != now && c.Group is { Discrete.Length: > 0 } group && group.BaseField == now);
            if (!lists)
                elements[now].Element(main + "items")?.Remove();
            else if (old.Fields[f].Items.Any(i => i.Type == "data"))
                places[f] = FollowItems(old.Fields[f], cacheFields[now], map.Items[f]);
            else
                missing.Add(now);
        }
        for (var f = 0; f < elements.Length; f++)
            elements[f] ??= NewField(cacheFields[f]);
        var list = PivotMarkup.Child(root, "pivotFields", PivotMarkup.TableOrder);
        list.RemoveNodes();
        list.Add(elements);
        list.SetAttributeValue("count", elements.Length);
        foreach (var field in missing)
        {
            if (cacheFields[field].Shares)
                ListItems(field);
        }

        Renumber(map.Field, Place);
        Write();

        int Place(int field, int place) => (uint)field >= (uint)places.Length ? -1 : places[field] is not { } list ? place : (uint)place < (uint)list.Length ? list[place] : -1;
    }

    /// <summary>
    /// Has the definition name fields, items and data fields by the places they have now, wherever it does: what names one
    /// that is gone goes with it.
    /// </summary>
    /// <param name="field">For the place a field had the one it has now, -1 for a field gone.</param>
    /// <param name="place">For a field's former place and the one of an item in its list the item's now, -1 for an item gone.</param>
    /// <param name="datas">For the place a data field had the one it has now, where they were moved already; null for them to follow their fields.</param>
    internal void Renumber(Func<int, int> field, Func<int, int, int> place, int[]? datas = null)
    {
        var root = Root;
        var main = Main;
        if (datas == null)
        {
            // The data fields first: the others may name them by their places.
            var moved = new List<int>();
            var next = 0;
            foreach (var data in root.Element(main + "dataFields")?.Elements(main + "dataField").ToList() ?? [])
            {
                var now = field(PivotMarkup.Int(data, "fld") ?? 0);
                moved.Add(now < 0 ? -1 : next++);
                if (now < 0)
                {
                    data.Remove();
                    continue;
                }
                data.SetAttributeValue("fld", PivotMarkup.Text(now));
                if (PivotMarkup.Int(data, "baseField") is not { } from || from < 0)
                    continue;
                var to = field(from);
                data.SetAttributeValue("baseField", PivotMarkup.Text(Math.Max(to, 0)));
                // Where nothing is shown relative to an item, Excel leaves the number that stands there.
                if ((string?)data.Attribute("showDataAs") is "difference" or "percent" or "percentDiff" && PivotMarkup.UInt(data, "baseItem") is { } item && item < DataDefinition.PreviousItem)
                    data.SetAttributeValue("baseItem", PivotMarkup.Text(to < 0 ? 0 : Math.Max(place(from, (int)item), 0)));
            }
            datas = [.. moved];
            Counted(root, "dataFields", next);
        }
        var kept = root.Element(main + "dataFields")?.Elements().Count() ?? 0;
        foreach (var axis in new[] { "rowFields", "colFields" })
        {
            var count = 0;
            foreach (var element in root.Element(main + axis)?.Elements(main + "field").ToList() ?? [])
            {
                var index = PivotMarkup.Int(element, "x") ?? 0;
                var now = index == -2 ? kept > 1 ? -2 : -1 : field(index);
                if (now == -1)
                {
                    element.Remove();
                    continue;
                }
                element.SetAttributeValue("x", PivotMarkup.Text(now));
                count++;
            }
            Counted(root, axis, count);
        }
        var pages = 0;
        foreach (var page in root.Element(main + "pageFields")?.Elements(main + "pageField").ToList() ?? [])
        {
            var from = PivotMarkup.Int(page, "fld") ?? 0;
            var now = field(from);
            if (now < 0)
            {
                page.Remove();
                continue;
            }
            pages++;
            page.SetAttributeValue("fld", PivotMarkup.Text(now));
            if (PivotMarkup.Int(page, "item") is { } item and >= 0)
                page.SetAttributeValue("item", Chosen(root.Element(main + "pivotFields")!.Elements().ElementAt(now), place(from, item)) is { } shown ? PivotMarkup.Text(shown) : null);
        }
        Counted(root, "pageFields", pages);
        var filters = 0;
        foreach (var filter in root.Element(main + "filters")?.Elements(main + "filter").ToList() ?? [])
        {
            var now = field(PivotMarkup.Int(filter, "fld") ?? 0);
            var measure = PivotMarkup.Int(filter, "iMeasureFld") is { } d ? (uint)d < (uint)datas.Length ? datas[d] : -1 : (int?)null;
            if (now < 0 || measure is -1)
            {
                filter.Remove();
                if (now >= 0)
                    root.Element(main + "pivotFields")!.Elements().ElementAt(now).SetAttributeValue("measureFilter", null);
                continue;
            }
            filters++;
            filter.SetAttributeValue("fld", PivotMarkup.Text(now));
            if (measure is { } m)
                filter.SetAttributeValue("iMeasureFld", PivotMarkup.Text(m));
        }
        Counted(root, "filters", filters);
        foreach (var area in root.Descendants(main + "pivotArea").ToList())
        {
            if (FollowArea(area, field, place, d => (uint)d < (uint)datas.Length ? datas[d] : -1))
                continue;
            // What was told of something that is gone goes with it.
            var owner = area.Ancestors().FirstOrDefault(a => a.Name.LocalName is "format" or "chartFormat" or "conditionalFormat" or "autoSortScope");
            if (owner?.Parent is not { } group)
                continue;
            owner.Remove();
            if (owner.Name.LocalName == "autoSortScope")
                group.SetAttributeValue("sortType", null);
            else
                Counted(root, group.Name.LocalName, group.Elements().Count());
        }
    }

    /// <summary>The element of a field's filter above the table; null where it is none.</summary>
    internal XElement? PageElement(int index) => Root.Element(Main + "pageFields")?.Elements(Main + "pageField").FirstOrDefault(p => PivotMarkup.Int(p, "fld") == index);

    /// <summary>Puts a filter above the table at another place among the others, counted from 1; part of a change.</summary>
    internal void MovePage(int index, int position)
    {
        var element = PageElement(index)!;
        var list = element.Parent!;
        element.Remove();
        if (list.Elements().ElementAtOrDefault(position - 1) is { } at)
            at.AddBeforeSelf(element);
        else
            list.Add(element);
        Changed();
    }

    /// <summary>Counts a list of the definition anew, or takes it away where nothing is left in it.</summary>
    static void Counted(XElement root, string name, int count)
    {
        if (root.Element(root.Name.Namespace + name) is not { } list)
            return;
        if (count == 0)
            list.Remove();
        else
            list.SetAttributeValue("count", PivotMarkup.Text(count));
    }

    /// <summary>
    /// Puts the places an area names (pivotArea: its field, and the fields and items of its references) where they are now;
    /// false where one of them is gone.
    /// </summary>
    internal static bool FollowArea(XElement area, Func<int, int> field, Func<int, int, int> place, Func<int, int> data)
    {
        if (PivotMarkup.Int(area, "field") is { } own && own >= 0)
        {
            if (field(own) is var now && now < 0)
                return false;
            area.SetAttributeValue("field", PivotMarkup.Text(now));
        }
        foreach (var reference in area.Descendants(area.Name.Namespace + "reference"))
        {
            var number = PivotMarkup.UInt(reference, "field");
            var values = number is null or 4294967294;
            var index = values ? -2 : (int)number!.Value;
            if (!values)
            {
                if (field(index) is var now && now < 0)
                    return false;
                reference.SetAttributeValue("field", PivotMarkup.Text(now));
            }
            foreach (var x in reference.Elements(area.Name.Namespace + "x"))
            {
                var item = PivotMarkup.Int(x, "v") ?? 0;
                var to = values ? data(item) : place(index, item);
                if (to < 0)
                    return false;
                x.SetAttributeValue("v", PivotMarkup.Text(to));
            }
        }
        return true;
    }

    /// <summary>The item a filter shows after its own went: itself where the source still has it, else the next one it has, from the first again.</summary>
    static int? Chosen(XElement field, int place)
    {
        var items = field.Element(field.Name.Namespace + "items")?.Elements().ToList() ?? [];
        for (var n = 0; n < items.Count; n++)
        {
            var at = (Math.Max(place, 0) + n) % items.Count;
            if (((string?)items[at].Attribute("t") ?? "data") == "data" && !PivotMarkup.Flag(items[at], "m", false))
                return at;
        }
        return null;
    }

    /// <summary>Brings a field's items in step with its cache field's; for each place an item had the one it has now, -1 for an item gone.</summary>
    int[] FollowItems(FieldDefinition field, PivotCacheField cacheField, int[]? map)
    {
        var main = Main;
        var values = cacheField.TableItems;
        var ranges = cacheField.Group is { By: not PivotGroupBy.Items };
        var kept = new List<(XElement Element, int Index, int Place)>();
        var rest = new List<(XElement Element, int Place)>();
        var listed = new HashSet<int>();
        for (var p = 0; p < field.Items.Count; p++)
        {
            var item = field.Items[p];
            if (item.Type != "data")
            {
                rest.Add((item.Element!, p));
                continue;
            }
            var now = map == null ? item.Index : (uint)item.Index < (uint)map.Length ? map[item.Index] : -1;
            if (now < 0 || now >= values.Count || !listed.Add(now))
                continue;
            item.Element!.SetAttributeValue("x", PivotMarkup.Text(now));
            item.Element.SetAttributeValue("m", cacheField.IsLost(now) ? "1" : null);
            kept.Add((item.Element, now, p));
        }
        // New items come after the others, shown unless the field hides items one by one and new ones with them; where
        // none of the old ones is left, as in a field grouped now, all are shown.
        var hide = kept.Count > 0 && field.Items.Any(i => i.Hidden) && !PivotMarkup.Flag(field.Element!, "includeNewItemsInFilter", false);
        for (var x = 0; x < values.Count; x++)
        {
            if (listed.Contains(x) || cacheField.IsLost(x))
                continue;
            var element = new XElement(main + "item");
            if (hide)
                element.SetAttributeValue("h", "1");
            if (cacheField.IsCalculatedItem(x))
                element.SetAttributeValue("f", "1");
            element.SetAttributeValue("x", PivotMarkup.Text(x));
            kept.Add((element, x, -1));
        }
        var descending = field.SortType == "descending";
        if (ranges)
        {
            // Groups by ranges stand in their own order, unless the bounds are the same and only a name of one of the ends is new.
            if (kept.Count != field.Items.Count - rest.Count || field.SortType != "manual")
                kept.Sort((a, b) => descending ? b.Index.CompareTo(a.Index) : a.Index.CompareTo(b.Index));
        }
        else if (field.SortType != "manual" && field.SortByData < 0)
            kept = [.. PivotItemOrder.Sorted([.. kept.Select(k => Label(k.Element, values[k.Index]))], Workbook.Culture, CustomLists, descending).Select(i => kept[i])];
        var list = field.Element!.Element(main + "items")!;
        list.RemoveNodes();
        list.Add(kept.Select(k => k.Element), rest.Select(r => r.Element));
        list.SetAttributeValue("count", kept.Count + rest.Count);
        var places = new int[field.Items.Count];
        Array.Fill(places, -1);
        for (var i = 0; i < kept.Count; i++)
        {
            if (kept[i].Place >= 0)
                places[kept[i].Place] = i;
        }
        for (var i = 0; i < rest.Count; i++)
            places[rest[i].Place] = kept.Count + i;
        return places;
    }

    /// <summary>What an item is sorted by: its caption where it has one, else its value.</summary>
    static PivotValue Label(XElement item, PivotValue value) => (string?)item.Attribute("n") is { } caption ? PivotValue.FromText(PivotMarkup.Decode(caption)!) : value;

    /// <summary>Whether the words of Excel's lists come in the lists' order where items are sorted.</summary>
    bool CustomLists => PivotMarkup.Flag(Root, "customListSort", true);

    /// <summary>A field of the cache as a table has it that does not show it.</summary>
    internal XElement NewField(PivotCacheField field)
    {
        var main = Main;
        var element = new XElement(main + "pivotField");
        if (field.IsCalculated)
        {
            foreach (var place in new[] { "dragToRow", "dragToCol", "dragToPage" })
                element.SetAttributeValue(place, "0");
            element.SetAttributeValue("showAll", "0");
            element.SetAttributeValue("defaultSubtotal", "0");
            return element;
        }
        // The form of a table's own fields: compact, outline or tabular.
        if (!PivotMarkup.Flag(Root, "compact", true))
        {
            element.SetAttributeValue("compact", "0");
            if (!PivotMarkup.Flag(Root, "outline", false))
                element.SetAttributeValue("outline", "0");
        }
        if (field.NumberFormatId != 0)
            element.SetAttributeValue("numFmtId", PivotMarkup.Text(field.NumberFormatId));
        element.SetAttributeValue("showAll", "0");
        return element;
    }

    /// <summary>
    /// Lists a field's items in the table, as it needs them on an axis or in a filter: sorted, groups by ranges in their
    /// own order, with an item for its subtotal. The cache field's records come to share their values where they did not.
    /// </summary>
    internal void ListItems(int index)
    {
        var main = Main;
        var element = FieldElement(index);
        if (element.Element(main + "items") is { HasElements: true })
            return;
        Cache.Share(index);
        var field = Cache.Fields[index];
        var values = field.TableItems;
        int[] order = field.Group is { By: not PivotGroupBy.Items } ? [.. Enumerable.Range(0, values.Count)] : PivotItemOrder.Sorted(values, Workbook.Culture, CustomLists);
        var list = new XElement(main + "items");
        foreach (var x in order)
        {
            if (field.IsLost(x))
                continue;
            var item = new XElement(main + "item");
            if (field.IsCalculatedItem(x))
                item.SetAttributeValue("f", "1");
            item.SetAttributeValue("x", PivotMarkup.Text(x));
            list.Add(item);
        }
        PivotMarkup.Replace(element, "items", list, PivotMarkup.FieldOrder);
        SubtotalItems(element);
        Changed();
    }

    /// <summary>Puts the items that stand for a field's subtotals behind its others: one for each function, or the automatic one's.</summary>
    internal static void SubtotalItems(XElement field)
    {
        var main = field.Name.Namespace;
        if (field.Element(main + "items") is not { } list)
            return;
        list.Elements().Where(i => ((string?)i.Attribute("t") ?? "data") != "data").Remove();
        var functions = PivotDefinition.SubtotalsOf(field);
        if (functions.Count > 0)
            list.Add(functions.Select(f => new XElement(main + "item", new XAttribute("t", PivotDefinition.SubtotalType(f)))));
        else if (PivotMarkup.Flag(field, "defaultSubtotal", true))
            list.Add(new XElement(main + "item", new XAttribute("t", "default")));
        list.SetAttributeValue("count", list.Elements().Count());
    }
}
