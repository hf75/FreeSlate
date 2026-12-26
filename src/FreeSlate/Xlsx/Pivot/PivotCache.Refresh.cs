using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

// A cache read anew from its source, as Excel's refresh reads it (measured: tests/corpus/xlsx/questions/pivot).
public sealed partial class PivotCache
{
    /// <summary>
    /// Reads the cache's records anew from its source, with its fields and their items, and lays out every pivot table
    /// that summarizes it. A column whose header is the same is the same field, wherever it stands now; groups of dates
    /// and numbers get the bounds the values have now.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The source is gone or no list with headers, or outside the workbook with nothing that answers for it (see
    /// <see cref="Queries.WorkbookConnection.RefreshAsync"/>), or a table would no longer fit on its sheet or lie over another one:
    /// then all is left as it was.
    /// </exception>
    public void Refresh()
    {
        if (ConnectionId >= 0 && !IsOnModel)
            RefreshOutside();
        else
            Refresh(null);
    }

    /// <summary>
    /// Has the cache take its records from somewhere else in the workbook from now on, and refreshes it: the pivot tables
    /// keep the fields the new source has columns of the same names for.
    /// </summary>
    /// <param name="source">What it summarizes: "Data!A1:F61", "Data!A:F", "Sales".</param>
    /// <exception cref="InvalidOperationException">As for <see cref="Refresh()"/>.</exception>
    public void SetSource(string source) => SetSource(source, forget: false);

    /// <param name="source">What the cache summarizes from now on.</param>
    /// <param name="forget">Whether items the new source does not hold are gone at once, as they are for a table that gets a new cache.</param>
    internal void SetSource(string source, bool forget)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        if (SourceKind is not (PivotSourceKind.Range or PivotSourceKind.Table or PivotSourceKind.Name))
            throw new InvalidOperationException("The pivot cache does not take its records from the workbook.");
        // A range without a sheet's name is one of the sheet of the first pivot table.
        var sheet = PivotTables.Count > 0 ? PivotTables[0].Sheet : Workbook.Sheets[0];
        var made = PivotMaker.Source(Workbook, sheet, source, Main);
        Refresh(() => WorksheetSource!.ReplaceWith(made), forget);
    }

    /// <summary>Refreshes the cache, after a change of what it is made of.</summary>
    /// <param name="source">Gives the records; null for those of the source in the workbook.</param>
    internal void Refresh(Action? before, bool forget = false, Func<PivotSource>? source = null)
    {
        if (!AllowRefresh)
            throw new InvalidOperationException("The PivotTable report is set not to be refreshed.");
        if (IsOnModel)
        {
            // The tables of the model that come from the workbook are filled anew; the others stay (see DataModel.Refresh).
            Workbook.Model.Refresh();
            return;
        }
        PivotChange.Run(Workbook, PivotTables, this, () =>
        {
            before?.Invoke();
            // A cache of an old version that is marked so becomes one of today's with its tables (measured with the corpus).
            if (PivotMarkup.Flag(Root, "upgradeOnRefresh", false))
            {
                Root.SetAttributeValue("upgradeOnRefresh", null);
                Root.SetAttributeValue("createdVersion", "8");
                foreach (var table in PivotTables)
                    table.Upgrade();
            }
            var map = Renew(source?.Invoke() ?? PivotSource.Read(this), forget);
            foreach (var table in PivotTables)
                table.Follow(map, listing: forget);
        });
    }

    /// <summary>Makes the cache's fields and records of what the source holds, and says where the fields and items went.</summary>
    internal PivotRemap Renew(PivotSource source, bool forget = false)
    {
        var main = Main;
        var old = Fields.ToList();
        var columns = source.Names.Length;
        var date1904 = Workbook.Date1904;
        var keepLost = forget ? 0 : MissingItemsLimit ?? int.MaxValue;
        // Only fields that a table has on an axis, or shows values relative to, keep their values as items, and only on an
        // axis do they keep those the source lost (measured: p098, p119, p138 and the corpus's refreshed tables).
        var (listed, onAxis) = (new HashSet<int>(), new HashSet<int>());
        foreach (var table in PivotTables)
        {
            var definition = table.Definition;
            for (var f = 0; f < definition.Fields.Count; f++)
            {
                if (definition.Fields[f].Axis != PivotAxis.None)
                    onAxis.Add(f);
            }
            foreach (var data in definition.DataFields)
            {
                if (data.ShowAs != PivotShowAs.Normal && data.BaseField >= 0)
                    listed.Add(data.BaseField);
            }
            // The fields of slicers and timelines are as those on an axis, wherever they are.
            onAxis.UnionWith(Slicers.SlicerSync.Fields(table, timelines: false));
            onAxis.UnionWith(Slicers.SlicerSync.Fields(table, timelines: true));
        }
        listed.UnionWith(onAxis);
        var fieldMap = new int[old.Count];
        Array.Fill(fieldMap, -1);
        var from = new int[columns];
        for (var c = 0; c < columns; c++)
        {
            from[c] = old.FindIndex(f => f.IsDatabaseField && fieldMap[f.Index] < 0 && string.Equals(f.Name, source.Names[c], StringComparison.OrdinalIgnoreCase));
            if (from[c] >= 0)
                fieldMap[from[c]] = c;
        }
        // Calculated fields stay, and the groups of fields the source still has.
        var derived = old.Where(f => !f.IsDatabaseField && (f.IsCalculated || f.Group is { } group && Base(old, group.BaseField) is >= 0 and var b && fieldMap[b] >= 0)).ToList();
        for (var i = 0; i < derived.Count; i++)
            fieldMap[derived[i].Index] = columns + i;

        var total = columns + derived.Count;
        var elements = new XElement[total];
        var items = new int[]?[total];
        var values = new PivotValue[]?[total];
        var itemMap = new int[]?[old.Count];
        for (var c = 0; c < columns; c++)
        {
            var before = from[c] >= 0 ? old[from[c]] : null;
            var element = before != null ? new XElement(before.Element) : new XElement(main + "cacheField");
            element.SetAttributeValue("name", PivotMarkup.Encode(source.Names[c]));
            element.SetAttributeValue("numFmtId", PivotMarkup.Text(source.Formats[c]));
            var column = source.Values[c];
            var shares = source.Shared || before != null && (listed.Contains(before.Index) || before.Group != null);
            List<SharedItem>? shared = null;
            if (shares)
            {
                var (made, index) = PivotItems.Share(column);
                items[c] = index;
                shared = [.. made.Select(v => new SharedItem(v))];
            }
            if (shares && before != null)
            {
                var made = shared!.Select(s => s.Value).ToList();
                var places = new Dictionary<PivotValue, int>(PivotValueComparer.Instance);
                for (var i = 0; i < made.Count; i++)
                    places[made[i]] = i;
                var map = itemMap[before.Index] = new int[before.Items.Count];
                var calculated = (before.SharedItems?.Elements() ?? []).Take(map.Length).Select((e, i) => (e, i)).Where(x => PivotMarkup.Flag(x.e, "f", false)).Select(x => x.i).ToList();
                var counted = calculated.ToHashSet();
                // A field with calculated items keeps all it ever had, for they may count them (measured: make p13, "another
                // source, a calculated item"), unless the cache is told to keep none ("no items kept, but for a calculated one").
                var (lost, keep) = (0, calculated.Count > 0 && (forget || keepLost > 0) ? int.MaxValue : keepLost);
                for (var i = 0; i < map.Length; i++)
                {
                    if (counted.Contains(i))
                        continue;
                    if (places.TryGetValue(before.Items[i], out var place) || Later(before.Items[i]) is { } later && places.TryGetValue(later, out place))
                        map[i] = place;
                    // Dates the source lost Excel forgets at once, whatever the cache's limit (p189 and the corpus).
                    else if (lost < keep && onAxis.Contains(before.Index) && before.Items[i].Kind != PivotValueKind.Date)
                    {
                        lost++;
                        map[i] = places[before.Items[i]] = shared!.Count;
                        shared.Add(new SharedItem(before.Items[i], Lost: true));
                    }
                    else
                        map[i] = -1;
                }
                foreach (var i in calculated)
                {
                    map[i] = shared!.Count;
                    shared.Add(new SharedItem(before.Items[i], Calculated: true));
                }
                if (calculated.Count > 0 && Enumerable.Range(0, map.Length).Where(i => map[i] < 0 && before.Items[i].Kind == PivotValueKind.Text).ToList() is { Count: > 0 } gone)
                    Forget(before.Name, [.. gone.Select(i => before.Items[i].Text)]);
            }
            if (!shares)
            {
                items[c] = new int[source.Count];
                Array.Fill(items[c]!, -1);
                values[c] = column;
            }
            PivotMarkup.Replace(element, "sharedItems", PivotItems.Markup(main, column, shared, date1904), PivotMarkup.CacheFieldOrder);
            elements[c] = element;
        }
        for (var i = 0; i < derived.Count; i++)
            elements[columns + i] = new XElement(derived[i].Element);
        // The groups follow their base fields: their bounds, the groups themselves, and which group each item is in.
        for (var f = 0; f < total; f++)
        {
            if (elements[f].Element(main + "fieldGroup") is not { } group)
                continue;
            var before = f < columns ? old[from[f]] : derived[f - columns];
            if (PivotMarkup.Int(group, "par") is { } parent)
                group.SetAttributeValue("par", (uint)parent < (uint)fieldMap.Length && fieldMap[parent] >= 0 ? PivotMarkup.Text(fieldMap[parent]) : null);
            if (PivotMarkup.Int(group, "base") is not { } grouped)
                continue;
            var baseOld = Base(old, grouped);
            var baseNow = baseOld >= 0 ? fieldMap[baseOld] : f;
            group.SetAttributeValue("base", PivotMarkup.Text(baseNow));
            if (baseNow < 0 || baseNow >= columns)
                continue;
            if (group.Element(main + "rangePr") != null)
            {
                var groupsBefore = before.TableItems;
                PivotGroups.Renew(group, source.Values[baseNow], Workbook, own: baseNow == f);
                itemMap[before.Index] = SameGroups(before.Group!, groupsBefore, PivotCacheField.ReadItems(group.Element(main + "groupItems"), date1904));
            }
            else if (group.Element(main + "discretePr") is { } discrete && items[baseNow] != null)
            {
                var now = PivotCacheField.ReadItems(elements[baseNow].Element(main + "sharedItems"), date1904);
                var groups = PivotCacheField.ReadItems(group.Element(main + "groupItems"), date1904);
                var member = new int[now.Count];
                Array.Fill(member, -1);
                var was = before.Group!.Discrete;
                for (var i = 0; i < was.Length && itemMap[baseOld] is { } moved && i < moved.Length; i++)
                {
                    if (moved[i] >= 0)
                        member[moved[i]] = was[i];
                }
                // An item new in the source is a group of its own, behind the others.
                for (var i = 0; i < member.Length; i++)
                {
                    if (member[i] >= 0)
                        continue;
                    member[i] = groups.Count;
                    groups.Add(now[i]);
                }
                PivotGroups.Discrete(group, member, groups, date1904);
            }
        }
        if (Root.Element(main + "calculatedItems") is { } formulas)
        {
            foreach (var formula in formulas.Elements().ToList())
            {
                if (!formula.Descendants(main + "pivotArea").All(area => PivotTable.FollowArea(area,
                    f => (uint)f < (uint)fieldMap.Length ? fieldMap[f] : -1, (f, i) => (uint)f < (uint)itemMap.Length ? itemMap[f] is not { } map ? i : (uint)i < (uint)map.Length ? map[i] : -1 : -1, d => d)))
                    formula.Remove();
            }
            formulas.SetAttributeValue("count", formulas.Elements().Count());
            if (!formulas.HasElements)
                formulas.Remove();
        }
        PutFields(elements);
        SetRecords(PivotRecords.Make(source.Count, items, values));
        // Versions that do not know the records of entities and pictures (richInfo) are to read the source themselves.
        Root.SetAttributeValue("invalid", RecordsPart != null && Root.Attribute(XName.Get("id", RelationshipsNamespace)) == null ? "1" : null);
        // Who refreshed it last the file no longer knows.
        Root.SetAttributeValue("refreshedBy", null);
        Root.SetAttributeValue("refreshedDate", PivotMarkup.Text(DateSerial.FromDateTime(Workbook.Clock?.Invoke() ?? DateTime.Now, false)));
        Root.SetAttributeValue("refreshedVersion", "8");
        Root.SetAttributeValue("recordCount", PivotMarkup.Text(source.Count));
        Write();
        return new PivotRemap { Fields = fieldMap, Items = itemMap };
    }

    /// <summary>Puts an error where the formulas of calculated items count items that are gone, as Excel does.</summary>
    void Forget(string field, HashSet<string> items)
    {
        foreach (var element in Root.Element(Main + "calculatedItems")?.Elements(Main + "calculatedItem") ?? [])
        {
            if (PivotMarkup.Decode((string?)element.Attribute("formula")) is not { } formula)
                continue;
            var left = PivotFormula.Items(formula, (of, name) =>
                (of == null || of.Equals(field, StringComparison.OrdinalIgnoreCase)) && items.Contains(name) ? "#NAME?"
                : of == null ? PivotFormula.Quoted(name) : PivotFormula.Quoted(of) + "[" + PivotFormula.Quoted(name) + "]");
            if (left != null)
                element.SetAttributeValue("formula", PivotMarkup.Encode(left));
        }
    }

    /// <summary>A date a second later: other programs cut off the part of a second that Excel rounds, and Excel knows such dates again.</summary>
    static PivotValue? Later(PivotValue value) => value.Kind == PivotValueKind.Date ? PivotValue.FromDate(value.Number + 1.0 / 86400) : null;

    /// <summary>The field of the source a grouping comes down to, through groups of groups; -1 for none.</summary>
    static int Base(List<PivotCacheField> fields, int index)
    {
        for (var steps = 0; steps < fields.Count; steps++)
        {
            if ((uint)index >= (uint)fields.Count)
                return -1;
            if (fields[index].IsDatabaseField || fields[index].Group is not { } group || group.BaseField == index)
                return index;
            index = group.BaseField;
        }
        return -1;
    }

    /// <summary>
    /// Where each group is among the groups worked out anew, -1 for one that is gone: months, quarters and the like by their
    /// places, whatever language names them, years and ranges by their names (measured with the corpus's groups).
    /// </summary>
    static int[] SameGroups(PivotGroup group, IReadOnlyList<PivotValue> before, List<PivotValue> now)
    {
        if (before.Count == now.Count && group.By is not (PivotGroupBy.Range or PivotGroupBy.Years or PivotGroupBy.Items) && group.Interval <= 1)
            return [.. Enumerable.Range(0, before.Count)];
        var places = new Dictionary<PivotValue, int>(PivotValueComparer.Instance);
        for (var i = 0; i < now.Count; i++)
            places.TryAdd(now[i], i);
        return [.. before.Select(b => places.GetValueOrDefault(b, -1))];
    }

    /// <summary>Puts other fields in place of the definition's.</summary>
    void PutFields(IEnumerable<XElement> elements)
    {
        var list = PivotMarkup.Child(Root, "cacheFields", PivotMarkup.CacheOrder);
        var all = elements.ToList();
        list.RemoveNodes();
        list.Add(all);
        list.SetAttributeValue("count", all.Count);
        FieldsChanged();
    }

    /// <summary>Has a field's records share its values as items, as tables need them that list them.</summary>
    internal void Share(int index)
    {
        var field = Fields[index];
        var count = Records.Count;
        if (field.Shares || field.Group is { Items.Count: > 0 } && !field.IsDatabaseField || !Records.Holds(index))
            return;
        var column = new PivotValue[count];
        for (var r = 0; r < count; r++)
            column[r] = Records.Value(r, index, field.Items);
        var (items, places) = PivotItems.Share(column);
        PivotMarkup.Replace(field.Element, "sharedItems", PivotItems.Markup(Main, column, [.. items.Select(i => new SharedItem(i))], Workbook.Date1904), PivotMarkup.CacheFieldOrder);
        field.ItemsChanged();
        SetRecords(Records.With(index, places));
        Write();
    }

    /// <summary>Adds fields that are not of the source behind the others; the map its tables follow.</summary>
    internal PivotRemap AddFields(params XElement[] added)
    {
        var map = PivotRemap.Same(Fields.Count);
        var list = Root.Element(Main + "cacheFields")!;
        list.Add(added);
        list.SetAttributeValue("count", list.Elements().Count());
        FieldsChanged();
        SetRecords(Records.With(Fields.Count));
        Write();
        return map;
    }

    /// <summary>Takes fields away that are not of the source; the map its tables follow.</summary>
    internal PivotRemap RemoveFields(HashSet<int> gone)
    {
        var old = Fields;
        var map = new int[old.Count];
        var next = 0;
        for (var f = 0; f < map.Length; f++)
            map[f] = gone.Contains(f) ? -1 : next++;
        var elements = old.Where(f => !gone.Contains(f.Index)).Select(f => f.Element).ToList();
        foreach (var group in elements.Select(e => e.Element(Main + "fieldGroup")).OfType<XElement>().ToList())
        {
            foreach (var name in new[] { "par", "base" })
            {
                if (PivotMarkup.Int(group, name) is { } index)
                    group.SetAttributeValue(name, (uint)index < (uint)map.Length && map[index] >= 0 ? PivotMarkup.Text(map[index]) : null);
            }
            if (!group.HasElements && group.Attribute("par") == null)
                group.Remove();
        }
        var records = Records;
        PutFields(elements);
        SetRecords(records.Without(gone));
        Write();
        return new PivotRemap { Fields = map, Items = new int[]?[map.Length] };
    }

    // ----------------------------------------------------------------------------------------------------------
    // Calculated items

    XElement? FormulaOf(int field, int item) => Root.Element(Main + "calculatedItems")?.Elements(Main + "calculatedItem").FirstOrDefault(f =>
        f.Descendants(Main + "reference").FirstOrDefault() is { } reference && PivotMarkup.Int(reference, "field") == field
        && reference.Elements(Main + "x").FirstOrDefault() is { } x && (PivotMarkup.Int(x, "v") ?? 0) == item);

    /// <summary>The formula of a calculated item.</summary>
    internal string? ItemFormula(int field, int item) => PivotMarkup.Decode((string?)FormulaOf(field, item)?.Attribute("formula"));

    /// <summary>Gives a calculated item another formula.</summary>
    internal void SetItemFormula(int field, int item, string formula)
    {
        FormulaOf(field, item)!.SetAttributeValue("formula", PivotMarkup.Encode(formula));
        Write();
    }

    /// <summary>Puts the formula of a calculated item at another place in the order they are solved in, counted from 1.</summary>
    internal void MoveItemFormula(int field, int item, int place)
    {
        var formula = FormulaOf(field, item)!;
        var list = formula.Parent!;
        formula.Remove();
        var others = list.Elements(Main + "calculatedItem").ToList();
        if (place > others.Count)
            list.Add(formula);
        else
            others[place - 1].AddBeforeSelf(formula);
        Write();
    }

    /// <summary>The calculated items of all fields, in the order they are solved in: the field and the item by their places, and the formula.</summary>
    internal IEnumerable<(int Field, int Item, string Formula)> CalculatedItems =>
        from formula in Root.Element(Main + "calculatedItems")?.Elements(Main + "calculatedItem") ?? []
        let reference = formula.Descendants(Main + "reference").FirstOrDefault()
        let item = reference?.Element(Main + "x")
        where item != null
        select (PivotMarkup.Int(reference, "field") ?? 0, PivotMarkup.Int(item, "v") ?? 0, PivotMarkup.Decode((string?)formula.Attribute("formula")) ?? "");

    /// <summary>Where the fields of this cache and their items are in another one: fields by their names, items by their values.</summary>
    internal PivotRemap To(PivotCache other)
    {
        var (fields, others) = (Fields, other.Fields);
        var map = new PivotRemap { Fields = new int[fields.Count], Items = new int[]?[fields.Count] };
        for (var f = 0; f < fields.Count; f++)
        {
            var there = others.FirstOrDefault(o => string.Equals(o.Name, fields[f].Name, StringComparison.OrdinalIgnoreCase));
            map.Fields[f] = there?.Index ?? -1;
            if (there == null)
                continue;
            var places = new Dictionary<PivotValue, int>(PivotValueComparer.Instance);
            var items = there.TableItems;
            for (var i = 0; i < items.Count; i++)
                places.TryAdd(items[i], i);
            map.Items[f] = [.. fields[f].TableItems.Select(i => places.GetValueOrDefault(i, -1))];
        }
        return map;
    }

    /// <summary>Adds a calculated item behind a field's shared items, with its formula.</summary>
    internal void AddCalculatedItem(int field, string name, string formula)
    {
        var list = Fields[field].SharedItems!;
        var item = PivotItems.Item(Main, PivotValue.FromText(name), Workbook.Date1904);
        item.SetAttributeValue("f", "1");
        list.Add(item);
        var place = list.Elements().Count() - 1;
        list.SetAttributeValue("count", place + 1);
        var formulas = PivotMarkup.Child(Root, "calculatedItems", PivotMarkup.CacheOrder);
        formulas.Add(new XElement(Main + "calculatedItem", new XAttribute("formula", PivotMarkup.Encode(formula)),
            new XElement(Main + "pivotArea", new XAttribute("cacheIndex", "1"), new XAttribute("outline", "0"), new XAttribute("fieldPosition", "0"),
                new XElement(Main + "references", new XAttribute("count", "1"), new XElement(Main + "reference", new XAttribute("field", field), new XAttribute("count", "1"),
                    new XElement(Main + "x", new XAttribute("v", place)))))));
        formulas.SetAttributeValue("count", formulas.Elements().Count());
        Fields[field].ItemsChanged();
        Write();
    }

    /// <summary>Takes a calculated item away; the map its tables follow.</summary>
    internal PivotRemap RemoveCalculatedItem(int field, int item)
    {
        FormulaOf(field, item)?.Remove();
        var list = Fields[field].SharedItems!;
        var count = list.Elements().Count();
        list.Elements().ElementAt(item).Remove();
        list.SetAttributeValue("count", count - 1);
        int Now(int old) => old < item ? old : old == item ? -1 : old - 1;
        if (Root.Element(Main + "calculatedItems") is { } formulas)
        {
            foreach (var area in formulas.Descendants(Main + "pivotArea"))
                PivotTable.FollowArea(area, f => f, (f, i) => f == field ? Now(i) : i, d => d);
            formulas.SetAttributeValue("count", formulas.Elements().Count());
            if (!formulas.HasElements)
                formulas.Remove();
        }
        Fields[field].ItemsChanged();
        // The records name the items behind it by their places, too.
        SetRecords(Records.Renamed(field, Now));
        Write();
        var map = PivotRemap.Same(Fields.Count);
        map.Items[field] = [.. Enumerable.Range(0, count).Select(Now)];
        return map;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Keeping what a change that fails puts back

    /// <summary>What the parts of the cache hold, for a change that may have to be taken back.</summary>
    internal (byte[] Definition, string? RecordsPart, byte[]? Bytes, PivotRecords? Records) Keep()
    {
        var part = RecordsPart;
        return (Package.ReadBytes(Part, keep: true), part, part == null ? null : Package.ReadBytes(part, keep: true), records);
    }

    internal void Restore((byte[] Definition, string? RecordsPart, byte[]? Bytes, PivotRecords? Records) kept)
    {
        Package.Replace(Part, kept.Definition);
        if (kept.RecordsPart != null)
            Package.Replace(kept.RecordsPart, kept.Bytes!);
        (document, fields, read) = (null, null, null);
        (records, recordsRead) = (kept.Records, kept.Records != null && kept.RecordsPart != null ? kept.Bytes : null);
    }
}
