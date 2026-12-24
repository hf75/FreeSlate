using System.Xml.Linq;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Brings pivot tables on the data model and their caches in step with the model before they are laid out: the model is asked for what each table
/// shows, and what the cache and the tables say of it, the members with their names, the levels that show, the lists of hierarchies, is written anew
/// (measured: tests/corpus/xlsx/questions/make/41-model-pivots.txt).
/// </summary>
static class ModelRenewal
{
    /// <summary>Renews the caches of tables that are on the data model, with all tables that share them.</summary>
    public static void Run(IReadOnlyList<PivotTable> tables)
    {
        List<PivotCache>? caches = null;
        foreach (var table in tables)
        {
            if (table.CacheOrNull is { IsOnModel: true } cache && caches?.Contains(cache) != true)
                (caches ??= []).Add(cache);
        }
        foreach (var cache in caches ?? [])
            Renew(cache);
    }

    /// <summary>Adds the fields of a hierarchy or a measure to a cache and its tables where they have none yet; part of a change.</summary>
    /// <returns>The place of each of its levels, or of the measure.</returns>
    public static int[] Join(PivotCache cache, ModelEntry entry)
    {
        var (main, tables) = (cache.Main, cache.PivotTables);
        var places = new int[Math.Max(entry.Depth, 1)];
        for (var level = 1; level <= places.Length; level++)
        {
            var name = entry.Field(level);
            var known = cache.Fields.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));
            if (known == null)
            {
                var list = PivotMarkup.Child(cache.Root, "cacheFields", PivotMarkup.CacheOrder);
                list.Add(new XElement(main + "cacheField", new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("caption", PivotMarkup.Encode(entry.FieldCaption(level))), new XAttribute("numFmtId", "0")));
                list.SetAttributeValue("count", list.Elements().Count());
                cache.FieldsChanged();
                known = cache.Fields[^1];
                foreach (var table in tables)
                {
                    var fields = PivotMarkup.Child(table.Root, "pivotFields", PivotMarkup.TableOrder);
                    fields.Add(table.NewField(known));
                    fields.SetAttributeValue("count", fields.Elements().Count());
                    table.Changed();
                }
            }
            places[level - 1] = known.Index;
        }
        return places;
    }

    static void Renew(PivotCache cache)
    {
        var book = cache.Workbook;
        if (!book.HasModel)
            throw new InvalidOperationException("The workbook has no data model that the PivotTable report could show.");
        book.SettleModel();
        var fields = ModelFields.Of(cache);
        var tables = cache.PivotTables;
        var answers = tables.Select(t => new ModelAnswers(t, ModelView.Read(t, fields))).ToList();
        foreach (var answer in answers)
            answer.Check();

        // What tables show has fields in the cache: those there in their order, new ones behind them, each hierarchy with all its levels.
        var used = answers.SelectMany(a => a.View.Rows.Concat(a.View.Columns).Concat(a.View.Pages).Select(p => p.Entry).OfType<ModelEntry>().Concat(a.View.Data).Concat(a.View.Filters.Select(f => f.Entry))
            .Concat(a.View.Sliced.Where(p => p.Chosen.Count > 0).Select(p => p.Entry!))).ToHashSet();
        var old = cache.Fields.ToList();
        var made = new List<(string Name, ModelEntry Entry, int Level)>();
        foreach (var field in old)
        {
            if (fields.Find(field.Name) is { } of && used.Contains(of.Entry) && !made.Exists(m => m.Entry == of.Entry && m.Level == of.Level))
                made.Add((of.Entry.Field(of.Level), of.Entry, of.Level));
        }
        foreach (var entry in used)
        {
            for (var level = 1; level <= Math.Max(entry.Depth, 1); level++)
            {
                if (!made.Exists(m => m.Entry == entry && m.Level == level))
                    made.Add((entry.Field(level), entry, level));
            }
        }

        // The members that show, in the order they come in.
        var members = made.Select(_ => new List<MdxMember>()).ToArray();
        var seen = made.Select(_ => new HashSet<string>(StringComparer.Ordinal)).ToArray();
        var places = made.Select((m, i) => (m, i)).ToDictionary(x => (x.m.Entry, x.m.Level), x => x.i);
        foreach (var answer in answers)
        {
            Collect(answer.Rows);
            Collect(answer.Columns);
        }

        var before = old.Select(ModelView.Names).ToList();
        for (var i = 0; i < made.Count; i++)
        {
            // The items of a column inside one whose items are all closed stay listed, though none of them shows (measured: "items closed altogether").
            var (name, entry, level) = made[i];
            if (members[i].Count > 0 || entry.IsMeasure || entry.IsMade || !answers.Exists(a => a.View.Rows.Concat(a.View.Columns).Any(p => p.Entry == entry)))
                continue;
            if (old.FindIndex(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var from && before[from].Length > 0)
            {
                var all = PivotTable.Members(book, entry, level).ToDictionary(m => m.UniqueName, StringComparer.Ordinal);
                members[i].AddRange(before[from].Where(all.ContainsKey).Select(n => all[n]));
            }
        }
        WriteCache(cache, fields, made, members);
        for (var t = 0; t < tables.Count; t++)
        {
            WriteTable(tables[t], answers[t].View, answers[t], fields, made, members, old, before);
            answers[t].Renumbered();
            tables[t].Answered(answers[t]);
        }

        void Collect(ModelAnswers.Item item)
        {
            foreach (var child in item.Shown)
            {
                if (places.TryGetValue((child.Entry!, child.Level), out var place) && seen[place].Add(child.Member!.UniqueName))
                    members[place].Add(child.Member);
                Collect(child);
            }
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // The cache

    static void WriteCache(PivotCache cache, ModelFields fields, List<(string Name, ModelEntry Entry, int Level)> made, List<MdxMember>[] members)
    {
        var (main, root, date1904) = (cache.Main, cache.Root, cache.Workbook.Date1904);
        var list = new XElement(main + "cacheFields", new XAttribute("count", made.Count));
        var used = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < made.Count; i++)
        {
            var (name, entry, level) = made[i];
            if (!used.TryGetValue(entry.Unique, out var places))
                used[entry.Unique] = places = [];
            places.Add(i);
            var field = new XElement(main + "cacheField", new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("caption", PivotMarkup.Encode(entry.FieldCaption(level))),
                new XAttribute("numFmtId", "0"), fields.Place(entry.Unique) is not 0 and var hierarchy ? new XAttribute("hierarchy", hierarchy) : null,
                entry.IsMeasure ? new XAttribute("level", 32767) : entry.Set == null ? new XAttribute("level", level) : level > 1 ? new XAttribute("level", level - 1) : null);
            if (!entry.IsMeasure)
            {
                if (members[i].Count == 0)
                    field.Add(new XElement(main + "sharedItems", new XAttribute("containsSemiMixedTypes", "0"), new XAttribute("containsNonDate", "0"), new XAttribute("containsString", "0")));
                else
                {
                    var values = members[i].Select(m => Item(m, date1904)).ToList();
                    field.Add(PivotItems.Markup(main, values, [.. values.Select(v => new SharedItem(v))], date1904));
                    field.Add(ModelView.Named(main, members[i].Select(m => m.UniqueName)));
                }
            }
            list.Add(field);
        }
        PivotMarkup.Replace(root, "cacheFields", list, PivotMarkup.CacheOrder);
        fields.Write(root, used);
        cache.Write();
        cache.FieldsChanged();
    }

    /// <summary>A member as an item of a cache: its value, a blank as a missing one.</summary>
    internal static PivotValue Item(MdxMember member, bool date1904) => member.Value.Kind switch
    {
        0 => member.Caption.Length > 0 ? PivotValue.FromText(member.Caption) : PivotValue.Missing,
        ModelValue.TextKind => PivotValue.FromText(member.Value.Text),
        ModelValue.LogicalKind => PivotValue.FromLogical(member.Value.Logical),
        ModelValue.DateKind => PivotValue.FromDate(member.Value.Number - (date1904 ? 1462 : 0)),
        ModelValue.BinaryKind => PivotValue.Missing,
        _ => PivotValue.FromNumber(member.Value.Number),
    };

    // ------------------------------------------------------------------------------------------------------------
    // A table

    static void WriteTable(PivotTable table, ModelView view, ModelAnswers answers, ModelFields fields, List<(string Name, ModelEntry Entry, int Level)> made, List<MdxMember>[] members,
        List<PivotCacheField> old, List<string[]> before)
    {
        var (main, root, definition, cacheFields) = (table.Main, table.Root, view.Definition, table.Cache.Fields);
        var from = made.Select(m => old.FindIndex(f => string.Equals(f.Name, m.Name, StringComparison.OrdinalIgnoreCase))).ToArray();
        var now = new int[old.Count];
        Array.Fill(now, -1);
        var moved = new int[old.Count][];
        var elements = new XElement[made.Count];
        for (var i = 0; i < made.Count; i++)
        {
            var (_, entry, level) = made[i];
            var known = from[i] >= 0 && from[i] < definition.Fields.Count ? definition.Fields[from[i]] : null;
            var element = elements[i] = known != null ? new XElement(known.Element!) : table.NewField(cacheFields[i]);
            if (known != null)
                now[from[i]] = i;
            void Set(string name, string? value) => element.SetAttributeValue(name, value);
            if (entry.IsMeasure)
            {
                element.RemoveNodes();
                Set("axis", null);
                Set("dataField", view.Data.Contains(entry) ? "1" : null);
                continue;
            }
            var part = view.Rows.Concat(view.Columns).Concat(view.Pages).FirstOrDefault(p => p.Entry == entry);
            var (onRows, onColumns) = (view.Rows.Contains(part!), view.Columns.Contains(part!));
            Set("axis", part == null ? null : onRows ? "axisRow" : onColumns ? "axisCol" : "axisPage");
            if (level == 1)
                Set("allDrilled", "1");
            Set("showAll", "0");
            Set("dataSourceSort", "1");
            // A column whose items are all closed says so by leaving this out (measured: "items closed altogether").
            if (known?.Element!.Attribute("dataSourceSort") == null)
                Set("defaultAttributeDrillState", entry.IsMade ? null : "1");
            Set("includeNewItemsInFilter", part is { Except: true } ? "1" : null);
            var items = known != null ? known.Items : [];
            var list = part == null && !view.Filters.Exists(f => f.Entry == entry) ? null : new XElement(main + "items");
            if (onRows || onColumns)
            {
                var captions = new Dictionary<string, XElement>(StringComparer.Ordinal);
                foreach (var item in items)
                {
                    if (item.Type == "data" && (uint)item.Index < (uint)before[from[i]].Length)
                        captions.TryAdd(before[from[i]][item.Index], item.Element!);
                }
                foreach (var x in Order(table, element, entry, level, members[i]))
                {
                    var member = members[i][x];
                    var item = new XElement(main + "item");
                    if (captions.TryGetValue(member.UniqueName, out var was))
                        item.SetAttributeValue("n", (string?)was.Attribute("n"));
                    if (part!.Chosen.Count > 0 && !part.Except && part.Chosen.Contains(member.UniqueName))
                        item.SetAttributeValue("s", "1");
                    // In a set every member that has others below it is marked so, also one of the last level shown (measured: make 57, "a set of members of a lower level").
                    if (member.Children > 0 && (entry.Set != null ? entry.Set.Hierarchies[level - 1].IsMade : entry.IsMade && level < entry.Depth))
                        item.SetAttributeValue("c", "1");
                    item.SetAttributeValue("x", PivotMarkup.Text(x));
                    if (entry.IsMade && level <= part.Open.Length && !part.Opened(level) && part.Open[level - 1].Contains(member.UniqueName))
                        item.SetAttributeValue("d", "1");
                    if (!entry.IsMade && (part.ClosedAtFirst ? !part.Open[0].Contains(member.UniqueName) : part.Closed[0].Contains(member.UniqueName)))
                        item.SetAttributeValue("e", "0");
                    list!.Add(item);
                }
            }
            PivotMarkup.Replace(element, "items", list, PivotMarkup.FieldOrder);
            PivotTable.SubtotalItems(element);
            if (known == null)
                continue;
            // Where the items of the field went.
            var written = list?.Elements().ToList() ?? [];
            var byName = new Dictionary<string, int>(StringComparer.Ordinal);
            for (var p = 0; p < written.Count; p++)
            {
                if (PivotMarkup.Int(written[p], "x") is { } x)
                    byName.TryAdd(members[i][x].UniqueName, p);
            }
            moved[from[i]] = [.. items.Select(item => item.Type == "data" ? (uint)item.Index < (uint)before[from[i]].Length ? byName.GetValueOrDefault(before[from[i]][item.Index], -1) : -1
                : written.FindIndex(w => (string?)w.Attribute("t") == item.Type))];
        }
        // A period that moves with the day notes its bounds, as they were when it was asked last (measured: val="46357" maxVal="46388" of this month).
        foreach (var filter in view.Filters.Where(f => f.Definition.Criteria!.Name.LocalName == "dynamicFilter"))
        {
            if (FilterColumns.DynamicKind(filter.Definition.Type) is { } period and < DynamicFilter.Quarter1)
            {
                var (from1, to1) = FilterColumns.Period(table.Workbook, period);
                filter.Definition.Criteria!.SetAttributeValue("val", PivotMarkup.Text(from1));
                filter.Definition.Criteria.SetAttributeValue("maxVal", PivotMarkup.Text(to1));
            }
        }
        // The filters of what the table no longer shows go.
        foreach (var filter in root.Element(main + "filters")?.Elements(main + "filter").ToList() ?? [])
        {
            if (!view.Filters.Exists(f => f.Definition.Element == filter))
                filter.Remove();
        }
        var asked = view.Filters.Where(f => f.Measure != null && f.Definition.Element!.Parent != null).Select(f => (Element: f.Definition.Element!, Place: fields.Place(f.Measure!.Unique))).ToList();
        foreach (var (element, _) in asked)
            element.SetAttributeValue("iMeasureFld", null);

        PivotMarkup.Replace(root, "pivotFields", elements.Length == 0 ? null : new XElement(main + "pivotFields", new XAttribute("count", elements.Length), elements), PivotMarkup.TableOrder);
        table.Changed();
        table.Renumber(f => (uint)f < (uint)now.Length ? now[f] : -1, (f, p) => (uint)f >= (uint)moved.Length || moved[f] == null ? p : (uint)p < (uint)moved[f].Length ? moved[f][p] : -1);
        foreach (var (element, place) in asked)
        {
            element.SetAttributeValue("evalOrder", null);
            element.SetAttributeValue("iMeasureHier", PivotMarkup.Text(place));
        }
        if (root.Element(main + "filters") is { } filters)
        {
            var sorted = filters.Elements().OrderBy(f => PivotMarkup.Int(f, "fld")).ThenBy(f => PivotMarkup.Int(f, "id")).ToList();
            filters.ReplaceNodes(sorted);
            filters.SetAttributeValue("count", sorted.Count);
            if (sorted.Count == 0)
                filters.Remove();
            foreach (var field in root.Element(main + "pivotFields")!.Elements().Select((e, i) => (e, i)))
                field.e.SetAttributeValue("measureFilter", sorted.Exists(f => PivotMarkup.Int(f, "fld") == field.i && f.Attribute("iMeasureHier") != null) ? "1" : null);
        }
        Axis("rowFields", "rowHierarchiesUsage", "rowHierarchyUsage", view.Rows, answers.Rows);
        Axis("colFields", "colHierarchiesUsage", "colHierarchyUsage", view.Columns, answers.Columns);
        PivotMarkup.Replace(root, "pageFields", view.Pages.Count == 0 ? null : new XElement(main + "pageFields", new XAttribute("count", view.Pages.Count), view.Pages.Select(p => new XElement(main + "pageField",
            new XAttribute("fld", Place(p.Entry!, 1)), new XAttribute("hier", fields.Place(p.Entry!.Unique)), new XAttribute("name", PivotMarkup.Encode((p.Several ? p.Alone : p.Page) ?? p.Entry.All)),
            new XAttribute("cap", PivotMarkup.Encode((p.Several && p.Alone == null ? null : p.Shown(table.Workbook)) ?? "All"))))), PivotMarkup.TableOrder);
        Hierarchies();
        table.Changed();
        table.Write();

        int Place(ModelEntry entry, int level) => made.FindIndex(m => m.Entry == entry && m.Level == level);

        // The levels that show, and which hierarchies they are of.
        void Axis(string name, string usage, string one, List<ModelView.Part> parts, ModelAnswers.Item items)
        {
            var (list, hierarchies) = (new XElement(main + name), new XElement(main + usage));
            foreach (var part in parts)
            {
                if (part.Entry == null)
                {
                    if (view.Data.Count < 2)
                        continue;
                    list.Add(new XElement(main + "field", new XAttribute("x", "-2")));
                    hierarchies.Add(new XElement(main + one, new XAttribute("hierarchyUsage", "-2")));
                    continue;
                }
                for (var level = 1; level <= Math.Max(Deepest(items, part.Entry), 1); level++)
                    list.Add(new XElement(main + "field", new XAttribute("x", Place(part.Entry, level))));
                hierarchies.Add(new XElement(main + one, new XAttribute("hierarchyUsage", fields.Place(part.Entry.Unique))));
            }
            foreach (var (element, order) in new[] { (list, name), (hierarchies, usage) })
            {
                element.SetAttributeValue("count", element.Elements().Count());
                PivotMarkup.Replace(root, order, element.HasElements ? element : null, PivotMarkup.TableOrder);
            }
        }

        static int Deepest(ModelAnswers.Item item, ModelEntry entry)
        {
            var deepest = item.Entry == entry ? item.Level : 0;
            foreach (var child in item.Shown)
                deepest = Math.Max(deepest, Deepest(child, entry));
            return deepest;
        }

        // What the table says of each hierarchy of the model.
        void Hierarchies()
        {
            var list = new XElement(main + "pivotHierarchies", new XAttribute("count", fields.Entries.Count));
            foreach (var entry in fields.Entries)
            {
                var element = view.Hierarchies.TryGetValue(entry.Unique, out var known) ? new XElement(known) : new XElement(main + "pivotHierarchy");
                var drag = entry.IsMeasure && entry.Measure is not { Implicit: true } ? "0" : null;
                foreach (var side in new[] { "dragToRow", "dragToCol", "dragToPage" })
                    element.SetAttributeValue(side, drag);
                element.SetAttributeValue("dragToData", entry.IsMade ? null : "1");
                var part = view.Rows.Concat(view.Columns).Concat(view.Pages).Concat(view.Sliced).FirstOrDefault(p => p.Entry == entry);
                element.Element(main + "members")?.Remove();
                element.Elements(main + "members").Remove();
                element.SetAttributeValue("includeNewItemsInFilter", part is { Except: true } ? "1" : null);
                element.SetAttributeValue("multipleItemSelectionAllowed", part is { Several: true } && view.Pages.Contains(part)
                    || part is { Chosen.Count: > 0 } && view.OfSlicers.Contains(entry.Unique, StringComparer.OrdinalIgnoreCase) ? "1" : null);
                if (part is { Chosen.Count: > 0 })
                {
                    // Those among the items of the table have a mark there and no name here, unless all have (measured: "items shown, one of them without data").
                    var marked = part.Except || view.Pages.Contains(part) || view.Sliced.Contains(part) ? null : made.Select((m, i) => (m, i)).Where(x => x.m.Entry == entry).SelectMany(x => members[x.i].Select(m => m.UniqueName)).ToHashSet(StringComparer.Ordinal);
                    if (marked == null || !part.Chosen.TrueForAll(marked.Contains))
                    {
                        foreach (var level in part.Chosen.GroupBy(n => LevelOf(entry, n)).OrderBy(g => g.Key))
                        {
                            element.AddFirst(new XElement(main + "members", new XAttribute("count", level.Count()), new XAttribute("level", level.Key),
                                level.Select(n => new XElement(main + "member", new XAttribute("name", marked?.Contains(n) == true ? "" : PivotMarkup.Encode(n))))));
                        }
                    }
                }
                if (entry.Measure is { Implicit: false } && definition.DataFields.Find(d => d.Element!.Attribute("name") != null && fields.Find(old.ElementAtOrDefault(d.Field)?.Name ?? "")?.Entry == entry) is { } data)
                    element.SetAttributeValue("caption", (string?)data.Element!.Attribute("name"));
                list.Add(element);
            }
            PivotMarkup.Replace(root, "pivotHierarchies", list, PivotMarkup.TableOrder);
        }
    }

    /// <summary>The level of a member by its name: [Dates].[Calendar].[Year].&amp;[2023].&amp;[Q1] is one of the second.</summary>
    internal static int LevelOf(ModelEntry entry, string name)
    {
        var level = 1;
        if (!entry.IsMade)
            return level;
        for (var l = 1; l <= entry.Depth; l++)
        {
            if (name.StartsWith(entry.Field(l) + ".", StringComparison.OrdinalIgnoreCase))
                level = l;
        }
        var keys = 0;
        for (var at = name.IndexOf(".&", StringComparison.Ordinal); at >= 0; at = name.IndexOf(".&", at + 2, StringComparison.Ordinal))
            keys++;
        return Math.Clamp(level + keys - 1, 1, entry.Depth);
    }

    /// <summary>
    /// The order a table lists the members of a field in: that they come in, or, where the field is sorted by its labels, the order of the model or
    /// the opposite one, a blank first in both (measured: "sorted down").
    /// </summary>
    static IEnumerable<int> Order(PivotTable table, XElement field, ModelEntry entry, int level, List<MdxMember> members)
    {
        var order = Enumerable.Range(0, members.Count);
        if (entry.Set != null || (string?)field.Attribute("sortType") is not ("ascending" or "descending") || field.Element(field.Name.Namespace + "autoSortScope") != null)
            return order;
        var all = table.Workbook.Model.EvaluateMdx($"SELECT {{{entry.Field(level)}.AllMembers}} ON COLUMNS FROM [Model] WHERE ([Measures].[__No measures defined])").Axes[0].Tuples;
        var ranks = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < all.Count; i++)
            ranks.TryAdd(all[i][0].UniqueName, i);
        var sign = (string?)field.Attribute("sortType") == "descending" ? -1 : 1;
        return order.OrderBy(x => members[x].Value.IsBlank ? 0 : 1).ThenBy(x => sign * ranks.GetValueOrDefault(members[x].UniqueName, int.MaxValue / 2)).ToList();
    }
}
