using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

// Grouping: dates by periods, numbers by steps, items by hand (measured: p016 to p018, p116 to p119, p130, p132, p140, p141).
public sealed partial class PivotField
{
    const string NoGroup = "Cannot group that selection.";

    /// <summary>
    /// Groups the dates of the field by periods: each is a field of its own ("Months (Date)"), the longest outermost, in
    /// the field's place. Tables that share the cache get the fields too, outside the field where they show it. In a table on the data
    /// model the periods are calculated columns the model gets, "Date (Month)", outside the dates, which stay.
    /// </summary>
    /// <param name="by">The periods: seconds to years, in any order.</param>
    /// <returns>The fields of the periods, the longest first.</returns>
    /// <exception cref="InvalidOperationException">The field has values that are no dates.</exception>
    public IReadOnlyList<PivotField> GroupDates(params PivotGroupBy[] by) => GroupDates(null, null, by);

    /// <summary>Groups the dates of the field by periods between two bounds; dates before and after them are groups of their own.</summary>
    /// <param name="start">The first date; null for the field's first.</param>
    /// <param name="end">The end; null for the field's last date.</param>
    /// <param name="by">The periods.</param>
    public IReadOnlyList<PivotField> GroupDates(DateTime? start, DateTime? end, params PivotGroupBy[] by)
    {
        ArgumentNullException.ThrowIfNull(by);
        if (by.Length == 0 || by.Any(b => b is PivotGroupBy.Items or PivotGroupBy.Range || !Enum.IsDefined(b)))
            throw new ArgumentException("Dates are grouped by seconds, minutes, hours, days, months, quarters and years.", nameof(by));
        if (Table.IsOnModel)
            return start == null && end == null ? GroupModelDates(by) : throw new InvalidOperationException(OnModel);
        return Group(start, end, 1, by);
    }

    /// <summary>Groups the dates of the field by a number of days, weeks with 7: "1/6/2023 - 1/12/2023".</summary>
    public PivotField GroupDays(int days, DateTime? start = null, DateTime? end = null)
    {
        if (days is < 1 or > 32_767)
            throw new ArgumentOutOfRangeException(nameof(days), days, "Dates are grouped by 1 to 32767 days.");
        if (Table.IsOnModel)
            throw new InvalidOperationException(OnModel);
        return Group(start, end, days, [PivotGroupBy.Days])[0];
    }

    /// <summary>Groups the numbers of the field by steps, "10-19", "20-29": the field shows the groups in its items' place.</summary>
    /// <param name="step">How many numbers a group holds.</param>
    /// <param name="start">Where the first group begins; null for the field's smallest number.</param>
    /// <param name="end">Where the last group ends; null for the field's largest number.</param>
    public void GroupNumbers(double step, double? start = null, double? end = null)
    {
        if (!(step > 0) || double.IsInfinity(step))
            throw new ArgumentOutOfRangeException(nameof(step), step, "The step is a number above 0.");
        if (Table.IsOnModel)
            throw new InvalidOperationException(NoGroup);
        var cache = Table.Cache;
        Table.ChangeCache(() =>
        {
            var (index, values) = Grouped(PivotValueKind.Number);
            var own = cache.Fields[index].Group is { By: not PivotGroupBy.Items };
            var range = new XElement(cache.Main + "rangePr");
            if (start is { } from)
            {
                range.SetAttributeValue("autoStart", "0");
                range.SetAttributeValue("startNum", PivotMarkup.Text(from));
            }
            if (end is { } to)
            {
                range.SetAttributeValue("autoEnd", "0");
                range.SetAttributeValue("endNum", PivotMarkup.Text(to));
            }
            range.SetAttributeValue("groupInterval", PivotMarkup.Text(step));
            var group = new XElement(cache.Main + "fieldGroup", new XAttribute("base", index), range);
            PivotGroups.Renew(group, values, Table.Workbook, own: true);
            Regrouped(index, group);
        });
    }

    /// <summary>
    /// Groups items of the field: a field outside it shows the group in their place ("Group1", or a name given), and every
    /// other item as a group of its own. More groups can be made after the first.
    /// </summary>
    /// <returns>The field of the groups.</returns>
    public PivotField GroupItems(string? name, params string[] items)
    {
        ArgumentNullException.ThrowIfNull(items);
        if (Table.IsOnModel)
            throw new InvalidOperationException(NoGroup);
        var members = items.Select(i => Item(i) ?? throw new ArgumentException($"The field {Caption} has no item {i}.", nameof(items))).Select(i => i.CacheIndex).ToHashSet();
        if (members.Count == 0)
            throw new ArgumentException("A group has items.", nameof(items));
        var cache = Table.Cache;
        var made = "";
        Table.ChangeCache(() =>
        {
            var index = Index;
            if (cache.Fields[index] is { IsCalculated: true } or { Group.By: not PivotGroupBy.Items } || cache.Root.Element(cache.Main + "calculatedItems") is { HasElements: true })
                throw new InvalidOperationException(NoGroup);
            cache.Share(index);
            var field = cache.Fields[index];
            var words = PivotWords.For(Table.Workbook.Culture);
            var by = field.Group is { ParentField: >= 0 and var p } && p < cache.Fields.Count && cache.Fields[p].Group is { By: PivotGroupBy.Items } ? cache.Fields[p] : null;
            var values = field.TableItems;
            // The group each item is in: one alone names itself.
            var (member, groups) = by == null ? ([.. Enumerable.Range(0, values.Count)], values.ToList()) : (by.Group!.Discrete.ToArray(), by.Group.Items.ToList());
            var taken = groups.Select(g => PivotText.Label(g, Table.Workbook)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (name != null && taken.Contains(name))
                throw new InvalidOperationException("The field has an item of that name already.");
            foreach (var m in members)
                member[m] = groups.Count;
            groups.Add(PivotValue.FromText(name ?? PivotMaker.Numbered(words.Group, taken)));
            // Groups nothing is in any more go; the others keep their order.
            var left = member.Distinct().Order().ToList();
            var now = left.Select((g, i) => (g, i)).ToDictionary(x => x.g, x => x.i);
            member = [.. member.Select(m => now[m])];
            groups = [.. left.Select(g => groups[g])];
            if (by != null)
            {
                made = by.Name;
                var before = by.Group!.Items.Count;
                PivotGroups.Discrete(by.Group.Element, member, groups, Table.Workbook.Date1904);
                by.ItemsChanged();
                cache.Write();
                var map = PivotRemap.Same(cache.Fields.Count);
                map.Items[by.Index] = [.. Enumerable.Range(0, before).Select(g => now.GetValueOrDefault(g, -1))];
                Table.Joined(map);
                foreach (var table in cache.PivotTables)
                    table.OrderGroups(by.Index);
                return;
            }
            made = PivotSource.Unique(field.Name, cache.Fields.Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
            var group = new XElement(cache.Main + "fieldGroup", new XAttribute("base", index));
            PivotGroups.Discrete(group, member, groups, Table.Workbook.Date1904);
            Parent(index, cache.Fields.Count);
            Table.Joined(cache.AddFields(Field(made, group)));
            foreach (var table in cache.PivotTables)
                table.Outside(index, [cache.Fields.Count - 1], keep: true);
        });
        return Table.Field(made)!;
    }

    /// <summary>
    /// Undoes the grouping the field is part of: the periods of dates go and the field they group is back in their place,
    /// steps of numbers and groups made by hand go.
    /// </summary>
    public void Ungroup()
    {
        if (Table.IsOnModel)
        {
            UngroupModelDates();
            return;
        }
        var cache = Table.Cache;
        Table.ChangeCache(() =>
        {
            var field = CacheField ?? throw new InvalidOperationException(NoGroup);
            if (field.Group is not { } group || !field.IsDatabaseField && group.BaseField == field.Index)
                throw new InvalidOperationException(NoGroup);
            var index = field.IsDatabaseField ? field.Index : group.BaseField;
            // Groups made by hand go one level at a time; the periods of a date all at once.
            var gone = !field.IsDatabaseField && group.By == PivotGroupBy.Items ? [field.Index]
                : cache.Fields.Where(f => f.Index != index && f.Group?.BaseField == index).Select(f => f.Index).ToHashSet();
            for (var more = true; more;)
                more = cache.Fields.Any(f => !gone.Contains(f.Index) && f.Index != index && f.Group is { } g && gone.Contains(g.BaseField) && gone.Add(f.Index));
            Ungrouped(index, gone);
        });
    }

    // ----------------------------------------------------------------------------------------------------------

    /// <summary>The field of the source whose values are grouped, and those values: numbers or dates alone, blanks aside.</summary>
    (int Index, List<PivotValue> Values) Grouped(PivotValueKind kind)
    {
        var cache = Table.Cache;
        var field = CacheField;
        if (field is { IsDatabaseField: false, Group: { } of })
            field = cache.Fields[of.BaseField];
        if (field is not { IsDatabaseField: true } || cache.Root.Element(cache.Main + "calculatedItems") is { HasElements: true })
            throw new InvalidOperationException(NoGroup);
        cache.Share(field.Index);
        field = cache.Fields[field.Index];
        var values = field.Items.Where((_, i) => !field.IsLost(i)).ToList();
        if (!values.Any(v => v.Kind == kind) || values.Any(v => v.Kind != kind && v.Kind != PivotValueKind.Missing))
            throw new InvalidOperationException(NoGroup);
        return (field.Index, values);
    }

    IReadOnlyList<PivotField> Group(DateTime? start, DateTime? end, int days, PivotGroupBy[] by)
    {
        var cache = Table.Cache;
        var names = new List<string>();
        Table.ChangeCache(() =>
        {
            var (index, values) = Grouped(PivotValueKind.Date);
            var name = cache.Fields[index].Name;
            var before = cache.Fields.Where(f => f.Index != index && f.Group?.BaseField == index).Select(f => f.Index).ToHashSet();
            if (before.Count > 0 || cache.Fields[index].Group != null)
            {
                Ungrouped(index, before);
                index = cache.Fields.First(f => f.Name == name).Index;
            }
            var words = PivotWords.For(Table.Workbook.Culture);
            var taken = cache.Fields.Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var date1904 = Table.Workbook.Date1904;
            var added = new List<XElement>();
            // The shortest period first, as Excel makes the fields.
            foreach (var period in by.Distinct().Order())
            {
                var range = new XElement(cache.Main + "rangePr");
                if (start is { } from)
                {
                    range.SetAttributeValue("autoStart", "0");
                    range.SetAttributeValue("startDate", PivotValue.DateText(DateSerial.FromDateTime(from, date1904), date1904));
                }
                if (end is { } to)
                {
                    range.SetAttributeValue("autoEnd", "0");
                    range.SetAttributeValue("endDate", PivotValue.DateText(DateSerial.FromDateTime(to, date1904), date1904));
                }
                range.SetAttributeValue("groupBy", PivotGroups.Name(period));
                if (days > 1)
                    range.SetAttributeValue("groupInterval", PivotMarkup.Text(days));
                var group = new XElement(cache.Main + "fieldGroup", new XAttribute("base", index), range);
                PivotGroups.Renew(group, values, Table.Workbook, own: false);
                var made = PivotSource.Unique($"{words.Periods[PivotGroupBy.Years - period]} ({name})", taken);
                taken.Add(made);
                names.Add(made);
                added.Add(Field(made, group));
            }
            var first = cache.Fields.Count;
            Parent(index, first + added.Count - 1);
            Table.Joined(cache.AddFields([.. added]));
            var outermost = Enumerable.Range(first, added.Count).Reverse().ToList();
            foreach (var table in cache.PivotTables)
                table.Outside(index, outermost, keep: !ReferenceEquals(table, Table));
        });
        names.Reverse();
        return [.. names.Select(n => Table.Field(n)!)];
    }

    /// <summary>The markup of a field of the cache that groups another one.</summary>
    XElement Field(string name, XElement group) => new(Table.Cache.Main + "cacheField", new XAttribute("name", PivotMarkup.Encode(name)),
        new XAttribute("numFmtId", "0"), new XAttribute("databaseField", "0"), group);

    /// <summary>Has a field name the outermost of the fields that group it.</summary>
    void Parent(int index, int parent)
    {
        var element = Table.Cache.Fields[index].Element;
        PivotMarkup.Child(element, "fieldGroup", PivotMarkup.CacheFieldOrder).SetAttributeValue("par", PivotMarkup.Text(parent));
    }

    /// <summary>Has a field group its own values, or no longer (null): the tables list the groups in the items' place.</summary>
    void Regrouped(int index, XElement? group)
    {
        var cache = Table.Cache;
        PivotMarkup.Replace(cache.Fields[index].Element, "fieldGroup", group, PivotMarkup.CacheFieldOrder);
        cache.Fields[index].ItemsChanged();
        cache.Write();
        var map = PivotRemap.Same(cache.Fields.Count);
        map.Items[index] = [];
        Table.Joined(map);
    }

    /// <summary>Takes the fields away that group a field, and its own groups; it stands where the outermost of them stood.</summary>
    void Ungrouped(int index, HashSet<int> gone)
    {
        var cache = Table.Cache;
        var name = cache.Fields[index].Name;
        var places = cache.PivotTables.Select(t => (Table: t, Place: t.PlaceOf(index, gone))).ToList();
        if (cache.Fields[index].Group is { By: not PivotGroupBy.Items } && gone.Count == 0 || cache.Fields[index].Element.Element(cache.Main + "fieldGroup")?.Element(cache.Main + "rangePr") != null)
            Regrouped(index, null);
        if (gone.Count > 0)
            Table.Joined(cache.RemoveFields(gone));
        index = cache.Fields.First(f => f.Name == name).Index;
        foreach (var (table, place) in places)
        {
            if (place is { } back)
                table.Place(index, back.Axis, back.Position);
            table.Changed();
        }
    }
}

public sealed partial class PivotTable
{
    /// <summary>Where a field is to stand once the fields that group it are gone: where the first of these stands; null where it stands on an axis itself, or none of them does.</summary>
    internal (PivotAxis Axis, int Position)? PlaceOf(int index, HashSet<int> groups)
    {
        if (Definition.Fields[index].Axis != PivotAxis.None)
            return null;
        foreach (var (axis, fields) in new[] { (PivotAxis.Row, Definition.RowFields), (PivotAxis.Column, Definition.ColumnFields), (PivotAxis.Page, Definition.PageFields.ConvertAll(p => p.Field)) })
        {
            if (fields.FindIndex(groups.Contains) is >= 0 and var at)
                return (axis, at + 1);
        }
        return null;
    }

    /// <summary>Puts fields that group another one where it stands, outside it or in its place; part of a change.</summary>
    /// <param name="index">The field they group.</param>
    /// <param name="groups">The fields, outermost first.</param>
    /// <param name="keep">Whether the field stays on its axis, inside them.</param>
    internal void Outside(int index, IReadOnlyList<int> groups, bool keep)
    {
        var axis = Definition.Fields[index].Axis;
        if (axis == PivotAxis.None)
            return;
        var fields = axis switch { PivotAxis.Row => Definition.RowFields, PivotAxis.Column => Definition.ColumnFields, _ => Definition.PageFields.ConvertAll(p => p.Field) };
        var at = fields.IndexOf(index) + 1;
        if (!keep)
            Place(index, PivotAxis.None);
        foreach (var group in groups)
            Place(group, axis, at++);
        foreach (var group in groups)
            OrderGroups(group);
    }

    /// <summary>Groups made by hand stand in the order of their first members (measured: p116, p117).</summary>
    internal void OrderGroups(int index)
    {
        if (Cache.Fields[index].Group is not { By: PivotGroupBy.Items } group)
            return;
        var field = Definition.Fields[index];
        if (field.Items.Count == 0 || field.SortType != "manual")
            return;
        var rank = new Dictionary<int, int>();
        foreach (var item in Definition.Fields[group.BaseField].Items.Where(i => i.Type == "data" && (uint)i.Index < (uint)group.Discrete.Length))
            rank.TryAdd(group.Discrete[item.Index], rank.Count);
        var before = field.Items.Select(i => i.Element!).ToList();
        var order = field.Items.Where(i => i.Type == "data").OrderBy(i => rank.GetValueOrDefault(i.Index, int.MaxValue)).Concat(field.Items.Where(i => i.Type != "data")).Select(i => i.Element!).ToList();
        field.Element!.Element(Main + "items")!.ReplaceNodes(order);
        Moved(index, [.. before.Select(e => order.IndexOf(e))]);
    }
}
