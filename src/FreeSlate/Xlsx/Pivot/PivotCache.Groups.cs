using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

// Groups that a file of another format gives the fields of a cache, before any table shows them; those a table is asked
// for are made by its fields (PivotField.Groups.cs).
public sealed partial class PivotCache
{
    /// <summary>
    /// Has a field group its numbers or its dates by ranges, or has a field of its own do so: one for each period, the
    /// shortest first. Gives false where the field holds other values.
    /// </summary>
    /// <param name="index">The field whose values are grouped.</param>
    /// <param name="range">The ranges (rangePr): a step of numbers, or a period of dates.</param>
    /// <param name="name">The name of the field that shows the groups; null for the field itself.</param>
    internal bool GroupRanges(int index, XElement range, string? name)
    {
        Share(index);
        var field = Fields[index];
        var kind = range.Attribute("groupBy") != null ? PivotValueKind.Date : PivotValueKind.Number;
        if (!field.Items.Any(v => v.Kind == kind) || field.Items.Any(v => v.Kind != kind && v.Kind != PivotValueKind.Missing))
            return false;
        var group = new XElement(Main + "fieldGroup", new XAttribute("base", index), range);
        PivotGroups.Renew(group, [.. field.Items], Workbook, own: name == null);
        if (name != null)
        {
            GroupField(field, name, group);
            return true;
        }
        if (field.Group is { ParentField: >= 0 and var parent })
            group.SetAttributeValue("par", PivotMarkup.Text(parent));
        PivotMarkup.Replace(field.Element, "fieldGroup", group, PivotMarkup.CacheFieldOrder);
        field.ItemsChanged();
        Write();
        return true;
    }

    /// <summary>Adds a field that puts the items of another one, named by their places, into groups; what is in none is a group of its own.</summary>
    internal bool GroupItems(int index, string name, IReadOnlyList<(string Name, IReadOnlyCollection<int> Items)> groups)
    {
        Share(index);
        var field = Fields[index];
        var values = field.TableItems;
        if (values.Count == 0)
            return false;
        var of = new Dictionary<int, int>();
        for (var g = 0; g < groups.Count; g++)
        {
            foreach (var item in groups[g].Items)
                of.TryAdd(item, g);
        }
        var made = new List<PivotValue>();
        var member = new int[values.Count];
        for (var i = 0; i < member.Length; i++)
        {
            if (of.ContainsKey(i))
                continue;
            member[i] = made.Count;
            made.Add(values[i]);
        }
        var alone = made.Count;
        foreach (var (item, g) in of)
            member[item] = alone + g;
        made.AddRange(groups.Select(g => PivotValue.FromText(g.Name)));
        var group = new XElement(Main + "fieldGroup", new XAttribute("base", index));
        PivotGroups.Discrete(group, member, made, Workbook.Date1904);
        GroupField(field, name, group);
        return true;
    }

    /// <summary>Adds the field that shows groups of another one, which names it as the outermost of those that group it.</summary>
    void GroupField(PivotCacheField of, string name, XElement group)
    {
        var place = Fields.Count;
        PivotMarkup.Child(of.Element, "fieldGroup", PivotMarkup.CacheFieldOrder).SetAttributeValue("par", PivotMarkup.Text(place));
        of.ItemsChanged();
        AddFields(new XElement(Main + "cacheField", new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("numFmtId", "0"), new XAttribute("databaseField", "0"), group));
    }
}
