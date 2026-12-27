using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

// Slicers on the workbook's data model. They choose members of a hierarchy: the pivot tables tied to them ask the model with that choice, and so do
// cube functions that name them. Their part of the file holds the members of the levels slicers show, with their captions, which of them have data, and
// what is chosen (measured with slicers of Excel's: <level uniqueName="[Products].[Color].[Color]" …>, <selection n="[Products].[Color].&[Red]"/>).
public sealed partial class SlicerCache
{
    /// <summary>Whether the filter is one of the workbook's own data model, which can be asked, rather than of a server.</summary>
    internal bool IsOnModel => IsOlap && Workbook.HasModel && PivotCache is { IsOnModel: true };

    /// <summary>The hierarchy of the model the filter chooses from; null where the model has it no more.</summary>
    internal ModelEntry? Entry => ModelFields.Of(Workbook)[SourceName] is { IsMeasure: false } entry ? entry : null;

    ModelEntry Hierarchy => Entry ?? throw new InvalidOperationException($"The data model no longer has the field of the filter {Name}.");

    /// <summary>The members the part names as chosen; none where all are.</summary>
    List<string> Selected => [.. Data.Child("selections").Children("selection").Select(s => SlicerMarkup.Text(s, "n") ?? "").Where(n => n.Contains(".&", StringComparison.Ordinal))];

    /// <summary>What the filter lets through as a set, which its name stands for in cube functions (measured by what ConvertToFormulas writes: {[Products].[Color].&amp;[Red]}).</summary>
    internal string AsSet => Selected is { Count: > 0 } names ? $"{{{string.Join(',', names)}}}" : $"{{{SourceName}.[All]}}";

    /// <summary>Lets members of a level through and no others; none for all.</summary>
    void SetMembers(List<string> names, int level)
    {
        Changeable();
        var (entry, tables) = (Hierarchy, PivotTables);
        if (names.Count == ItemsOf(level).Count)
            names = [];
        if (tables.Count == 0)
        {
            // Without a table it is for the cube functions that name it.
            RenewMembers(names);
            return;
        }
        SlicerParts.Whole(Workbook, Part, () => PivotChange.Run(Workbook, tables, null, () =>
        {
            foreach (var table in tables)
                table.Choose(entry, level, names, except: false);
        }));
    }

    /// <summary>
    /// Writes what the model has of the hierarchy now: the members of the levels slicers show in the model's order, or by their captions, those without
    /// data behind the others, and what the pivot tables choose of them.
    /// </summary>
    /// <param name="chosen">What is chosen, for a filter no pivot table is tied to; null for what it was.</param>
    internal void RenewMembers(List<string>? chosen = null)
    {
        if (Data is not { } data)
            return;
        if (Entry is not { } entry)
        {
            Remove();
            return;
        }
        var (tables, words, fields) = (PivotTables, PivotWords.For(Workbook.Culture), ModelFields.Of(Workbook));
        var (names, except) = tables.Count > 0 ? tables[0].Choice(entry) : (chosen ?? Selected, false);
        var shown = Slicers.Select(s => s.Level).ToHashSet();
        if (shown.Count == 0)
            shown.Add(1);
        if (names.Count > 0)
            shown.Add(ModelRenewal.LevelOf(entry, names[0]));
        var views = tables.Select(t => ModelView.Read(t, fields)).ToList();
        var ns = data.Name.Namespace;
        var levels = new XElement(ns + "levels", new XAttribute("count", entry.Depth + 1), Described(0, 0));
        for (var level = 1; level <= entry.Depth; level++)
        {
            if (!shown.Contains(level))
            {
                levels.Add(Described(level, 0));
                continue;
            }
            var members = PivotTable.Members(Workbook, entry, level);
            var (order, cross) = ((string?)Level(level)?.Attribute("sortOrder"), (string?)Level(level)?.Attribute("crossFilter"));
            var found = cross == "none" ? null : WithData(level);
            if (except && names.Count > 0 && ModelRenewal.LevelOf(entry, names[0]) == level)
                names = [.. members.Select(m => m.UniqueName).Where(n => !names.Contains(n))];
            string Caption(Model.MdxMember member) => member.Caption.Length > 0 ? member.Caption : words.Blank;
            IEnumerable<Model.MdxMember> sorted = members;
            if (order is "ascending" or "descending")
            {
                var by = PivotItemOrder.Sorted([.. members.Select(m => ModelRenewal.Item(m, false))], Workbook.Culture, false, order == "descending");
                sorted = by.Select(i => members[i]);
            }
            if (found != null && cross is not ("none" or "showItemsWithNoData"))
                sorted = sorted.OrderBy(m => !found.Contains(m.UniqueName));
            var range = new XElement(ns + "range", new XAttribute("startItem", "0"));
            foreach (var member in sorted)
            {
                var item = new XElement(ns + "i", new XAttribute("n", PivotMarkup.Encode(member.UniqueName)), new XAttribute("c", PivotMarkup.Encode(Caption(member))));
                if (found != null && cross != "none" && !found.Contains(member.UniqueName))
                    item.SetAttributeValue("nd", "1");
                item.Add(Above(member));
                range.Add(item);
            }
            var element = Described(level, members.Count);
            if (members.Count > 0)
                element.Add(new XElement(ns + "ranges", range));
            levels.Add(element);
        }
        var selections = new XElement(ns + "selections", new XAttribute("count", Math.Max(names.Count, 1)));
        if (names.Count == 0)
            selections.Add(new XElement(ns + "selection", new XAttribute("n", PivotMarkup.Encode(entry.All))));
        else
        {
            var all = PivotTable.Members(Workbook, entry, ModelRenewal.LevelOf(entry, names[0]));
            foreach (var name in names)
                selections.Add(new XElement(ns + "selection", new XAttribute("n", PivotMarkup.Encode(name)), all.Find(m => m.UniqueName == name) is { } member ? Above(member) : null));
        }
        if (data.Child("levels") is { } l && data.Child("selections") is { } s && XNode.DeepEquals(l, levels) && XNode.DeepEquals(s, selections))
            return;
        data.Elements().Remove();
        data.Add(levels, selections);
        CountHidden();
        Write();
        // Cube functions may name the filter.
        Workbook.Edited();

        XElement Described(int level, int count)
        {
            var element = new XElement(ns + "level", new XAttribute("uniqueName", PivotMarkup.Encode(level == 0 ? entry.Unique + ".[(All)]" : entry.Field(level))),
                new XAttribute("sourceCaption", PivotMarkup.Encode(level == 0 ? "(All)" : entry.FieldCaption(level))), new XAttribute("count", count));
            foreach (var setting in (string[])["sortOrder", "crossFilter"])
                element.SetAttributeValue(setting, level == 0 ? null : (string?)Level(level)?.Attribute(setting));
            return element;
        }

        // The names of the members above one.
        IEnumerable<XElement> Above(Model.MdxMember member)
        {
            for (var m = member.Parent; m is { Depth: > 0 }; m = m.Parent)
                yield return new XElement(ns + "p", new XAttribute("n", PivotMarkup.Encode(m.UniqueName)));
        }

        // The members any of the tables has values of; null where all count as such.
        HashSet<string>? WithData(int level)
        {
            if (views.Count == 0)
                return null;
            var found = new HashSet<string>(StringComparer.Ordinal);
            foreach (var view in views)
            {
                if (ModelQuery.WithData(view, entry, level) is not { } query)
                    return null;
                foreach (var tuple in Workbook.Model.EvaluateMdx(query).Axes[0].Tuples)
                    found.Add(tuple[0].UniqueName);
            }
            return found;
        }
    }

    /// <summary>Has the filter filter another pivot table on the model too.</summary>
    void AddModelTable(PivotTable table)
    {
        if (!table.IsOnModel || table.Workbook != Workbook)
            throw new InvalidOperationException($"The pivot table {table.Name} is not on the data model the filter {Name} is of.");
        var (entry, names) = (Hierarchy, Selected);
        SlicerParts.Whole(Workbook, Part, () => PivotChange.Run(Workbook, [table], null, () =>
        {
            SlicerParts.Tie(Workbook, Part, Root, table);
            table.Choose(entry, names.Count > 0 ? ModelRenewal.LevelOf(entry, names[0]) : 1, names, except: false);
        }));
    }
}
