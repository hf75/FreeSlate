using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

// What a spreadsheet keeps of the tools beside its cells: the arrows and circles of the auditing in them, the scenarios behind its tables, the last consolidation.
sealed partial class OdfMerge
{
    /// <summary>Carries over the arrows to a cell and the circle around it where there are others now; the commands that drew them go with the old ones.</summary>
    void Traced(Leaf leaf, XElement own, XElement was, XElement now)
    {
        var name = Table("detective");
        // All of them lie on one sheet, whatever it is called.
        static string Told(XElement? marks) => marks == null ? "" : string.Concat(marks.Elements().Select(r => string.Join('|', r.Attributes().Select(a =>
            a.Name == Table("cell-range-address") ? string.Join(' ', OdsReader.Addresses(a.Value).Select(p => p.Range.ToString())) : a.Name.LocalName + a.Value)) + ";"));
        if (Told(was.Element(name)) == Told(now.Element(name)))
            return;
        leaf.Traced = true;
        own.Elements(name).Remove();
        if (now.Element(name) is not { } marks)
            return;
        var made = new XElement(marks);
        if (own.Elements().LastOrDefault(e => e.Name == Office("annotation") || e.Name == Table("cell-range-source")) is { } before)
            before.AddAfterSelf(made);
        else
            own.AddFirst(made);
    }

    /// <summary>Where the last arrow has gone, so do the commands they would be drawn again by, whichever cells these are kept in.</summary>
    static void Untraced(Leaf leaf)
    {
        if (!leaf.Traced)
            return;
        var marks = leaf.Own.Descendants(Table("detective")).ToList();
        if (marks.Exists(m => m.Elements(Table("highlighted-range")).Any(r => r.Attribute(Table("cell-range-address")) != null || (string?)r.Attribute(Table("direction")) == "from-another-table")))
            return;
        foreach (var mark in marks)
        {
            mark.Elements(Table("operation")).Remove();
            if (!mark.HasElements)
                mark.Remove();
        }
    }

    /// <summary>Has the formulas of the file that name cells by labels name the cells themselves, as those of the workbook do.</summary>
    void Unlabel(Workbook book)
    {
        var tables = original.Body.Elements(Table("table")).ToList();
        foreach (var cells in book.Labelled?.GroupBy(c => c.Sheet) ?? [])
        {
            if (cells.Key.Origin is not { } origin || origin.Table >= tables.Count)
                continue;
            var places = cells.Select(c => (c.Row, c.Column)).ToHashSet();
            var row = 0;
            foreach (var line in RowsOf(tables[origin.Table]))
            {
                var column = 0;
                foreach (var cell in CellsOf(line))
                {
                    if (places.Contains((row, column)))
                    {
                        var said = cells.Key.Formula(row, column) is { } formula ? OdsFormulaWriter.Write(book, cells.Key, formula.TrimStart('='), row, column) : null;
                        cell.SetAttributeValue(Table("formula"), said == null ? null : "of:=" + said);
                    }
                    column += Math.Max(1, (int?)cell.Attribute(Table("number-columns-repeated")) ?? 1);
                }
                row += Math.Max(1, (int?)line.Attribute(Table("number-rows-repeated")) ?? 1);
            }
        }
    }

    /// <summary>What the scenarios of a sheet are told in; a file has them behind the sheet's table.</summary>
    static readonly XName Scenes = Docx.Wml.Own + "scenarios";

    /// <summary>The name of the scenario a table holds; null for a table that is none.</summary>
    static string? SceneOf(XElement table) =>
        table.Element(Table("scenario")) is { } told ? (string?)told.Attribute(Docx.Wml.Own + "name") ?? (string?)table.Attribute(Table("name")) ?? "" : null;

    /// <summary>Carries over what was changed in the scenarios of a sheet: each is a table of its own behind that of the sheet.</summary>
    /// <param name="known">The tables of all sheets.</param>
    void Scened(Leaf leaf, HashSet<XElement> known)
    {
        static List<XElement> Each(XElement? of) => of?.Element(Scenes)?.Elements(Table("table")).ToList() ?? [];
        static XElement? Named(List<XElement> among, string? name) => among.Find(t => string.Equals(SceneOf(t), name, StringComparison.OrdinalIgnoreCase));
        // A copy has none behind it yet.
        var (olds, news) = (leaf.Lines.Origin is { Copied: true } ? [] : Each(leaf.Was), Each(leaf.Now));
        if (olds.Count == 0 && news.Count == 0)
            return;
        List<XElement> Behind() => [.. leaf.Own.ElementsAfterSelf(Table("table")).TakeWhile(t => !known.Contains(t))];
        foreach (var gone in olds.Where(o => Named(news, SceneOf(o)) == null))
            Named(Behind(), SceneOf(gone))?.Remove();
        foreach (var scene in news)
        {
            var behind = Behind();
            var there = Named(behind, SceneOf(scene));
            if (Named(olds, SceneOf(scene)) is { } old && there != null)
            {
                Scene(there, old, scene);
                continue;
            }
            var made = Import(scene, master: false);
            Aim(made, scene);
            (behind.LastOrDefault() ?? leaf.Own).AddAfterSelf(made);
        }
    }

    void Scene(XElement own, XElement was, XElement now)
    {
        var (mine, first, second) = (own.Element(Table("scenario"))!, was.Element(Table("scenario"))!, now.Element(Table("scenario"))!);
        static bool Line(XElement e) => e.Name.LocalName is not ("scenario" or "named-expressions" or "forms" or "shapes" or "title" or "desc") && (e.Name.Namespace == OdfNs.Table || e.Name.Namespace == OdfNs.Text);
        var moved = OdsAreas(first) != OdsAreas(second);
        if (moved || !was.Elements().Where(Line).Zip(now.Elements().Where(Line)).All(p => XNode.DeepEquals(p.First, p.Second)) || was.Elements().Count(Line) != now.Elements().Count(Line))
        {
            own.Elements().Where(Line).Remove();
            mine.AddAfterSelf(now.Elements().Where(Line).Select(e => Import(e, master: false)));
        }
        Reform(mine, first, second, master: false, but: n => n == Table("scenario-ranges"));
        if (moved)
            Aim(own, now);
        else if ((string?)first.Attribute(Docx.Wml.Own + "hidden") != (string?)second.Attribute(Docx.Wml.Own + "hidden"))
            Aim(own, now);
    }

    static string OdsAreas(XElement scenario) => string.Join(' ', OdsReader.Addresses((string?)scenario.Attribute(Table("scenario-ranges"))).Select(a => a.Range.ToString()));

    /// <summary>Has a scenario's table name its own cells, by the name it has in the file, and say which scenario it is where that is called otherwise.</summary>
    static void Aim(XElement table, XElement told)
    {
        var (own, now) = (table.Element(Table("scenario"))!, told.Element(Table("scenario"))!);
        var name = (string?)table.Attribute(Table("name")) ?? "";
        var quoted = OdsFormulaWriter.Quoted(name);
        own.SetAttributeValue(Table("scenario-ranges"), string.Join(' ', OdsReader.Addresses((string?)now.Attribute(Table("scenario-ranges"))).Select(a => $"{quoted}.{a.Range.First}:{quoted}.{a.Range.Last}")));
        own.SetAttributeValue(Docx.Wml.Own + "name", SceneOf(told) is { } called && called != name ? called : null);
        own.SetAttributeValue(Docx.Wml.Own + "hidden", (string?)now.Attribute(Docx.Wml.Own + "hidden"));
        if (own.Attributes().Any(a => a.Name.Namespace == Docx.Wml.Own))
            own.SetAttributeValue(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName);
    }

    /// <summary>Carries over the last consolidation where it was another one.</summary>
    static void Consolidated(XElement own, XElement was, XElement now)
    {
        var name = Table("consolidation");
        var (first, second) = (was.Element(name), now.Element(name));
        // The cells the file names go along with lines put in and with their sheet's name, those of a workbook do not: what was said when it was consolidated counts.
        if ((string?)first?.Attribute(OdfMarks.Called) == (string?)second?.Attribute(OdfMarks.Called))
            return;
        own.Elements(name).Remove();
        if (second != null)
            Enter(own, new XElement(second), Book);
    }
}
