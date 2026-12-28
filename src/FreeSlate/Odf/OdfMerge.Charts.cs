using System.Xml.Linq;

namespace FreeSlate.Odf;

// Charts: documents of their own within the package, in which only what was changed is changed likewise.
sealed partial class OdfMerge
{
    static XName Chart(string name) => OdfNs.Chart + name;

    /// <summary>Carries over what was changed in a chart; false where one of the three is none.</summary>
    /// <param name="own">What names it in the file.</param>
    bool Charted(XElement own, XElement was, XElement now)
    {
        static string? Folder(XElement e, Side side) => (string?)e.Attribute(OdfNs.XLink + "href") is { } address && EntryOf(address, side) is { } entry && !side.Package.Exists(entry) ? entry.TrimEnd('/') + "/" : null;
        if (Folder(own, original) is not { } mine || Folder(was, before) is not { } first || Folder(now, after) is not { } second)
            return false;
        // One that is shown twice is changed for itself alone.
        if (original.Content.Descendants(own.Name).Concat(original.Styles.Descendants(own.Name)).Any(o => o != own && Folder(o, original) == mine))
            return false;
        using var file = OdfPackage.Open(original.Package.Part(mine));
        using var one = OdfPackage.Open(before.Package.Part(first));
        using var other = OdfPackage.Open(after.Package.Part(second));
        if (!new[] { file, one, other }.All(p => p.TryRead("content.xml") is { Length: > 0 } content && OdfPackage.Xml(content).Root?.Element(Office("body"))?.Element(Office("chart"))?.Element(Chart("chart")) != null))
            return false;
        var merge = new OdfMerge(file, one, other, within: this);
        _ = merge.Likes;
        merge.Chart();
        merge.Tidy();
        foreach (var (name, root, dirty) in new[] { ("content.xml", merge.original.Content, merge.contentChanged), ("styles.xml", merge.original.Styles, merge.stylesChanged) })
        {
            if (!dirty)
                continue;
            Finished(root);
            if (original.Package.Exists(mine + name))
                parts[mine + name] = OdfPackageWriter.Bytes(root);
            else
                added.Add((mine + name, "text/xml", OdfPackageWriter.Bytes(root)));
        }
        foreach (var (name, type, bytes) in merge.added)
            added.Add((mine + name, type, bytes));
        // The picture of it shows what it was.
        if (merge.contentChanged && own.Parent?.Element(Draw("image")) is { } picture)
            picture.Remove();
        return true;
    }

    void Chart() => Figure(original.Body.Element(Chart("chart"))!, before.Body.Element(Chart("chart"))!, after.Body.Element(Chart("chart"))!);

    /// <summary>What tells the parts of a chart from each other: their kind, and where there are several of it, which axis or which one of them it is.</summary>
    static Dictionary<string, XElement> Parts(XElement holder)
    {
        var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var e in holder.Elements().Where(e => !Paragraph(e) && e.Name != Chart("data-point")))
        {
            var key = e.Name + "|" + (string?)e.Attribute(Chart("dimension")) + "|" + (string?)e.Attribute(Chart("name")) + "|" + (e.Name == Chart("grid") ? (string?)e.Attribute(Chart("class")) : "");
            for (var i = 0; !result.TryAdd(key + "|" + Say(i), e); i++)
            {
            }
        }
        return result;
    }

    /// <summary>What stands in a chart, a plot area, a series, in its order.</summary>
    static readonly string[] Figures =
    [
        "title", "subtitle", "footer", "legend", "plot-area", "light", "coordinate-region", "axis", "categories", "grid", "domain", "mean-value", "regression-curve", "equation", "error-indicator", "data-point", "data-label", "series",
        "stock-gain-marker", "stock-loss-marker", "stock-range-line", "wall", "floor", "symbol-image", "table",
    ];

    /// <summary>Carries over what was changed in a part of a chart, and in the parts of it.</summary>
    void Figure(XElement own, XElement was, XElement now)
    {
        if (Canon(was, before, master: false) == Canon(now, after, master: false))
            return;
        Reform(own, was, now, master: false);
        var (mine, olds, news) = (Parts(own), Parts(was), Parts(now));
        foreach (var (key, fresh) in news)
        {
            var (there, old) = (mine.GetValueOrDefault(key), olds.GetValueOrDefault(key));
            if (old != null && Canon(old, before, master: false) == Canon(fresh, after, master: false))
                continue;
            if (there != null && old != null)
            {
                if (fresh.Name == Table("table"))
                    Values(there, old, fresh);
                else
                    Figure(there, old, fresh);
                continue;
            }
            var made = Import(fresh, master: false);
            if (there != null)
                there.ReplaceWith(made);
            else
                Placed(made);
        }
        foreach (var key in olds.Keys.Where(k => !news.ContainsKey(k)))
            mine.GetValueOrDefault(key)?.Remove();
        // Points are said in runs of those that look alike: all of them anew.
        foreach (var several in new[] { Chart("data-point"), Text("p") })
        {
            var (first, second) = (was.Elements(several).ToList(), now.Elements(several).ToList());
            if (first.Count == second.Count && first.Zip(second).All(p => Canon(p.First, before, master: false) == Canon(p.Second, after, master: false)))
                continue;
            var there = own.Elements(several).ToList();
            var made = second.Select(e => Import(e, master: false)).ToList();
            if (there.Count > 0)
                there[0].AddBeforeSelf(made);
            else if (several == Text("p"))
                own.AddFirst(made);
            else
                made.ForEach(Placed);
            there.Remove();
        }

        void Placed(XElement made)
        {
            static int Rank(XElement e) => Array.IndexOf(Figures, e.Name.LocalName);
            if (own.Elements().FirstOrDefault(e => Rank(e) > Rank(made)) is { } next)
                next.AddBeforeSelf(made);
            else
                own.Add(made);
        }
    }

    /// <summary>Carries over what was changed among the values a chart shows: into the cells of the file where it arranges them the same way, else all of them.</summary>
    void Values(XElement own, XElement was, XElement now)
    {
        static List<List<XElement>> Cells(XElement table) => [.. RowsOf(table).Select(r => CellsOf(r).ToList())];
        static string Said(XElement cell) => string.Join('\n', cell.Elements().Where(Paragraph).Select(p => p.Value));
        var (mine, olds, news) = (Cells(own), Cells(was), Cells(now));
        var alike = !own.Descendants().Any(e => e.Attribute(Table("number-columns-repeated")) != null || e.Attribute(Table("number-rows-repeated")) != null)
            && mine.Select(r => r.Count).SequenceEqual(olds.Select(r => r.Count)) && olds.Select(r => r.Count).SequenceEqual(news.Select(r => r.Count));
        if (!alike)
        {
            var made = Import(now, master: false);
            made.SetAttributeValue(Table("name"), (string?)own.Attribute(Table("name")) ?? (string?)now.Attribute(Table("name")));
            own.ReplaceWith(made);
            return;
        }
        foreach (var ((cells, first), second) in mine.Zip(olds).Zip(news))
        {
            foreach (var ((cell, old), fresh) in cells.Zip(first).Zip(second))
            {
                if (XNode.DeepEquals(old, fresh))
                    continue;
                foreach (var name in Spoken)
                    cell.SetAttributeValue(name, (string?)fresh.Attribute(name));
                if (Said(old) == Said(fresh))
                    continue;
                cell.Elements().Where(Paragraph).ToList().ForEach(p => p.Remove());
                cell.AddFirst(fresh.Elements().Where(Paragraph).Select(p => new XElement(p)));
            }
        }
    }

    static readonly XName[] Spoken = [OdfNs.Office + "value-type", OdfNs.Office + "value", OdfNs.Office + "date-value", OdfNs.Office + "time-value", OdfNs.Office + "boolean-value", OdfNs.Office + "string-value"];
}
