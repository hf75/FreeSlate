using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// Tables: rows and cells that are still there keep their elements, and new ones come between them.
sealed partial class OdfMerge
{
    /// <summary>The rows of a table, in their order, without those of tables in it.</summary>
    static IEnumerable<XElement> RowsOf(XElement table)
    {
        foreach (var e in table.Elements())
        {
            if (e.Name == Table("table-row"))
                yield return e;
            else if (e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-header-rows" or "table-rows" or "table-row-group")
            {
                foreach (var row in RowsOf(e))
                    yield return row;
            }
        }
    }

    static IEnumerable<XElement> CellsOf(XElement row) => row.Elements().Where(e => e.Name == Table("table-cell") || e.Name == Table("covered-table-cell"));

    static IEnumerable<XElement> ColumnsOf(XElement table)
    {
        foreach (var e in table.Elements())
        {
            if (e.Name == Table("table-column"))
                yield return e;
            else if (e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-header-columns" or "table-columns" or "table-column-group")
            {
                foreach (var column in ColumnsOf(e))
                    yield return column;
            }
        }
    }

    /// <summary>One element that stands for several gets others like it beside it, each for one.</summary>
    static List<XElement> Single(IEnumerable<XElement> elements, XName repeated, int most)
    {
        var result = new List<XElement>();
        foreach (var element in elements.ToList())
        {
            result.Add(element);
            var times = Math.Min(OdfUnits.Whole((string?)element.Attribute(repeated)) ?? 1, most);
            if (times <= 1)
                continue;
            element.SetAttributeValue(repeated, null);
            var last = element;
            for (var i = 1; i < times; i++)
            {
                var copy = Again(element);
                last.AddAfterSelf(copy);
                result.Add(last = copy);
            }
        }
        return result;
    }

    /// <summary>A copy of a piece of the file, without the ids it alone may have.</summary>
    static XElement Again(XElement own)
    {
        var copy = new XElement(own);
        foreach (var element in copy.DescendantsAndSelf())
        {
            element.Attribute(OdfNs.Xml + "id")?.Remove();
            element.Attribute(Draw("id"))?.Remove();
        }
        return copy;
    }

    /// <summary>Which element of the file each of some that were written of it is, by its number: the first of them the first, and so on.</summary>
    static Dictionary<XElement, XElement> Match(IEnumerable<XElement> was, IEnumerable<XElement> owns)
    {
        var free = owns.Where(o => o.Attribute(OdfMarks.Number) != null).GroupBy(o => (string)o.Attribute(OdfMarks.Number)!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => new Queue<XElement>(g), StringComparer.Ordinal);
        var result = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var e in was)
        {
            if ((string?)e.Attribute(OdfMarks.Number) is { } number && free.TryGetValue(number, out var left) && left.Count > 0)
                result[e] = left.Dequeue();
        }
        return result;
    }

    /// <summary>Carries over what was changed in a table.</summary>
    void Grid(XElement own, XElement was, XElement now, bool master)
    {
        Reform(own, was, now, master);
        foreach (var name in new[] { Table("title"), Table("desc") })
        {
            if ((string?)was.Element(name) == (string?)now.Element(name))
                continue;
            own.Element(name)?.Remove();
            if (now.Element(name) is { } said)
            {
                if (name.LocalName == "desc" && own.Element(Table("title")) is { } title)
                    title.AddAfterSelf(new XElement(said));
                else
                    own.AddFirst(new XElement(said));
            }
        }

        var rows = Single(RowsOf(own), Table("number-rows-repeated"), 1000);
        var (olds, news) = (RowsOf(was).ToList(), RowsOf(now).ToList());
        var ownRows = Match(olds, rows);
        var width = Columns(own, was, now, rows, master);

        static string Key(XElement row) => (string?)row.Attribute(OdfMarks.Number) ?? "=" + (string?)row.Attribute(OdfMarks.Print);
        var partner = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var (i, j) in Shared([.. olds.Select(Key)], [.. news.Select(Key)]))
            partner[news[j]] = olds[i];
        var places = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var row in news)
        {
            if (partner.TryGetValue(row, out var old) && ownRows.TryGetValue(old, out var there))
            {
                places[row] = there;
                used.Add(there);
                if (!width && (string?)old.Attribute(OdfMarks.Print) == (string?)row.Attribute(OdfMarks.Print))
                    Claim(there);
            }
        }
        foreach (var (row, there) in places.ToList())
            Row(there, partner[row], row, master);

        // New rows come behind the ones before them, and those at the head stand together.
        static bool Heads(XElement row) => row.Parent?.Name == Table("table-header-rows");
        XElement? last = null;
        for (var j = 0; j < news.Count; j++)
        {
            if (!places.TryGetValue(news[j], out var place))
            {
                places[news[j]] = place = Import(news[j], master);
                if ((j > 0 ? news[j - 1] : news.Skip(j + 1).FirstOrDefault(places.ContainsKey)) is { } beside)
                    Dress(place, news[j], places[beside], beside);
                if (last != null)
                    (Heads(last) && !Heads(news[j]) ? last.Parent! : last).AddAfterSelf(place);
                else if (news.Skip(j + 1).Select(r => places.GetValueOrDefault(r)).FirstOrDefault(r => r != null) is { } next)
                    (Heads(next) && !Heads(news[j]) ? next.Parent! : next).AddBeforeSelf(place);
                else
                    own.Add(place);
            }
            last = place;
        }
        foreach (var gone in ownRows.Values.Where(r => !places.ContainsValue(r)).ToList())
        {
            var parent = gone.Parent!;
            gone.Remove();
            if (parent != own && !parent.Elements().Any(e => e.Name.LocalName.StartsWith("table-", StringComparison.Ordinal)))
                parent.Remove();
        }
        if (news.Exists(r => Heads(r) != Heads(places[r])))
        {
            var heads = news.TakeWhile(Heads).Select(r => places[r]).ToList();
            var first = places[news[0]];
            var holder = own.Element(Table("table-header-rows"));
            if (holder == null)
                (first.Parent == own ? first : first.Ancestors().First(e => e.Parent == own)).AddBeforeSelf(holder = new XElement(Table("table-header-rows")));
            for (var j = heads.Count; j < news.Count; j++)
            {
                if (places[news[j]] is not { } row || !Heads(row))
                    continue;
                row.Remove();
                (j == heads.Count ? holder : places[news[j - 1]]).AddAfterSelf(row);
            }
            foreach (var row in heads.Where(r => r.Parent != holder))
            {
                row.Remove();
                holder.Add(row);
            }
            if (!holder.HasElements)
                holder.Remove();
        }
    }

    /// <summary>
    /// Gives a row made of the document as it is now the styles of the file's one beside it where the two have the same: of styles that
    /// look alike in the document the file may have several, one for each column.
    /// </summary>
    static void Dress(XElement made, XElement now, XElement own, XElement beside)
    {
        static void Take(XElement made, XElement now, XElement own, XElement beside)
        {
            if ((string?)now.Attribute(Table("style-name")) == (string?)beside.Attribute(Table("style-name")))
                made.SetAttributeValue(Table("style-name"), (string?)own.Attribute(Table("style-name")));
        }
        Take(made, now, own, beside);
        var (cells, nows, owns, besides) = (CellsOf(made).ToList(), CellsOf(now).ToList(), CellsOf(own).ToList(), CellsOf(beside).ToList());
        if (cells.Count != owns.Count || nows.Count != besides.Count || cells.Count != nows.Count)
            return;
        made.SetAttributeValue(Table("default-cell-style-name"), (string?)own.Attribute(Table("default-cell-style-name")));
        for (var i = 0; i < cells.Count; i++)
            Take(cells[i], nows[i], owns[i], besides[i]);
    }

    /// <summary>Carries over the widths of the columns; gives whether there are more or fewer of them now.</summary>
    bool Columns(XElement own, XElement was, XElement now, List<XElement> rows, bool master)
    {
        var (olds, news) = (ColumnsOf(was).ToList(), ColumnsOf(now).ToList());
        string LookIn(XElement column, Side side) => LookOf(side, "table-column", (string?)column.Attribute(Table("style-name")), master);
        if (olds.Count == news.Count && olds.Zip(news).All(x => LookIn(x.First, before) == LookIn(x.Second, after)))
            return false;
        var owns = Single(ColumnsOf(own), Table("number-columns-repeated"), 1000);
        if (olds.Count == news.Count && owns.Count >= olds.Count)
        {
            for (var i = 0; i < olds.Count; i++)
            {
                var name = (string?)owns[i].Attribute(Table("style-name"));
                if (Restyled("table-column", name, (string?)olds[i].Attribute(Table("style-name")), (string?)news[i].Attribute(Table("style-name")), master) is var style && style != name)
                    owns[i].SetAttributeValue(Table("style-name"), style);
            }
            return false;
        }
        // Cells that have their look from the column take it along.
        foreach (var row in rows)
        {
            var c = 0;
            foreach (var cell in CellsOf(row))
            {
                if (c < owns.Count && (string?)owns[c].Attribute(Table("default-cell-style-name")) is { Length: > 0 } usual && cell.Attribute(Table("style-name")) == null && row.Attribute(Table("default-cell-style-name")) == null)
                    cell.SetAttributeValue(Table("style-name"), usual);
                c += Math.Max(1, OdfUnits.Whole((string?)cell.Attribute(Table("number-columns-repeated"))) ?? 1);
            }
        }
        var fresh = news.Select(c => Import(c, master)).ToList();
        if (own.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-column" or "table-header-columns" or "table-columns" or "table-column-group") is { } first)
            first.AddBeforeSelf(fresh);
        else if (rows.Count > 0)
            rows[0].AncestorsAndSelf().First(e => e.Parent == own).AddBeforeSelf(fresh);
        own.Elements().Where(e => !fresh.Contains(e) && e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-column" or "table-header-columns" or "table-columns" or "table-column-group").ToList().ForEach(e => { if (!fresh.Contains(e)) e.Remove(); });
        return true;
    }

    /// <summary>Carries over what was changed in a row.</summary>
    void Row(XElement own, XElement was, XElement now, bool master)
    {
        Reform(own, was, now, master);
        var (olds, news) = (CellsOf(was).ToList(), CellsOf(now).ToList());
        static string Shape(XElement cell) => $"{cell.Name.LocalName[0]}{(string?)cell.Attribute(Table("number-columns-spanned"))}|{(string?)cell.Attribute(Table("number-rows-spanned"))}|{(string?)cell.Attribute(OdfMarks.Number)}";
        var alike = olds.Count == news.Count && olds.Zip(news).All(x => Shape(x.First) == Shape(x.Second));
        // As long as each is what it was, only what is in them is of interest.
        if (alike && olds.Zip(news).All(x => (string?)x.First.Attribute(OdfMarks.Print) == (string?)x.Second.Attribute(OdfMarks.Print)
            && LookOf(before, "table-cell", (string?)x.First.Attribute(Table("style-name")), master) == LookOf(after, "table-cell", (string?)x.Second.Attribute(Table("style-name")), master)))
            return;
        var cells = Single(CellsOf(own), Table("number-columns-repeated"), 1000);
        var owns = Match(olds, cells);
        if (alike)
        {
            for (var i = 0; i < olds.Count; i++)
            {
                if (owns.TryGetValue(olds[i], out var cell))
                    Cell(cell, olds[i], news[i], master);
                else if ((string?)olds[i].Attribute(OdfMarks.Print) != (string?)news[i].Attribute(OdfMarks.Print) && i < cells.Count)
                    cells[i].ReplaceWith(Import(news[i], master));
                // A cell the file left out at the row's end has got a text: it and those before it are written now.
                else if ((string?)olds[i].Attribute(OdfMarks.Print) != (string?)news[i].Attribute(OdfMarks.Print))
                {
                    for (var k = own.Elements().Count(e => e.Name == Table("table-cell") || e.Name == Table("covered-table-cell")); k <= i; k++)
                        own.Add(Import(news[k], master));
                }
            }
            return;
        }
        // Cells that are still there, wherever they stand now, and others between them.
        var partner = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        var free = olds.Where(c => c.Attribute(OdfMarks.Number) != null).GroupBy(c => (string)c.Attribute(OdfMarks.Number)!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => new Queue<XElement>(g), StringComparer.Ordinal);
        foreach (var cell in news)
        {
            if ((string?)cell.Attribute(OdfMarks.Number) is { } number && free.TryGetValue(number, out var left) && left.Count > 0)
                partner[cell] = left.Dequeue();
        }
        var result = new List<XElement>();
        foreach (var cell in news)
        {
            if (partner.TryGetValue(cell, out var old) && owns.TryGetValue(old, out var there))
            {
                Cell(there, old, cell, master);
                result.Add(there);
                continue;
            }
            var made = Import(cell, master);
            if (result.Count > 0 && (string?)cell.Attribute(Table("style-name")) == (string?)news[result.Count - 1].Attribute(Table("style-name")))
                made.SetAttributeValue(Table("style-name"), (string?)result[^1].Attribute(Table("style-name")));
            result.Add(made);
        }
        foreach (var cell in cells)
            cell.Remove();
        own.Add(result);
    }

    /// <summary>Carries over what was changed in a cell.</summary>
    void Cell(XElement own, XElement was, XElement now, bool master)
    {
        // A cell without a style of its own has that of its row or column.
        if (own.Attribute(Table("style-name")) == null && LookOf(before, "table-cell", (string?)was.Attribute(Table("style-name")), master) != LookOf(after, "table-cell", (string?)now.Attribute(Table("style-name")), master)
            && (string?)own.Parent?.Attribute(Table("default-cell-style-name")) is { Length: > 0 } usual)
            own.SetAttributeValue(Table("style-name"), usual);
        Reform(own, was, now, master, name => name == Office("value-type") || name == Office("value") || name == Table("formula"));
        Worth(own, was, now);
        used.Add(own);
        if ((string?)was.Attribute(OdfMarks.Print) == (string?)now.Attribute(OdfMarks.Print))
            Claim(own);
        else
            Story(own, was, now, master);
    }

    /// <summary>
    /// Carries over what a cell is worth: programs show that in the cell's format, whatever its text says, and count with it. So where the text
    /// was changed the number goes with it, or goes away with what calculated it.
    /// </summary>
    void Worth(XElement own, XElement was, XElement now)
    {
        var (formula, kind, number) = (Table("formula"), Office("value-type"), Office("value"));
        var code = Docx.Wml.Own + "code";
        string? Of(XElement cell, XName name) => (string?)cell.Attribute(name);
        static string Said(XElement cell) => string.Join('\n', cell.Elements(Text("p")).Select(p => string.Concat(p.DescendantNodes().Select(n => n is XText text ? text.Value : n is XElement { Name.LocalName: "s" } ? " " : ""))));
        var (old, fresh) = (Said(was), Said(now));
        if (Of(was, formula) != Of(now, formula))
        {
            foreach (var name in new[] { formula, kind, number, code })
                own.SetAttributeValue(name, name == code && !ours ? null : Of(now, name));
            return;
        }
        var counted = Of(now, number);
        if (old == fresh && Of(was, number) == counted || Of(own, kind) is null or "string" && Of(now, formula) == null)
            return;
        if (Of(now, formula) == null)
        {
            // Nothing the document knows of calculates it any more.
            own.SetAttributeValue(formula, null);
            own.SetAttributeValue(code, null);
        }
        if (counted == null && Of(own, kind) is "float" or "currency" or "percentage" && OdfUnits.Number(Of(own, number)) is { } before)
        {
            // The new text is read as the old one has to be to come to the old number.
            var share = Of(own, kind) == "percentage" ? 100 : 1;
            double? Read(string text, CultureInfo culture)
            {
                text = text.Trim();
                var (first, last) = (text.AsSpan().IndexOfAnyInRange('0', '9'), text.AsSpan().LastIndexOfAnyInRange('0', '9'));
                if (first < 0)
                    return null;
                if (first > 0 && culture.NumberFormat.NumberDecimalSeparator == text[first - 1].ToString())
                    first--;
                var around = text[..first] + text[(last + 1)..];
                return around.Any(char.IsLetter) && !text[..first].Concat(text[(last + 1)..]).All(c => !char.IsLetter(c) || old.Contains(c, StringComparison.Ordinal)) ? null
                    : OdfCalc.Plain(text[first..(last + 1)], culture) is { } value ? (around.Contains('-', StringComparison.Ordinal) || around.Contains('−', StringComparison.Ordinal) ? -value : value) / share : null;
            }
            var usual = new[] { CultureInfo.CurrentCulture, CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo("de-DE"), CultureInfo.GetCultureInfo("fr-FR"), CultureInfo.GetCultureInfo("de-CH") };
            var spoken = usual.FirstOrDefault(c => Read(old, c) is { } value && Math.Abs(value - before) <= 0.5 * Math.Pow(10, -old.Count(char.IsAsciiDigit)) + 0.01 * Math.Abs(before)) ?? usual[0];
            if (Read(fresh, spoken) is { } value)
                counted = OdfCalc.Text(Math.Round(value, 14));
        }
        if (counted != null)
        {
            own.SetAttributeValue(number, counted);
            return;
        }
        foreach (var name in own.Attributes().Where(a => a.Name.Namespace == OdfNs.Office && a.Name.LocalName.EndsWith("value", StringComparison.Ordinal)).Select(a => a.Name).ToList())
            own.SetAttributeValue(name, null);
        own.SetAttributeValue(kind, "string");
    }
}
