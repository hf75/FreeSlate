using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;
using Bounds = FreeSlate.Xlsx.Grid;

namespace FreeSlate.Odf;

// Spreadsheets: what is drawn on their tables, what their cells are held to and called, how they print, and how they are shown.
sealed partial class OdfMerge
{
    static XName Config(string name) => OdfNs.Config + name;
    static XName Form(string name) => OdfNs.Form + name;

    /// <summary>What a table's style says of it: the page style it prints on.</summary>
    static string? PrintsOn(Side side, XElement table) =>
        (string?)side.Looks.Find("table", (string?)table.Attribute(Table("style-name")), ofMaster: false)?.Element.Attribute(Style("master-page-name")) is { Length: > 0 } name ? name : null;

    /// <summary>Finds out by what names the file has what the workbook was made of: its styles, its pages, what its cells are held to.</summary>
    void Leafed(List<Leaf> leaves)
    {
        var known = leaves.Where(l => l.Was != null).ToList();
        var likes = Likes;
        void Like(string family, string? own, string? look)
        {
            if (own != null && original.Looks.Find(family, own, ofMaster: false) != null && look != null)
                likes.TryAdd((family, false, LookOf(before, family, look, master: false)), own);
        }
        if (told!.Styles.TryGetValue(Standard, out var plain))
            likes.TryAdd(("table-cell", false, LookOf(before, "table-cell", plain, master: false)), Standard);
        // A style that says when its cells look otherwise is like none but that of such cells.
        var changing = new HashSet<string>(StringComparer.Ordinal);
        foreach (var (name, look) in told.Styles)
        {
            if (original.Looks.Chain(original.Looks.Find("table-cell", name, ofMaster: false)).Any(s => s.Element.Element(Style("map")) != null))
                changing.Add(name);
            else
                Like("table-cell", name, look);
        }
        foreach (var leaf in known)
        {
            Like("table", (string?)leaf.Own.Attribute(Table("style-name")), (string?)leaf.Was!.Attribute(Table("style-name")));
            foreach (var (owns, repeated, most, lines, family) in new[]
            {
                (ColumnsOf(leaf.Own), Table("number-columns-repeated"), Bounds.Columns, leaf.Old!.Columns, "table-column"), (RowsOf(leaf.Own), Table("number-rows-repeated"), Bounds.Rows, leaf.Old!.Rows, "table-row"),
            })
            {
                var seen = new HashSet<string>(StringComparer.Ordinal);
                var there = owns.ToList();
                var counts = Counted(there, repeated, most, rows: family == "table-row");
                for (int i = 0, line = 0; i < there.Count; i++)
                {
                    if (counts[i].Count == 0 || (string?)there[i].Attribute(Table("style-name")) is not { } style || !seen.Add(style))
                        continue;
                    while (line < lines.Count && lines[line].First + lines[line].Count <= counts[i].First)
                        line++;
                    if (line < lines.Count)
                        Like(family, style, lines[line].Style);
                }
            }
            Learnt(leaf, changing);
            var rules = leaf.Was!.Element(Calcext("conditional-formats"))?.Elements().ToList() ?? [];
            foreach (var (mine, old) in (Together(leaf.Own.Element(Calcext("conditional-formats"))?.Elements().ToList() ?? [], rules) ?? []).Zip(rules))
                Applied(mine.Count == 1 ? mine[0] : new XElement(mine[0].Name, mine.Elements()), old);
        }
    }

    /// <summary>Gives the cells of a copied sheet styles of their own where these say when they look otherwise by cells of the sheet: theirs are those of the copy.</summary>
    void Rehome(Leaf leaf)
    {
        var (from, to) = ((string?)leaf.Own.Attribute(Table("name")) ?? "", (string?)leaf.Now.Attribute(Table("name")) ?? "");
        var made = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var attribute in leaf.Own.Descendants().Attributes().Where(a => a.Name == Table("default-cell-style-name") || a.Name == Table("style-name") && a.Parent!.Name.LocalName is "table-cell" or "covered-table-cell").ToList())
        {
            if (!made.TryGetValue(attribute.Value, out var name))
            {
                name = attribute.Value;
                if (original.Looks.Find("table-cell", name, ofMaster: false) is { Automatic: true } style && style.Element.Elements(Style("map")).Any(m => Based(m) == from))
                {
                    var copy = new XElement(style.Element);
                    foreach (var map in copy.Elements(Style("map")).Where(m => Based(m) == from))
                        There(map, from, to);
                    name = Automatic(copy, master: false);
                    if (told!.Styles.TryGetValue(attribute.Value, out var look))
                        told.Styles[name] = look;
                }
                made[attribute.Value] = name;
            }
            attribute.Value = name;
        }
        foreach (var condition in leaf.Own.Elements(Calcext("conditional-formats")).Descendants().Where(e => e.HasAttributes))
            There(condition, from, to);
        // Likewise the rules cells are held to.
        made.Clear();
        foreach (var attribute in leaf.Own.Descendants().Attributes(HeldTo).ToList())
        {
            if (!made.TryGetValue(attribute.Value, out var name))
            {
                name = attribute.Value;
                if (RuleOf(original, name) is { Parent: { } holder } rule)
                {
                    var copy = new XElement(rule);
                    There(copy, from, to);
                    if ((string?)copy.Attribute(Table("condition")) != (string?)rule.Attribute(Table("condition")))
                    {
                        copy.SetAttributeValue(Table("name"), name = FreeRule(holder));
                        holder.Add(copy);
                    }
                }
                made[attribute.Value] = name;
            }
            attribute.Value = name;
        }

        static string? Based(XElement map) => (string?)map.Attribute(Style("base-cell-address")) is { } address && address.LastIndexOf('.') is > 0 and var dot
            ? address[..dot].TrimStart('$').Trim('\'').Replace("''", "'", StringComparison.Ordinal) : null;
    }

    /// <summary>Has a condition name the cells of a copied sheet instead of those of the sheet it was copied from: they are those of its own sheet, by whatever name they are called.</summary>
    static void There(XElement condition, string from, string to)
    {
        foreach (var attribute in condition.Attributes().ToList())
        {
            if (attribute.Name.LocalName == "base-cell-address" && attribute.Value.LastIndexOf('.') is > 0 and var dot)
            {
                var absolute = attribute.Value.StartsWith('$') ? "$" : "";
                attribute.Value = absolute + Called(attribute.Value[absolute.Length..dot]) + attribute.Value[dot..];
            }
            else if (attribute.Value.Contains('['))
                attribute.Value = References().Replace(attribute.Value, r => r.Value.Contains("'#", StringComparison.Ordinal) ? r.Value : SheetNames().Replace(r.Value, s => Called(s.Value)));
        }
        string Called(string sheet) => (sheet.StartsWith('\'') ? sheet[1..^1].Replace("''", "'", StringComparison.Ordinal) : sheet) == from ? OdsFormulaWriter.Quoted(to) : sheet;
    }

    // ---------------------------------------------------------------- pages

    /// <summary>Carries over what was changed in how the sheets print: the page style of the file is changed where only such sheets print on it, else they get one of their own.</summary>
    void Printed(List<Leaf> leaves)
    {
        static void Said(XElement? page, string name)
        {
            if (page != null && page.Attribute(OdfMarks.Masters) == null)
                page.SetAttributeValue(OdfMarks.Masters, name);
        }
        var asked = leaves.Select(l => (Own: l.Was != null ? PrintsOn(original, l.Own) ?? Standard : "", Was: l.Was != null ? PrintsOn(before, l.Was) : null, Now: PrintsOn(after, l.Now))).ToList();
        foreach (var (own, was, now) in asked)
        {
            if (was == null || original.Looks.MasterPage(own) == null)
                continue;
            Said(before.Looks.MasterPage(was), own);
            if (was == now)
            {
                Said(after.Looks.MasterPage(now), own);
                names.TryAdd((Master, now, false), own);
            }
        }
        foreach (var (own, was, now) in asked.Distinct().ToList())
        {
            if (was == now || now == null || names.ContainsKey((Master, now, false)) || after.Looks.MasterPage(now) is not { } fresh)
                continue;
            if (was == null || original.Looks.MasterPage(own) is not { } page || before.Looks.MasterPage(was) is not { } old)
            {
                NewPage(fresh);
                Said(fresh, names[(Master, now, false)]);
                continue;
            }
            if (asked.Exists(a => a.Own == own && a.Now != now))
            {
                var copy = new XElement(page);
                copy.SetAttributeValue(Style("name"), FreePage(own));
                copy.SetAttributeValue(Style("display-name"), null);
                page.AddAfterSelf(copy);
                page = copy;
            }
            var name = (string)page.Attribute(Style("name"))!;
            names[(Master, now, false)] = names[(Master, now, true)] = name;
            Said(fresh, name);
            PageAs([page], old, fresh);
        }
    }

    // ---------------------------------------------------------------- what cells are held to

    /// <summary>What the file calls the rules cells are held to, by the names these were written by.</summary>
    readonly Dictionary<string, string> held = new(StringComparer.Ordinal);

    /// <summary>The rules cells of the file were held to before.</summary>
    readonly HashSet<string> heldBefore = new(StringComparer.Ordinal);

    static readonly XName HeldTo = Table("content-validation-name"), Rules = Table("content-validations"), Rule = Table("content-validation");

    /// <summary>Learns from conditions of the file, and as they were written, what the file calls the looks they give.</summary>
    void Applied(XElement? own, XElement? was)
    {
        static List<(string Said, bool Shown)> Looks(XElement? from) => from == null ? []
            : [.. from.Descendants().Attributes().Where(a => a.Name == Style("apply-style-name") || a.Name == Calcext("apply-style-name") || a.Name == Calcext("style") && a.Parent!.Name.LocalName == "date-is").Select(a => (a.Value, a.Name.Namespace == OdfNs.Calcext))];
        var (mine, old) = (Looks(own), Looks(was));
        if (mine.Count != old.Count)
            return;
        for (var i = 0; i < mine.Count; i++)
        {
            var name = mine[i].Shown ? CalledAs.GetValueOrDefault(mine[i].Said) ?? mine[i].Said : mine[i].Said;
            if (original.Looks.Find("table-cell", name, ofMaster: true) != null)
                applied.TryAdd(old[i].Said, name);
        }
    }

    /// <summary>The names of the cells' common styles by what people see them called.</summary>
    Dictionary<string, string> CalledAs => shownAs ??= original.Looks.Common.Where(s => s.Family == "table-cell" && s.Element.Attribute(Style("display-name")) != null)
        .DistinctBy(s => (string)s.Element.Attribute(Style("display-name"))!).ToDictionary(s => (string)s.Element.Attribute(Style("display-name"))!, s => s.Name, StringComparer.Ordinal);
    Dictionary<string, string>? shownAs;

    /// <summary>Learns from the cells of a table what the file calls the rules they are held to, and the styles that say when they look otherwise.</summary>
    void Learnt(Leaf leaf, HashSet<string> changing)
    {
        var ruled = original.Body.Element(Rules) != null;
        if (!ruled && changing.Count == 0)
            return;
        var owns = RowsOf(leaf.Own).ToList();
        var counts = Counted(owns, Table("number-rows-repeated"), Bounds.Rows, rows: true);
        var lines = leaf.Old!.Rows;
        for (int i = 0, line = 0; i < owns.Count; i++)
        {
            var cells = CellsOf(owns[i]).ToList();
            if (!cells.Exists(c => c.Attribute(HeldTo) != null || (string?)c.Attribute(Table("style-name")) is { } look && changing.Contains(look)))
                continue;
            heldBefore.UnionWith(cells.Select(c => (string?)c.Attribute(HeldTo)).OfType<string>());
            while (line < lines.Count && lines[line].First + lines[line].Count <= counts[i].First)
                line++;
            if (line == lines.Count || counts[i].Count == 0)
                break;
            var places = Counted(cells, Table("number-columns-repeated"), Bounds.Columns);
            var olds = Cells(lines[line].Cells);
            for (int c = 0, w = 0; c < cells.Count; c++)
            {
                var (name, style) = ((string?)cells[c].Attribute(HeldTo), (string?)cells[c].Attribute(Table("style-name")));
                if (name == null && (style == null || !changing.Contains(style)) || places[c].Count == 0)
                    continue;
                while (w < olds.Count && olds[w].First + olds[w].Count <= places[c].First)
                    w++;
                if (w == olds.Count)
                    break;
                if (name != null && (string?)olds[w].At.Attribute(HeldTo) is { } said)
                    held.TryAdd(said, name);
                if (style != null && changing.Contains(style) && olds[w].Style is { } shown && Likes.TryAdd(("table-cell", false, LookOf(before, "table-cell", shown, master: false)), style))
                    Applied(original.Looks.Chain(original.Looks.Find("table-cell", style, ofMaster: false)).FirstOrDefault(s => s.Element.Element(Style("map")) != null)?.Element, before.Looks.Find("table-cell", shown, ofMaster: false)?.Element);
            }
        }
    }

    /// <summary>What the rule cells are held to now is called in the file: a new one is put into it, made of the one there was where that is known.</summary>
    /// <param name="own">What the file calls the one there was, and what it was written by.</param>
    string HeldBy(Leaf leaf, string? own, string? was, string now)
    {
        if (held.TryGetValue(now, out var known))
            return known;
        if (RuleOf(after, now) is not { } fresh)
            return held[now] = now;
        XElement made;
        if (RuleOf(original, own) is { } mine && RuleOf(before, was) is { } old)
        {
            made = new XElement(mine);
            Carry(made, old, fresh, master: false, name => name == Table("name"));
            if (leaf.Now.Attribute(Table("name")) is { } to && leaf.Was?.Attribute(Table("name")) is { } from && leaf.Lines.Origin is { Copied: true })
                There(made, from.Value, to.Value);
        }
        else
            made = Import(fresh, master: false);
        var holder = original.Body.Element(Rules);
        if (holder == null)
            Enter(original.Body, holder = new XElement(Rules), Book);
        made.SetAttributeValue(Table("name"), held[now] = FreeRule(holder));
        holder.Add(made);
        return held[now];
    }

    static XElement? RuleOf(Side side, string? name) => name == null ? null : side.Body.Element(Rules)?.Elements(Rule).FirstOrDefault(r => (string?)r.Attribute(Table("name")) == name);

    /// <summary>A name none of the rules has.</summary>
    static string FreeRule(XElement holder)
    {
        var taken = holder.Elements(Rule).Select(r => (string?)r.Attribute(Table("name"))).ToHashSet(StringComparer.Ordinal);
        var number = taken.Count;
        string free;
        do
            free = "val" + Say(++number);
        while (taken.Contains(free));
        return free;
    }

    /// <summary>Takes out the rules no cell is held to any more.</summary>
    void Unheld()
    {
        if (original.Body.Element(Rules) is not { } holder)
            return;
        var now = original.Body.Descendants().Attributes(HeldTo).Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        holder.Elements(Rule).Where(r => (string?)r.Attribute(Table("name")) is { } name && heldBefore.Contains(name) && !now.Contains(name)).ToList().ForEach(r => r.Remove());
        if (!holder.HasElements && heldBefore.Count > 0)
            holder.Remove();
    }

    // ---------------------------------------------------------------- what is drawn

    /// <summary>Has the numbers of shapes mean those of this table: a copy of it has the same.</summary>
    void Renumber(Leaf leaf)
    {
        foreach (var (table, side) in new[] { (leaf.Own, original), (leaf.Was, before) })
        {
            foreach (var element in table?.Descendants() ?? [])
            {
                if ((string?)element.Attribute(OdfMarks.Number) is { } number)
                    side.Numbered[number] = element;
            }
        }
        foreach (var element in leaf.Now.Descendants())
        {
            if ((string?)element.Attribute(OdfMarks.Number) is { } number)
                owners[number] = element;
        }
    }

    /// <summary>Which line of the file one is; -1 for a new one.</summary>
    static int Back((int First, int From)[] trail, int line)
    {
        var at = trail.Length - 1;
        while (at > 0 && trail[at].First > line)
            at--;
        return trail[at].From < 0 ? -1 : trail[at].From + line - trail[at].First;
    }

    static readonly XName[] Ending = [Table("end-cell-address"), Table("end-x"), Table("end-y")];

    /// <summary>
    /// The cell of the file a drawing hangs on; null for one that hangs on none. It need not be the one the workbook has it hang on: that takes the corner of what is turned as
    /// if it were not, and a cell for the place of what lies further from its corner than it reaches.
    /// </summary>
    static (int Row, int Column)? Held(Leaf leaf, XElement own)
    {
        if (own.Ancestors().FirstOrDefault(e => e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-cell" or "covered-table-cell") is not { Parent: { } line } cell)
            return null;
        if (leaf.Starts == null)
        {
            var rows = RowsOf(leaf.Own).ToList();
            leaf.Starts = rows.Zip(Counted(rows, Table("number-rows-repeated"), Bounds.Rows, rows: true)).ToDictionary(r => r.First, r => r.Second.First);
        }
        var cells = Counted(cell.ElementsBeforeSelf().Where(e => e.Name.LocalName is "table-cell" or "covered-table-cell"), Table("number-columns-repeated"), Bounds.Columns);
        return leaf.Starts.TryGetValue(line, out var row) ? (row, cells.Count == 0 ? 0 : cells[^1].First + cells[^1].Count) : null;
    }

    /// <summary>Where a line of the file is now; -1 for one that is gone.</summary>
    static int Ahead((int First, int From)[] trail, int line)
    {
        for (var i = 0; i < trail.Length; i++)
        {
            var end = i + 1 < trail.Length ? trail[i + 1].First - trail[i].First : int.MaxValue;
            if (trail[i].From >= 0 && line >= trail[i].From && line - trail[i].From < end)
                return trail[i].First + line - trail[i].From;
        }
        return -1;
    }

    /// <summary>Says the place of a line, or of all that is grouped, from a point that lies elsewhere.</summary>
    static void Shift(XElement own, double across, double down)
    {
        if (own.Name == Draw("g"))
        {
            foreach (var each in own.Elements().Where(e => e.Name == Draw("g") || e.Attributes().Any(a => Spots.Contains(a.Name))))
                Shift(each, across, down);
            return;
        }
        var unit = UnitOf(own);
        void By(string name, double by, bool always = false)
        {
            if (OdfUnits.Points((string?)own.Attribute(Svg(name))) is var at && (at != null || always))
                own.SetAttributeValue(Svg(name), Measured((at ?? 0) + by, unit));
        }
        if (own.Attribute(Svg("x1")) != null)
        {
            foreach (var end in new[] { "1", "2" })
            {
                By("x" + end, across);
                By("y" + end, down);
            }
        }
        else if ((string?)own.Attribute(Draw("transform")) is { Length: > 0 } turned)
            own.SetAttributeValue(Draw("transform"), Pushed(turned, across, down, unit));
        else
        {
            By("x", across, always: true);
            By("y", down, always: true);
        }
    }

    /// <summary>
    /// Says anew in which cell a drawing ends, by its place and its size as the file says them: it may be turned, leant or mirrored there in another way than the workbook
    /// says it, and columns and rows may be larger by parts of a pixel, while LibreOffice stretches it to that place.
    /// </summary>
    static XElement Ended(Leaf leaf, XElement drawn, (int Row, int Column)? cell)
    {
        if (cell is not { } from || drawn.DescendantsAndSelf().FirstOrDefault(e => e.Attribute(Ending[0]) != null) is not { } own)
            return drawn;
        double? Said(string name) => OdfUnits.Points((string?)own.Attribute(Svg(name)));
        var turn = OdfMatrix.Parse((string?)own.Attribute(Draw("transform")) ?? "");
        (double X, double Y) corner;
        if (Said("width") is { } width && Said("height") is { } height)
        {
            var (left, top) = turn.Apply(Said("x") ?? 0, Said("y") ?? 0);
            corner = (left + width, top + height);
        }
        else if (Said("x1") is { } x1 && Said("y1") is { } y1 && Said("x2") is { } x2 && Said("y2") is { } y2)
        {
            var (one, other) = (turn.Apply(x1, y1), turn.Apply(x2, y2));
            corner = (Math.Max(one.X, other.X), Math.Max(one.Y, other.Y));
        }
        else
            return drawn;
        if (leaf.Lines.Reach?.Invoke(from, corner.X, corner.Y) is { } end)
        {
            var unit = UnitOf(own);
            own.SetAttributeValue(Ending[0], end.Cell);
            own.SetAttributeValue(Ending[1], Measured(end.Across, unit));
            own.SetAttributeValue(Ending[2], Measured(end.Down, unit));
        }
        return drawn;
    }

    /// <summary>What a drawing is measured by, beside what says its <see cref="Ending"/> across and down.</summary>
    static readonly XName[] Sizing = [Draw("transform"), Svg("width"), Svg("height")];

    /// <summary>What says in which cell a drawing ends, and how far it reaches into that.</summary>
    static string?[] EndOf(XElement shape) => Array.ConvertAll(Ending, e => (string?)shape.Attribute(e));

    /// <summary>
    /// Whether the workbook has a drawing of another width, or height, than the file says: that of its cells, which LibreOffice takes as well (measured, over hidden rows, too).
    /// </summary>
    static bool[] Loose(XElement own, XElement was)
    {
        return Array.ConvertAll(Sizing, s => own.Attribute(Sizing[0]) == null && OdfUnits.Points((string?)own.Attribute(s)) is { } one
            && OdfUnits.Points((string?)was.Attribute(s)) is { } other && Math.Abs(one - other) > 1.5);
    }

    /// <summary>
    /// Says anew where a drawing of the file ends, that has become another or whose cells have. An end that went along with its cells stays as the file says it, which may be a
    /// little beside the size it says; and so does, where only rows changed, the end across the columns, and the other way round. A size the file is wrong about becomes the workbook's.
    /// </summary>
    /// <param name="said">Its end as the file says it, in the cells of today, like that before.</param>
    static void Finished(Leaf leaf, XElement own, string?[] said, XElement was, XElement now, (int Row, int Column)? cell, bool moved, bool[] loose)
    {
        var unit = UnitOf(own);
        for (var i = 1; i < 3; i++)
        {
            if (loose[i] && OdfUnits.Points((string?)now.Attribute(Sizing[i])) is { } points)
                own.SetAttributeValue(Sizing[i], Measured(points, unit));
        }
        Ended(leaf, own, cell);
        string?[] made = EndOf(own), before = EndOf(was), after = EndOf(now);
        static Match Corner(string?[] end) => Cornered().Match(end[0] ?? "");
        var (held, worked, first, second) = (Corner(said), Corner(made), Corner(before), Corner(after));
        if (!held.Success || !worked.Success || !first.Success || !second.Success)
            return;
        var address = worked.Groups[1].Value;
        for (var i = 1; i < 3; i++)
        {
            string Line(Match end) => end.Groups[i + 1].Value.TrimStart('$');
            var along = Line(held) == Line(first) && OdfUnits.Points(said[i]) is { } one && OdfUnits.Points(before[i]) is { } other && Math.Abs(one - other) < 0.05;
            if ((along || !moved) && Line(first) == Line(second) && before[i] == after[i])
            {
                address += held.Groups[i + 1].Value;
                own.SetAttributeValue(Ending[i], said[i]);
            }
            else if (loose[i] && now.Attribute(Sizing[0]) == null && OdfUnits.Points(after[i]) is { } points)
            {
                address += second.Groups[i + 1].Value;
                own.SetAttributeValue(Ending[i], Measured(points, unit));
            }
            else
                address += worked.Groups[i + 1].Value;
        }
        own.SetAttributeValue(Ending[0], address);
    }

    /// <summary>The address of a cell: its sheet, its column, its row, with the signs that fix them.</summary>
    [GeneratedRegex(@"^(.*?)(\$?[A-Za-z]{1,3})(\$?[0-9]+)$", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
    private static partial Regex Cornered();

    /// <summary>Carries over what was changed in what is drawn on a sheet. What comes new to cells, or to others than before, is put there with these.</summary>
    void Drawn(Leaf leaf)
    {
        var shapes = Table("shapes");
        var (olds, news) = (ShapesIn(leaf.Was?.Element(shapes) ?? new XElement(shapes)).ToList(), ShapesIn(leaf.Now.Element(shapes) ?? new XElement(shapes)).ToList());
        if (olds.Count == 0 && news.Count == 0)
            return;
        static string? Number(XElement e) => (string?)e.Attribute(OdfMarks.Number);
        static XElement Whole(XElement shape) => shape.Parent is { } around && around.Name == Draw("a") ? around : shape;
        static (int Row, int Column)? Cell(XElement e) => (int?)e.Attribute(OdsTold.Row) is { } row && (int?)e.Attribute(OdsTold.Column) is { } column ? (row, column) : null;
        // Several shapes may stand for one of the file: the first has its number.
        var was = olds.Where(o => Number(o) != null).GroupBy(o => Number(o)!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        var now = news.Where(o => Number(o) != null).GroupBy(o => Number(o)!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        var trail = leaf.Lines.Origin;
        bool Same(XElement one, XElement other) => Canon(one, before, master: false) == Canon(other, after, master: false);
        void Stand(XElement made, (int Row, int Column)? cell)
        {
            if (made.Parent != null)
                made.Remove();
            if (cell is { } at)
            {
                if (!leaf.Hangs.TryGetValue(at.Row, out var line))
                    leaf.Hangs[at.Row] = line = [];
                if (!line.TryGetValue(at.Column, out var there))
                    line[at.Column] = there = [];
                there.Add(made);
                return;
            }
            var holder = leaf.Own.Element(shapes);
            if (holder == null)
                Enter(leaf.Own, holder = new XElement(shapes), Leaves);
            holder.Add(made);
        }
        // The order they lie in is said by numbers: all anew where it is another.
        static string? Order(IEnumerable<XElement> shapes) => string.Join(' ', shapes.Select(s => Number(s) + ":" + (string?)s.Attribute(Draw("z-index"))));
        static bool Unseen(XElement shape) => (string?)shape.Attribute(OdfNs.DrawOoo + "display") == "none";
        var layered = Order(olds) != Order(news);
        var done = new HashSet<string>(StringComparer.Ordinal);
        foreach (var shape in news)
        {
            var number = Number(shape);
            if (number == null || !was.TryGetValue(number, out var old) || !original.Numbered.TryGetValue(number, out var own))
            {
                Stand(Ended(leaf, Import(Whole(shape), master: false), Cell(shape)), Cell(shape));
                continue;
            }
            if (!done.Add(number))
                continue;
            var fresh = now[number];
            var (before1, after1) = (Cell(old[0]), Cell(shape));
            var moved = (before1, after1) switch
            {
                (null, null) => false,
                ({ } from, { } to) => trail == null || Back(trail.Rows, to.Row) != from.Row || Back(trail.Columns, to.Column) != from.Column,
                _ => true,
            };
            var spots = old.Count == 1 && fresh.Count == 1 && Spots.Any(s => (string?)old[0].Attribute(s) != (string?)shape.Attribute(s));
            // Its own cell may be another, and go without the one the workbook has it on.
            var held = before1 != null ? Held(leaf, own) : null;
            var (loose, said) = (Loose(own, old[0]), EndOf(own));
            (int, int)? stands = held is { } mine && trail != null && Ahead(trail.Rows, mine.Row) is >= 0 and var row && Ahead(trail.Columns, mine.Column) is >= 0 and var column ? (row, column) : null;
            moved |= held != null && stands == null;
            // What was hidden, with the row or column it stands in perhaps, and is to be seen now goes to the cell the workbook has it on.
            moved |= held != null && held != after1 && Unseen(old[0]) && !Unseen(shape);
            var simple = own.Name != Draw("g") && own.Attribute(Svg("x1")) == null;
            if (held is { } hangs && before1 is { } counted && hangs != counted && leaf.Old?.Corner is { } corner)
            {
                var (one, other) = (corner(hangs), corner(counted));
                var (across, down) = (one.Across - other.Across, one.Down - other.Down);
                // Where what lies between the two has become larger or smaller, only the one the workbook has it on took it along.
                if (stands is { } first && after1 is { } second && leaf.Lines.Corner is { } fresher)
                {
                    (one, other) = (fresher(first), fresher(second));
                    moved |= Math.Abs(one.Across - other.Across - across) > 0.05 || Math.Abs(one.Down - other.Down - down) > 0.05;
                }
                if ((moved || spots) && !simple)
                    Shift(own, across, down);
            }
            if (old.Count == fresh.Count && old.Zip(fresh).All(p => Same(p.First, p.Second)))
            {
                if (moved)
                {
                    if (simple)
                        Move(own, old[0], shape);
                    Stand(Whole(own), after1);
                }
            }
            else
            {
                Paragraphed(own, old[0], shape);
                if (old.Count == 1 && fresh.Count == 1 && Shape(own, old[0], shape, leaf.Own))
                {
                    if (moved && !spots && simple)
                        Move(own, old[0], shape);
                    if (moved || spots)
                        Stand(Whole(own), after1);
                }
                else
                {
                    Whole(own).Remove();
                    foreach (var each in fresh)
                        Stand(Ended(leaf, Import(Whole(each), master: false), Cell(each)), Cell(each));
                    continue;
                }
            }
            // Its end went along with the cells before: what is still another is said as a whole, for the file may say the same edge between two cells of the other one.
            var ended = Ending.Any(e => (string?)old[0].Attribute(e) != (string?)shape.Attribute(e));
            foreach (var name in ended ? Ending : [])
                own.SetAttributeValue(name, (string?)shape.Attribute(name));
            if (moved || spots || ended)
                Finished(leaf, own, said, old[0], shape, moved || spots ? after1 : stands, moved, loose);
            // What was hidden only with the cell it stood in says so itself in another one.
            if ((moved || spots) && Unseen(shape) && (string?)own.Attribute(OdfNs.DrawOoo + "display") is not ("none" or "printer"))
                own.SetAttributeValue(OdfNs.DrawOoo + "display", "none");
            if (layered)
                own.SetAttributeValue(Draw("z-index"), (string?)shape.Attribute(Draw("z-index")));
        }
        foreach (var (number, _) in was)
        {
            if (!now.ContainsKey(number) && original.Numbered.TryGetValue(number, out var own) && own.Parent != null)
                Whole(own).Remove();
        }
        if (leaf.Own.Element(shapes) is { HasElements: false } empty && leaf.Was?.Element(shapes) != null)
            empty.Remove();
    }

    /// <summary>Gives the paragraphs of a shape numbers, by which those that are still there are found again.</summary>
    void Paragraphed(XElement own, XElement was, XElement now)
    {
        static List<XElement> In(XElement shape) => [.. shape.Descendants().Where(Paragraph)];
        var (mine, olds, news) = (In(own), In(was), In(now));
        if (mine.Count != olds.Count || olds.Count == 0)
            return;
        var name = "p" + (string?)own.Attribute(OdfMarks.Number) + ".";
        // From both ends what says the same; what is left between them in its order.
        string[] first = [.. olds.Select(p => Canon(p, before, master: false))], second = [.. news.Select(p => Canon(p, after, master: false))];
        var (head, tail) = (0, 0);
        while (head < first.Length && head < second.Length && first[head] == second[head])
            head++;
        while (tail < first.Length - head && tail < second.Length - head && first[^(tail + 1)] == second[^(tail + 1)])
            tail++;
        void Number(XElement element, int index, Dictionary<string, XElement> known)
        {
            element.SetAttributeValue(OdfMarks.Number, name + Say(index));
            known[name + Say(index)] = element;
        }
        for (var i = 0; i < olds.Count; i++)
        {
            Number(mine[i], i, original.Numbered);
            Number(olds[i], i, before.Numbered);
        }
        for (var i = 0; i < news.Count; i++)
        {
            if (i >= news.Count - tail)
                Number(news[i], i - news.Count + olds.Count, owners);
            else if (i < olds.Count - tail)
                Number(news[i], i, owners);
        }
    }

    // ---------------------------------------------------------------- controls

    /// <summary>Carries over what was changed in the controls of a sheet, which stand in its form, and are named there by what is drawn.</summary>
    void Formed(Leaf leaf)
    {
        var name = Draw("control");
        List<XElement> Controls(XElement? table) => [.. table?.Element(Table("shapes"))?.Descendants(name) ?? []];
        var (olds, news) = (Controls(leaf.Was), Controls(leaf.Now));
        if (olds.Count == 0 && news.Count == 0)
            return;
        static XElement? Field(XElement? table, string? id) => string.IsNullOrEmpty(id) ? null
            : table?.Element(Office("forms"))?.Descendants().FirstOrDefault(e => (string?)e.Attribute(Form("id")) == id || (string?)e.Attribute(OdfNs.Xml + "id") == id);
        XElement? Known(XElement shape, Side side) => (string?)shape.Attribute(OdfMarks.Number) is { } number ? side.Numbered.GetValueOrDefault(number) is { } found && found.Name == name ? found : null : null;
        foreach (var shape in news)
        {
            var field = Field(leaf.Now, (string?)shape.Attribute(name));
            if (Known(shape, original) is { } own && Known(shape, before) is { } was && Field(leaf.Own, (string?)own.Attribute(name)) is { } mine && Field(leaf.Was, (string?)was.Attribute(name)) is { } old
                && field != null && field.Name == old.Name)
            {
                Carry(mine, old, field, master: false, a => a == Form("id"));
                var id = (string?)own.Attribute(name);
                shape.SetAttributeValue(name, id);
                was.SetAttributeValue(name, id);
                continue;
            }
            if (field == null)
                continue;
            var forms = leaf.Own.Element(Office("forms"));
            if (forms == null)
                Enter(leaf.Own, forms = new XElement(Office("forms"), field.Ancestors(Office("forms")).First().Attributes()), Leaves);
            var form = forms.Element(Form("form"));
            if (form == null)
                forms.Add(form = new XElement(Form("form"), field.Parent!.Attributes()));
            var made = Import(field, master: false);
            string free;
            var number = original.Ids.Count;
            do
                free = "control" + Say(++number);
            while (usedIds.Contains(free) || !newIds.Add(free));
            made.SetAttributeValue(Form("id"), free);
            made.SetAttributeValue(OdfNs.Xml + "id", free);
            form.Add(made);
            shape.SetAttributeValue(name, free);
        }
        var left = news.Select(s => (string?)s.Attribute(OdfMarks.Number)).ToHashSet();
        foreach (var shape in olds.Where(o => !left.Contains((string?)o.Attribute(OdfMarks.Number))))
        {
            if (Known(shape, original) is { } own)
                Field(leaf.Own, (string?)own.Attribute(name))?.Remove();
        }
    }

    // ---------------------------------------------------------------- conditions and sparklines

    /// <summary>Carries over what was changed in the conditions under which cells look otherwise, as LibreOffice says them beside the styles.</summary>
    void Conditions(Leaf leaf) => Groups(leaf, Calcext("conditional-formats"));

    /// <summary>Carries over what was changed in the small charts in cells.</summary>
    void Sparked(Leaf leaf) => Groups(leaf, Calcext("sparkline-groups"));

    void Groups(Leaf leaf, XName name)
    {
        var (own, was, now) = (leaf.Own.Element(name), leaf.Was?.Element(name), leaf.Now.Element(name));
        if (was == null && now == null || was != null && now != null && Canon(was, before, master: false) == Canon(now, after, master: false))
            return;
        var (olds, news) = (was?.Elements().ToList() ?? [], now?.Elements().ToList() ?? []);
        var mine = own?.Elements().ToList() ?? [];
        // Those the workbook could not take stay where they are.
        var together = own == null ? null : Together(mine, olds);
        var staying = new HashSet<XElement>(together == null ? [] : mine.Except(together.SelectMany(t => t)));
        if (news.Count == 0 && staying.Count == 0)
        {
            own?.Remove();
            return;
        }
        List<XElement> made = [];
        if (together != null)
        {
            // Those that are still there are found by what they say; where as many are there as before, by their places.
            string[] first = [.. olds.Select(e => Canon(e, before, master: false))], second = [.. news.Select(e => Canon(e, after, master: false))];
            var from = new int[news.Count];
            var taken = new bool[olds.Count];
            for (var i = 0; i < news.Count; i++)
            {
                from[i] = Array.FindIndex(first, s => s == second[i]);
                if (from[i] >= 0 && taken[from[i]])
                    from[i] = Array.FindIndex(first, from[i] + 1, s => s == second[i]);
                if (from[i] >= 0)
                    taken[from[i]] = true;
            }
            for (var i = 0; i < news.Count && news.Count == olds.Count; i++)
            {
                if (from[i] < 0 && !taken[i])
                    (from[i], taken[i]) = (i, true);
            }
            for (var i = 0; i < news.Count; i++)
            {
                var kept = from[i] < 0 ? [] : together[from[i]];
                // A rule more or less where they stand in several groups: which it would be one of cannot be told.
                if (kept.Count == 0 || kept.Count > 1 && olds[from[i]].Elements().Count() != news[i].Elements().Count())
                {
                    made.Add(Shown(Import(news[i], master: false)));
                    continue;
                }
                if (first[from[i]] != second[i])
                {
                    var at = 0;
                    foreach (var group in kept)
                    {
                        var count = kept.Count > 1 ? group.Elements().Count() : int.MaxValue;
                        Carry(group, Part(olds[from[i]], at, count), Part(news[i], at, count), master: false);
                        at += count;
                    }
                }
                made.Add(Shown(kept[0]));
                staying.UnionWith(kept.Skip(1));
            }
        }
        else
            made.AddRange(news.Select(e => Shown(Import(e, master: false))));
        var there = made.ToHashSet();
        for (var i = 0; i < mine.Count; i++)
        {
            if (!staying.Contains(mine[i]))
                continue;
            var last = i - 1;
            while (last >= 0 && !there.Contains(mine[last]))
                last--;
            made.Insert(last < 0 ? 0 : made.IndexOf(mine[last]) + 1, mine[i]);
            there.Add(mine[i]);
        }
        if (own == null)
            Enter(leaf.Own, own = new XElement(name), Leaves);
        if (!own.Elements().SequenceEqual(made))
        {
            own.Elements().Remove();
            own.Add(made);
        }

        static XElement Part(XElement group, int first, int count) => count == int.MaxValue ? group : new(group.Name, group.Attributes(), group.Elements().Skip(first).Take(count));

        // These name a style as it is shown, not as it is called in the file.
        XElement Shown(XElement group)
        {
            foreach (var attribute in group.DescendantsAndSelf().Attributes().Where(a => a.Name == Calcext("apply-style-name") || a.Name == Calcext("style") && a.Parent!.Name.LocalName == "date-is").ToList())
            {
                if (OwnStyle("table-cell", attribute.Value, master: true)?.Element.Attribute(Style("display-name")) is { Value.Length: > 0 } shown)
                    attribute.Value = shown.Value;
            }
            return group;
        }
    }

    /// <summary>
    /// The groups of a file beside each that is told of it, found by the cells they are for where there are more: the rules for the same cells may stand in several groups, which the workbook has as
    /// one, and some it could not take. Null where they cannot be told apart.
    /// </summary>
    static List<List<XElement>>? Together(List<XElement> mine, List<XElement> olds)
    {
        if (mine.Count == olds.Count)
            return mine.ConvertAll(m => new List<XElement> { m });
        var there = mine.ToLookup(Meant);
        var found = olds.ConvertAll(o => there[Meant(o)].ToList());
        if (found.Exists(f => f.Count == 0) || found.Select(f => f[0]).Distinct().Count() < found.Count)
            return null;
        for (var i = 0; i < found.Count; i++)
        {
            if (found[i].Count == 1)
                continue;
            // Those whose rules follow one another as they are told; the workbook could not take the others.
            var rules = olds[i].Elements().Select(e => e.Name).ToList();
            var (at, taken) = (0, new List<XElement>());
            foreach (var group in found[i])
            {
                var names = group.Elements().Select(e => e.Name).ToList();
                if (names.Count > 0 && at + names.Count <= rules.Count && names.SequenceEqual(rules.GetRange(at, names.Count)))
                {
                    taken.Add(group);
                    at += names.Count;
                }
            }
            found[i] = at == rules.Count ? taken : [found[i][0]];
        }
        return found;

        // The cells a group is for, however they are said.
        static string Meant(XElement group) => string.Join(' ', group.DescendantsAndSelf().Attributes().Where(a => a.Name == Calcext("target-range-address") || a.Name == Calcext("cell-address"))
            .SelectMany(a => a.Value.Replace("$", "", StringComparison.Ordinal).Split(' ', StringSplitOptions.RemoveEmptyEntries))
            .Select(r => string.Join(':', r.Split(':').Select(c => c[(c.LastIndexOf('.') + 1)..]).Distinct())).Order(StringComparer.Ordinal));
    }

    // ---------------------------------------------------------------- names, filters, pivot tables

    /// <summary>Carries over what was changed in the names of cells and expressions, those of the workbook or of a sheet.</summary>
    void Named(XElement own, XElement? was, XElement now) => Kept(own, was, now, Table("named-expressions"), CallOf, (mine, old, fresh) =>
    {
        // A name counts from a cell of its own: with what it stands for goes from where.
        static string Said(XElement e) => (string?)e.Attribute(Table("cell-range-address")) ?? (string?)e.Attribute(Table("expression")) ?? "";
        var hidden = OdfNs.Loext + "hidden";
        if (Said(old) == Said(fresh) && old.Name == fresh.Name && (string?)old.Attribute(hidden) == (string?)fresh.Attribute(hidden))
            return;
        mine.Name = fresh.Name;
        foreach (var name in new[] { Table("cell-range-address"), Table("expression"), Table("base-cell-address"), hidden })
            mine.SetAttributeValue(name, (string?)fresh.Attribute(name));
        // LibreOffice says of a range that is not listed that it may be used as "hidden".
        var usable = Table("range-usable-as");
        if (((string?)mine.Attribute(usable))?.Split(' ', StringSplitOptions.RemoveEmptyEntries) is { } uses && (uses.Contains("hidden") || mine.Name == Table("named-expression")))
            mine.SetAttributeValue(usable, mine.Name != Table("named-expression") && uses.Where(u => u != "hidden").ToArray() is { Length: > 0 } others ? string.Join(' ', others) : null);
    });

    /// <summary>What a name is called: LibreOffice keeps those Excel has of its own, like that of the range that prints, as they stand in a workbook.</summary>
    static string? CallOf(XElement e) => (string?)e.Attribute(Table("name")) is { } name && name.StartsWith("_xlnm.", StringComparison.Ordinal) ? name[6..] : (string?)e.Attribute(Table("name"));

    /// <summary>Carries over what was changed in the ranges with filters: where their data come from stays, and what is reckoned for their groups.</summary>
    void Ranges(XElement own, XElement was, XElement now)
    {
        // Those without a name are the filters of the sheets: the file may have a name for them all the same.
        static string? Address(XElement e) => ((string?)e.Attribute(Table("target-range-address")))?.Replace("$", "", StringComparison.Ordinal);
        var unnamed = new[] { was, now }.SelectMany(e => e.Elements(Table("database-ranges")).Elements()).Where(e => e.Attribute(Table("name")) == null).Select(Address).OfType<string>().ToHashSet(StringComparer.Ordinal);
        string? Key(XElement e, bool mine)
        {
            var name = (string?)e.Attribute(Table("name"));
            if (name != null && !(mine && Address(e) is { } there && unnamed.Contains(there) && name.StartsWith("__Anonymous", StringComparison.Ordinal)))
                return name;
            return Address(e) is { } at && at.LastIndexOf(':') is var colon && colon < 0 ? "\u0001" + at : "\u0001" + Address(e)![..Address(e)!.LastIndexOf('.', Math.Max(Address(e)!.LastIndexOf(':'), 0))];
        }
        Kept(own, was, now, Table("database-ranges"), e => Key(e, e.Parent?.Parent == own), (mine, old, fresh) =>
        {
            Reform(mine, old, fresh, master: false, name => name == Table("name"));
            // What it lets through, and how it was sorted last: behind where the data come from, before what is reckoned for its groups.
            foreach (var name in new[] { Table("filter"), Table("sort") })
            {
                var (first, second) = (old.Element(name), fresh.Element(name));
                if (first == null && second == null || first != null && second != null && Canon(first, before, master: false) == Canon(second, after, master: false))
                    continue;
                mine.Elements(name).Remove();
                if (second == null)
                    continue;
                var made = Import(second, master: false);
                if (mine.Elements().LastOrDefault(e => e.Name.LocalName is var there && (there.StartsWith("database-source", StringComparison.Ordinal) || there == "filter")) is { } earlier)
                    earlier.AddAfterSelf(made);
                else
                    mine.AddFirst(made);
            }
        });
    }

    /// <summary>Carries over what was changed in the pivot tables.</summary>
    void Pilots(XElement own, XElement was, XElement now) => Kept(own, was, now, Table("data-pilot-tables"), e => (string?)e.Attribute(Table("name")), (mine, old, fresh) =>
    {
        Reform(mine, old, fresh, master: false);
        foreach (var name in old.Elements().Concat(fresh.Elements()).Select(e => e.Name).Distinct().ToList())
        {
            var (first, second) = (old.Elements(name).ToList(), fresh.Elements(name).ToList());
            if (first.Count == second.Count && first.Zip(second).All(p => Canon(p.First, before, master: false) == Canon(p.Second, after, master: false)))
                continue;
            var there = mine.Elements(name).ToList();
            // Where the records come from is one thing, how they are arranged another.
            if (first is [var one] && second is [var other] && there is [var single])
            {
                Carry(single, one, other, master: false);
                continue;
            }
            var made = second.Select(e => Import(e, master: false)).ToList();
            if (there.Count > 0)
                there[0].AddBeforeSelf(made);
            else
                mine.Add(made);
            there.Remove();
        }
    });

    /// <summary>Carries over what was changed among things that have names, which stand in a holder of their own: new ones come behind the others, and those that have gone are taken out.</summary>
    /// <param name="change">Carries over what was changed in one of them.</param>
    void Kept(XElement own, XElement? was, XElement now, XName holder, Func<XElement, string?> key, Action<XElement, XElement, XElement> change)
    {
        var (first, second) = (was?.Element(holder), now.Element(holder));
        if (first == null && second == null || first != null && second != null && Canon(first, before, master: false) == Canon(second, after, master: false))
            return;
        static Dictionary<string, XElement> Keyed(XElement? holder, Func<XElement, string?> key)
        {
            var result = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
            // Several may have the same name, as copies of pivot tables on other sheets.
            foreach (var e in holder?.Elements() ?? [])
            {
                var name = key(e) ?? "";
                for (var i = 0; !result.TryAdd(i == 0 ? name : name + "\u0001" + Say(i), e); i++)
                {
                }
            }
            return result;
        }
        var there = own.Element(holder);
        var (mine, olds, news) = (Keyed(there, key), Keyed(first, key), Keyed(second, key));
        foreach (var (name, fresh) in news)
        {
            var known = mine.GetValueOrDefault(name);
            if (known != null && olds.TryGetValue(name, out var old))
            {
                if (Canon(old, before, master: false) != Canon(fresh, after, master: false))
                    change(known, old, fresh);
                continue;
            }
            // One the file has though the workbook had none stands for what could not be read.
            if (olds.TryGetValue(name, out var same) && Canon(same, before, master: false) == Canon(fresh, after, master: false))
                continue;
            if (there == null)
                Enter(own, there = new XElement(holder), own.Name == Table("table") ? Leaves : Book);
            var made = Import(fresh, master: false);
            if (known != null)
                known.ReplaceWith(made);
            else
                there.Add(made);
        }
        foreach (var name in olds.Keys.Where(k => !news.ContainsKey(k)))
            mine.GetValueOrDefault(name)?.Remove();
        if (there is { HasElements: false } && mine.Count > 0 && holder != Table("named-expressions"))
            there.Remove();
    }

    /// <summary>Carries over what was changed in how the workbook calculates.</summary>
    void Counting(XElement own, XElement was, XElement now)
    {
        var name = Table("calculation-settings");
        if (now.Element(name) is not { } second || was.Element(name) is not { } first || Canon(first, before, master: false) == Canon(second, after, master: false))
            return;
        var there = own.Element(name);
        if (there == null)
            Enter(own, there = new XElement(name), Book);
        Carry(there, first, second, master: false);
    }

    // ---------------------------------------------------------------- how it is shown

    /// <summary>Carries over what was changed in how the window shows the sheets.</summary>
    void Views(List<Leaf> leaves)
    {
        static XElement? Tables(XElement? settings) => settings?.Descendants(Config("config-item-map-named")).FirstOrDefault(m => (string?)m.Attribute(Config("name")) == "Tables");
        static Dictionary<string, XElement> Named(IEnumerable<XElement>? elements) => (elements ?? []).GroupBy(e => (string?)e.Attribute(Config("name")) ?? "", StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        var item = Config("config-item");
        var (mine, was, now) = (Tables(original.Settings), Tables(before.Settings), Tables(after.Settings));
        if (was == null || now == null)
            return;
        void Items(XElement own, XElement? first, XElement second)
        {
            var (there, olds) = (Named(own.Elements(item)), Named(first?.Elements(item)));
            foreach (var (name, fresh) in Named(second.Elements(item)))
            {
                if (olds.TryGetValue(name, out var old) && old.Value == fresh.Value)
                    continue;
                settingsChanged = true;
                if (there.TryGetValue(name, out var known))
                    known.Value = fresh.Value;
                else
                    own.Add(new XElement(fresh));
            }
        }
        if (mine == null)
        {
            // The file says nothing of its tables: it does where that is not as it was.
            if (!asksSettings && XNode.DeepEquals(was.Parent, now.Parent) || after.Settings is not { } said)
                return;
            if (original.Settings is not { } root)
            {
                // One that cannot be read has none either.
                if (original.Package.Exists("settings.xml"))
                    parts["settings.xml"] = OdfPackageWriter.Bytes(said);
                else
                    added.Add(("settings.xml", "text/xml", OdfPackageWriter.Bytes(said)));
            }
            else if (root.Element(Office("settings")) is { } holder && now.Ancestors(Config("config-item-set")).LastOrDefault() is { } views
                && holder.Elements(Config("config-item-set")).FirstOrDefault(s => ((string?)s.Attribute(Config("name")))?.EndsWith("view-settings", StringComparison.Ordinal) == true) is { } set)
            {
                // How it is seen, but nothing of its views.
                var view = Config("config-item-map-indexed");
                set.Elements(view).Where(m => (string?)m.Attribute(Config("name")) == "Views").Remove();
                set.Add(views.Elements(view).Select(e => new XElement(e)));
                settingsChanged = true;
            }
            else if (root.Element(Office("settings")) is { } bare && now.Ancestors(Config("config-item-set")).LastOrDefault() is { } seen)
            {
                bare.AddFirst(new XElement(seen));
                settingsChanged = true;
            }
            return;
        }
        Items(mine.Parent!, was.Parent, now.Parent!);
        var (entries, olds, news) = (Named(mine.Elements()), Named(was.Elements()), Named(now.Elements()));
        var used = new HashSet<XElement>();
        foreach (var leaf in leaves)
        {
            if (news.GetValueOrDefault((string?)leaf.Now.Attribute(Table("name")) ?? "") is not { } fresh)
                continue;
            var own = leaf.Name != null ? entries.GetValueOrDefault(leaf.Name) : null;
            var old = leaf.Was != null ? olds.GetValueOrDefault((string?)leaf.Was.Attribute(Table("name")) ?? "") : null;
            if (own != null && !used.Add(own))
                mine.Add(own = new XElement(own));
            var name = (string?)leaf.Own.Attribute(Table("name"));
            if (own == null)
            {
                // What is said of no sheet of the file is said of those that were changed.
                if (old != null && XNode.DeepEquals(old, fresh))
                    continue;
                own = new XElement(fresh);
                own.SetAttributeValue(Config("name"), name);
                mine.Add(own);
                used.Add(own);
                settingsChanged = true;
                continue;
            }
            used.Add(own);
            if ((string?)own.Attribute(Config("name")) != name)
            {
                own.SetAttributeValue(Config("name"), name);
                settingsChanged = true;
            }
            Items(own, old, fresh);
        }
        foreach (var gone in olds.Keys.Where(k => !leaves.Exists(l => (string?)l.Was?.Attribute(Table("name")) == k)))
        {
            if (entries.TryGetValue(gone, out var entry) && !used.Contains(entry))
            {
                entry.Remove();
                settingsChanged = true;
            }
        }
    }

    // ---------------------------------------------------------------- addresses

    [GeneratedRegex(@"(?<sheet>\$?(?:'(?:[^']|'')+'|[^\s.:'$#]+))?\.(?<column>\$?[A-Z]{1,3})(?<row>\$?[0-9]{1,7})(?![0-9A-Za-z(])")]
    private static partial Regex CellNames();

    [GeneratedRegex(@"\[(?:'(?:[^']|'')*'|[^\[\]'])*\]")]
    private static partial Regex References();

    [GeneratedRegex(@"(?<=[\[$:])(?:'(?:[^']|'')+'|[^\s.:'$#\[\]]+)(?=\.)")]
    private static partial Regex SheetNames();

    /// <summary>What names cells in the file and is not said by the workbook: it is to name them where they are now, and their sheets by the names these have now.</summary>
    static readonly HashSet<string> Addressed = ["label-cell-range-address", "data-cell-range-address", "source-cell-range-addresses", "target-cell-address", "scenario-ranges",
        "cell-range-address", "target-range-address", "buttons", "end-cell-address"];

    /// <summary>
    /// Has addresses of the file, before anything else is carried over, name what they named: rows, columns and sheets have
    /// come and gone since. Those written of the workbook as it was go with them, so that only what was changed differs.
    /// </summary>
    void Readdress(List<Leaf> leaves)
    {
        Readdress(original.Content, leaves, l => l.Name);
        Readdress(before.Content, leaves, l => (string?)l.Was?.Attribute(Table("name")));
    }

    void Readdress(XElement content, List<Leaf> leaves, Func<Leaf, string?> called)
    {
        var homes = new Dictionary<string, (Leaf Leaf, string Name)>(StringComparer.Ordinal);
        foreach (var leaf in leaves.Where(l => l.Lines.Origin is { Copied: false }))
        {
            if (called(leaf) is { } name)
                homes.TryAdd(name, (leaf, (string?)leaf.Now.Attribute(Table("name")) ?? ""));
        }
        if (homes.All(h => h.Key == h.Value.Name && h.Value.Leaf.Lines.Origin is { Rows.Length: 1, Columns.Length: 1 }))
            return;

        string Moved(string address, string? table, bool within)
        {
            var home = table;
            // Where the cell before stood that a range begins with.
            (int End, CellRef At) begin = (-1, default);
            return CellNames().Replace(address, match =>
            {
                var sheet = match.Groups["sheet"].Value;
                var fixedly = sheet.StartsWith('$');
                var plain = fixedly ? sheet[1..] : sheet;
                if (plain.Length > 0 && !within)
                    home = plain.StartsWith('\'') ? plain[1..^1].Replace("''", "'", StringComparison.Ordinal) : plain;
                if (home == null || !homes.TryGetValue(home, out var to) || to.Leaf.Lines.Origin is not { } origin)
                    return match.Value;
                var (column, row) = (match.Groups["column"].Value, match.Groups["row"].Value);
                if (!CellRef.TryParse(column.Replace("$", "", StringComparison.Ordinal) + row.Replace("$", "", StringComparison.Ordinal), out var cell))
                    return match.Value;
                var whole = begin.End > 0 && match.Index == begin.End + 1 && address[begin.End] == ':' ? begin.At : (CellRef?)null;
                begin = (match.Index + match.Length, cell);
                var (down, across) = (Ahead(origin.Rows, cell.Row), Ahead(origin.Columns, cell.Column));
                if (down < 0 || across < 0)
                    (down, across) = (cell.Row, cell.Column);
                // Whole columns and rows stay whole, and nothing ends beyond the grid.
                down = whole is { Row: 0 } && cell.Row == Bounds.Rows - 1 ? cell.Row : Math.Min(down, Bounds.Rows - 1);
                across = whole is { Column: 0 } && cell.Column == Bounds.Columns - 1 ? cell.Column : Math.Min(across, Bounds.Columns - 1);
                var named = plain.Length == 0 ? "" : (fixedly ? "$" : "") + (to.Name == home ? plain : OdsFormulaWriter.Quoted(to.Name));
                return $"{named}.{(column[0] == '$' ? "$" : "")}{CellRef.ColumnName(across)}{(row[0] == '$' ? "$" : "")}{(down + 1).ToString(CultureInfo.InvariantCulture)}";
            });
        }
        // What cells are named by in conditions counts from a cell of their own: that is as it was, but in a sheet that has another name now.
        var renamed = homes.Any(h => h.Key != h.Value.Name);
        string Renamed(string name)
        {
            var plain = name.StartsWith('\'') ? name[1..^1].Replace("''", "'", StringComparison.Ordinal) : name;
            return homes.TryGetValue(plain, out var to) && to.Name != plain ? OdsFormulaWriter.Quoted(to.Name) : name;
        }
        // Names the workbook does not have are nowhere else: those it has go with what they stand for.
        var names = content == original.Content ? before.Content.Descendants().Where(e => e.Name.LocalName is "named-range" or "named-expression").Select(CallOf).ToHashSet() : null;
        foreach (var element in content.Descendants())
        {
            if (renamed)
            {
                foreach (var attribute in element.Attributes())
                {
                    if (attribute.Name.LocalName == "base-cell-address" && attribute.Value.LastIndexOf('.') is > 0 and var dot)
                    {
                        var (fixedly, sheet) = (attribute.Value.StartsWith('$') ? "$" : "", attribute.Value[..dot].TrimStart('$'));
                        if (Renamed(sheet) is var name && name != sheet)
                            attribute.Value = fixedly + name + attribute.Value[dot..];
                    }
                    else if (attribute.Name.LocalName is "condition" or "value" && attribute.Value.Contains('[') && attribute.Name.Namespace != OdfNs.Office)
                    {
                        var said = References().Replace(attribute.Value, r => r.Value.Contains("'#", StringComparison.Ordinal) ? r.Value : SheetNames().Replace(r.Value, s => Renamed(s.Value)));
                        if (said != attribute.Value)
                            attribute.Value = said;
                    }
                }
            }
            foreach (var attribute in element.Attributes().Where(a => Addressed.Contains(a.Name.LocalName) && (a.Name.Namespace == OdfNs.Table || a.Name == Calcext("target-range-address"))
                && (element.Name != Table("named-range") || names?.Contains(CallOf(element)) == false)))
            {
                // A conditional format is one of the sheet it stands in, whichever sheet its cells are said to be of.
                var within = attribute.Name.Namespace != OdfNs.Table;
                var table = within || attribute.Value is ['.', ..] ? (string?)element.Ancestors(Table("table")).FirstOrDefault()?.Attribute(Table("name")) : null;
                var moved = Moved(attribute.Value, table, within);
                if (moved != attribute.Value)
                    attribute.Value = moved;
            }
        }
    }
}
