using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;
using Bounds = FreeSlate.Xlsx.Grid;

namespace FreeSlate.Odf;

// Spreadsheets: their tables, and in these the columns, rows and cells, which stand for as many alike as they say.
sealed partial class OdfMerge
{
    /// <summary>What the workbook comes to as it was opened, and as it is now; null for texts and presentations.</summary>
    readonly OdsTold? told, tells;

    static XName Calcext(string name) => OdfNs.Calcext + name;

    /// <summary>
    /// The file of OpenDocument a workbook was read from, with what was changed in the workbook since; null where that is to be written
    /// anew: the workbook was read from none, or from one too large to be held as a whole.
    /// </summary>
    /// <param name="again">Reads the file once more, noting what of it the drawings and formats are made of.</param>
    public static byte[]? Save(byte[] file, Func<byte[], OdsMarks?, Workbook> again, Workbook book, bool template, bool flat, string? password) =>
        Guarded(() => Place(file, again, book, template, flat, password));

    static byte[]? Place(byte[] file, Func<byte[], OdsMarks?, Workbook> again, Workbook book, bool template, bool flat, string? password)
    {
        using var own = OdfPackage.Open(file);
        if (TypeOf(own, file) is not { } type || OdfPackage.KindOf(type) != OdfKind.Spreadsheet)
            return null;
        var whole = own.Flat ? OdfFlat.Package(file) : file;
        using var package = OdfPackage.Open(whole);
        if (package.TryRead("content.xml") is not { } content || content.Length > Largest)
            return null;
        var marks = new OdsMarks();
        var before = again(whole, marks);
        before.Culture = book.Culture;
        var (first, second) = (OdsWriter.Tell(before, marks), OdsWriter.Tell(book, marks));
        if (!OdsTold.Same(first, second) || !Same(first.Package, second.Package))
        {
            using var was = OdfPackage.Open(first.Package);
            using var now = OdfPackage.Open(second.Package);
            byte[] Merged(bool unlabelled)
            {
                var merge = new OdfMerge(package, was, now, (first, second));
                if (unlabelled)
                    merge.Unlabel(before);
                return merge.Merged();
            }
            var checks = content.Length <= Read;
            whole = Merged(before.Labelled != null && !checks);
            if (checks)
            {
                var said = again(whole, new OdsMarks { Checks = true });
                // A label may stand for other cells now, or for none.
                if (said.Labelled?.Exists(c => c.Sheet.Index >= book.Sheets.Count || c.Sheet.Formula(c.Row, c.Column) != book.Sheets[c.Sheet.Index].Formula(c.Row, c.Column)) == true)
                {
                    said.Dispose();
                    said = again(whole = Merged(true), new OdsMarks { Checks = true });
                }
                using (said)
                    Compare(said, book, () => again(OdsWriter.Write(book, null, false), null));
            }
        }
        else if (own.Flat == flat && Wanted(type, template) == type && Still(file, book.Package.Signed, password) is { } still)
            return still;
        return Given(whole, type, template, flat, password);
    }

    /// <summary>The most a file's content may be for it to be held as a whole beside the workbook.</summary>
    const int Largest = 96 << 20;

    /// <summary>What tells a table of the workbook as it is now: that of the file, what the sheet was and what it is.</summary>
    sealed class Leaf
    {
        public required XElement Now { get; init; }
        public required OdsTable Lines { get; init; }
        public XElement? Was { get; init; }
        public OdsTable? Old { get; init; }

        /// <summary>The table in the file; one of its own for a sheet that is new.</summary>
        public required XElement Own { get; init; }
        public required bool Fresh { get; init; }

        /// <summary>What the file called that table; null for a new one.</summary>
        public string? Name { get; init; }

        /// <summary>The styles cells have in each column that say none, before and after; and what is written for those cells now.</summary>
        public string?[] First = [], Last = [];
        public string?[] Usual = [];

        /// <summary>How many columns the file speaks of now.</summary>
        public int Width = Bounds.Columns;

        /// <summary>Whether arrows of the auditing have come or gone.</summary>
        public bool Traced;

        /// <summary>Whether cells that say no style may look otherwise than before, or stand in other columns.</summary>
        public bool Look;

        /// <summary>The first row each element of the file stands for, once that was asked.</summary>
        public Dictionary<XElement, int>? Starts;

        /// <summary>What comes to hang on cells, by their rows and columns.</summary>
        public readonly SortedDictionary<int, SortedDictionary<int, List<XElement>>> Hangs = [];
    }

    void Sheets()
    {
        var (own, was, now) = (original.Body, before.Body, after.Body);
        // A file may leave out the style all cells stand on: what is new names it all the same.
        if (original.Looks.Find("table-cell", Standard, ofMaster: true) == null)
            names[(Look + "table-cell", Standard, false)] = names[(Look + "table-cell", Standard, true)] = Standard;
        // The styles all cells stand on, and those with names, are those of the file by their names.
        foreach (var side in new[] { before, after })
        {
            foreach (var style in side.Styles.Element(Office("styles"))?.Elements(Style("style")) ?? [])
            {
                if (original.Looks.Find((string?)style.Attribute(Style("family")) ?? "", (string?)style.Attribute(Style("name")), ofMaster: true) is { Automatic: false } known)
                    style.SetAttributeValue(OdfMarks.Called, known.Name);
            }
        }

        var mine = own.Elements(Table("table")).ToList();
        var (olds, news) = (was.Elements(Table("table")).ToList(), now.Elements(Table("table")).ToList());
        var places = new Dictionary<int, int>();
        for (var i = 0; i < olds.Count; i++)
        {
            if (told!.Tables[i].Origin is { } origin && origin.Table < mine.Count)
                places[origin.Table] = i;
        }
        // A copy is one of the table as it was.
        var leaves = new List<Leaf>();
        var taken = new HashSet<int>();
        for (var i = 0; i < news.Count; i++)
        {
            var lines = tells!.Tables[i];
            if (lines.Origin is not { } origin || !places.TryGetValue(origin.Table, out var place))
            {
                leaves.Add(new Leaf { Now = news[i], Lines = lines, Own = new XElement(Table("table")), Fresh = true });
                continue;
            }
            var element = mine[origin.Table];
            leaves.Add(new Leaf
            {
                Now = news[i], Lines = lines, Was = olds[place], Old = told!.Tables[place], Name = (string?)element.Attribute(Table("name")),
                Own = !origin.Copied && taken.Add(origin.Table) ? element : Copied(element), Fresh = false,
            });
        }
        Readdress(leaves);
        foreach (var leaf in leaves.Where(l => l.Was != null && l.Lines.Origin is { Copied: true }))
            Rehome(leaf);
        Leafed(leaves);
        Printed(leaves);
        Common();
        Reform(own, was, now, master: false);
        if (now.Attribute(Table("structure-protected")) == null && was.Attribute(Table("structure-protected")) != null)
            own.Attributes().Where(a => a.Name.LocalName.StartsWith("protection-key", StringComparison.Ordinal)).Remove();
        Counting(own, was, now);
        Order(own, mine, leaves, places.Keys.Where(t => !taken.Contains(t)));
        Changes(own, was, now, leaves);
        foreach (var leaf in leaves)
            Sheet(leaf);
        var heads = leaves.Select(l => l.Own).ToHashSet();
        foreach (var leaf in leaves)
            Scened(leaf, heads);
        Named(own, was, now);
        Ranges(own, was, now);
        Pilots(own, was, now);
        Consolidated(own, was, now);
        Unheld();
        Settled();
        Views(leaves);
    }

    /// <summary>What stands in a spreadsheet, in its order.</summary>
    static readonly XName[] Book = [Table("tracked-changes"), Table("calculation-settings"), Table("content-validations"), Table("label-ranges"), Table("table"), Table("named-expressions"), Table("database-ranges"),
        Table("data-pilot-tables"), Table("consolidation"), Table("dde-links")];

    /// <summary>What stands in a table besides its columns and rows, in its order: these count as one.</summary>
    static readonly XName[] Leaves = [Office("event-listeners"), Table("title"), Table("desc"), OdfNs.Loext + "table-protection", Table("table-source"), Office("dde-source"), Table("scenario"), Office("forms"), Table("shapes"),
        Table("table-column"), Table("table-row"), Table("named-expressions"), Calcext("conditional-formats"), Calcext("sparkline-groups")];

    /// <summary>Puts an element where the standard has it among others.</summary>
    static void Enter(XElement holder, XElement child, XName[] order)
    {
        int Rank(XElement e) => Array.IndexOf(order, e.Name) is >= 0 and var rank ? rank : e.Name.Namespace != OdfNs.Table ? -1
            : e.Name.LocalName is "table-header-columns" or "table-columns" or "table-column-group" ? Array.IndexOf(order, Table("table-column"))
            : e.Name.LocalName is "table-header-rows" or "table-rows" or "table-row-group" ? Array.IndexOf(order, Table("table-row")) : -1;
        var own = Rank(child);
        if (holder.Elements().FirstOrDefault(e => Rank(e) > own) is { } next)
            next.AddBeforeSelf(child);
        else
            holder.Add(child);
    }

    /// <summary>Puts the tables in the order the sheets have, those the workbook has no sheets for behind the ones they were behind, and takes out those of sheets that have gone.</summary>
    void Order(XElement own, List<XElement> mine, List<Leaf> leaves, IEnumerable<int> gone)
    {
        var known = leaves.Select(l => l.Own).ToHashSet();
        var tails = new Dictionary<XElement, List<XElement>>();
        var read = told!.Tables.Select(t => t.Origin?.Table ?? -1).ToHashSet();
        XElement? head = null;
        for (var i = 0; i < mine.Count; i++)
        {
            if (read.Contains(i))
                tails[head = mine[i]] = [];
            else if (head != null)
                tails[head].Add(mine[i]);
        }
        foreach (var index in gone.ToList())
        {
            foreach (var each in tails.GetValueOrDefault(mine[index], []).Append(mine[index]))
                each.Remove();
        }
        if (leaves.Select(l => l.Own).SequenceEqual(own.Elements(Table("table")).Where(known.Contains)))
            return;
        XElement? last = null;
        foreach (var each in leaves.Select(l => l.Own))
        {
            var after = own.Elements(Table("table")).Where(e => tails.ContainsKey(e) || known.Contains(e));
            var stands = each.Parent != null && (last == null ? after.First() == each : last.ElementsAfterSelf(Table("table")).FirstOrDefault() == each);
            var tail = tails.GetValueOrDefault(each, []);
            if (!stands)
            {
                if (each.Parent != null)
                    each.Remove();
                tail.ForEach(t => t.Remove());
                if (last != null)
                    last.AddAfterSelf([each, .. tail]);
                else if (own.Elements(Table("table")).FirstOrDefault() is { } first)
                    first.AddBeforeSelf([each, .. tail]);
                else
                    Enter(own, each, Book);
            }
            last = tail.LastOrDefault() ?? each;
        }
    }

    /// <summary>Carries over what was changed in a sheet.</summary>
    void Sheet(Leaf leaf)
    {
        var (own, was, now) = (leaf.Own, leaf.Was, leaf.Now);
        Renumber(leaf);
        // Its name goes with those of others: whether it is another is asked apart.
        if (was == null || own.Attribute(Table("name")) == null || (string?)was.Attribute(Table("name")) != (string?)now.Attribute(Table("name")))
            own.SetAttributeValue(Table("name"), (string?)now.Attribute(Table("name")));
        if (was == null)
        {
            foreach (var attribute in now.Attributes().Where(a => a.Name.Namespace == OdfNs.Table && a.Name != Table("name")))
                own.SetAttributeValue(attribute.Name, Translated(now, attribute, master: false));
            // A sheet of a chart alone has one empty cell.
            if (leaf.Lines.Rows.Count == 0)
                own.Add(now.Elements().Where(e => e.Name == Table("table-column") || e.Name == Table("table-row")).Select(e => new XElement(e)));
        }
        else
        {
            Reform(own, was, now, master: false);
            if (now.Attribute(Table("protected")) == null && was.Attribute(Table("protected")) != null)
            {
                own.Attributes().Where(a => a.Name.LocalName.StartsWith("protection-key", StringComparison.Ordinal)).Remove();
                own.Elements().Where(e => e.Name.LocalName == "table-protection").Remove();
            }
        }
        // What a protected sheet still allows is said in an element of its own.
        if (now.Element(OdfNs.Loext + "table-protection") is { } allowed && (was?.Element(allowed.Name) is not { } old || !XNode.DeepEquals(old, allowed)))
        {
            own.Elements(allowed.Name).Remove();
            Enter(own, new XElement(allowed), Leaves);
        }
        Formed(leaf);
        Drawn(leaf);
        SheetColumns(leaf);
        SheetRows(leaf);
        Untraced(leaf);
        Named(own, was, now);
        Conditions(leaf);
        Sparked(leaf);
    }

    // ---------------------------------------------------------------- lines

    /// <summary>Lines next to each other that are the same in the file and in both of what was written of it.</summary>
    /// <param name="At">The first of them.</param>
    /// <param name="From">Which line of the file that was; -1 for a new one.</param>
    /// <param name="Own">Which element of the file they are of; -1 for none, and so with those of the two written.</param>
    readonly record struct Run(int At, int Count, int From, int Own, int Was, int Now);

    static readonly (int First, int From)[] New = [(0, -1)];

    /// <param name="stop">A line that is to begin one.</param>
    static List<Run> Runs(List<(int First, int Count)> owns, List<(int First, int Count)> olds, List<(int First, int Count)> news, (int First, int From)[] trail, int stop = -1)
    {
        var result = new List<Run>(news.Count);
        var (t, o, w) = (0, 0, 0);
        for (var n = 0; n < news.Count; n++)
        {
            for (int at = news[n].First, end = at + news[n].Count; at < end;)
            {
                while (t + 1 < trail.Length && trail[t + 1].First <= at)
                    t++;
                var until = t + 1 < trail.Length ? Math.Min(end, trail[t + 1].First) : end;
                if (at < stop && stop < until)
                    until = stop;
                var from = trail[t].From < 0 ? -1 : trail[t].From + at - trail[t].First;
                var (own, was) = (-1, -1);
                if (from >= 0)
                {
                    while (o < owns.Count && owns[o].First + owns[o].Count <= from)
                        o++;
                    if (o < owns.Count)
                        (own, until) = (o, Math.Min(until, at + owns[o].First + owns[o].Count - from));
                    while (w < olds.Count && olds[w].First + olds[w].Count <= from)
                        w++;
                    if (w < olds.Count)
                        (was, until) = (w, Math.Min(until, at + olds[w].First + olds[w].Count - from));
                }
                result.Add(new Run(at, until - at, from, own, was, n));
                at = until;
            }
        }
        return result;
    }

    /// <summary>Elements that each stand for several, with the first and how many, as the reader counts them.</summary>
    static List<(int First, int Count)> Counted(IEnumerable<XElement> elements, XName repeated, int most, bool rows = false)
    {
        var result = new List<(int, int)>();
        var first = 0;
        foreach (var element in elements)
        {
            var count = long.TryParse((string?)element.Attribute(repeated), NumberStyles.Integer, CultureInfo.InvariantCulture, out var said) && said > 0 ? said : 1;
            if (rows && count > most)
                count = 1;
            count = Math.Min(count, most - first);
            result.Add((first, (int)count));
            first += (int)count;
        }
        return result;
    }

    /// <summary>What becomes of an element of the file that stands for several, or an element that is new.</summary>
    /// <param name="Own">Which of the file's it is; -1 for a new one.</param>
    /// <param name="Make">What is changed in it, or what makes the new one.</param>
    readonly record struct Turn(int Own, int Count, Action<XElement>? Make, string Was, string Now);

    /// <summary>Has elements of the file stand for what they are to: each stays where it is, for as many as are left of it, further ones and new ones come beside them.</summary>
    /// <param name="place">Puts the first where there is none beside which it could stand.</param>
    static List<XElement> Arrange(List<XElement> owns, List<(int First, int Count)> counts, List<Turn> turns, XName kind, XName repeated, Action<XElement> place)
    {
        var made = new List<XElement>(turns.Count);
        var uses = new int[owns.Count];
        foreach (var turn in turns)
        {
            if (turn.Own >= 0)
                uses[turn.Own]++;
        }
        var spare = new Dictionary<int, XElement>();
        for (var i = 0; i < owns.Count; i++)
        {
            if (uses[i] > 1)
                spare[i] = Bare(owns[i]);
        }
        var begun = new bool[owns.Count];
        XElement? last = null;
        for (var i = 0; i < turns.Count; i++)
        {
            var (own, count, make, _, _) = turns[i];
            XElement element;
            if (own >= 0 && !begun[own])
            {
                begun[own] = true;
                element = owns[own];
                if (count != counts[own].Count || uses[own] > 1)
                    element.SetAttributeValue(repeated, count > 1 ? Say(count) : null);
            }
            else
            {
                element = own >= 0 ? new XElement(spare[own]) : new XElement(kind);
                element.SetAttributeValue(repeated, count > 1 ? Say(count) : null);
                if (last != null)
                    last.AddAfterSelf(element);
                else if (owns.Count > 0)
                    owns[0].AddBeforeSelf(element);
                else
                    place(element);
            }
            make?.Invoke(element);
            made.Add(last = element);
        }
        for (var i = 0; i < owns.Count; i++)
        {
            // What lies beyond the sheet was nothing to begin with.
            if (begun[i] || counts[i].Count == 0)
                continue;
            var holder = owns[i].Parent;
            owns[i].Remove();
            while (holder is { HasElements: false } && holder.Name != Table("table") && holder.Name != Table("table-row") && holder.Parent is { } next)
            {
                holder.Remove();
                holder = next;
            }
        }
        return made;
    }

    /// <summary>A copy of a row, a column or a cell without what only one can have: what is drawn on it, and its ids.</summary>
    static XElement Bare(XElement own)
    {
        var copy = Again(own);
        copy.Descendants().Where(e => e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Dr3d).Where(e => !e.Ancestors().Any(a => a.Name.Namespace == OdfNs.Draw)).ToList().ForEach(e => e.Remove());
        return copy;
    }

    /// <summary>Puts turns next to each other together that are the same element with nothing done to it.</summary>
    static void Add(List<Turn> turns, Turn turn)
    {
        if (turn is { Own: >= 0, Make: null } && turns.Count > 0 && turns[^1] is { Make: null } before && before.Own == turn.Own && before.Now == turn.Now)
            turns[^1] = before with { Count = before.Count + turn.Count };
        else
            turns.Add(turn);
    }

    /// <summary>Puts lines into the groups they stand in now, where these are others than before or new lines stand between two of them.</summary>
    void Regroup(XElement table, List<XElement> lines, List<Turn> turns, string group, string header)
    {
        static List<XElement> Around(XElement line) => [.. line.Ancestors().TakeWhile(a => a.Name != Table("table")).Where(a => a.Name.LocalName is not ("table-rows" or "table-columns"))];
        var same = turns.TrueForAll(t => t.Own < 0 || t.Was == t.Now);
        for (var i = 0; same && i < turns.Count; i++)
        {
            // A new line has been put behind the one before it: it belongs there if that is of the same groups, or else to the one behind it.
            if (turns[i].Own >= 0 || turns[i].Now.Length == 0 && Around(lines[i]).Count == 0 || i > 0 && turns[i - 1].Now == turns[i].Now)
                continue;
            var next = i + 1;
            while (next < turns.Count && turns[next].Own < 0 && turns[next].Now == turns[i].Now)
                next++;
            if (next < turns.Count && turns[next].Own >= 0 && turns[next].Now == turns[i].Now)
            {
                for (var each = i; each < next; each++)
                {
                    lines[each].Remove();
                    lines[next].AddBeforeSelf(lines[each]);
                }
                i = next - 1;
            }
            else
                same = false;
        }
        if (same)
            return;
        // All of them anew, where the first of them is.
        var mark = new XElement("mark");
        (Around(lines[0]).LastOrDefault() ?? lines[0].AncestorsAndSelf().First(a => a.Parent == table)).AddBeforeSelf(mark);
        var around = lines.SelectMany(l => l.Ancestors().TakeWhile(a => a != table)).Distinct().ToList();
        foreach (var line in lines)
            line.Remove();
        around.Where(a => a.Parent == table).ToList().ForEach(a => a.Remove());
        var open = new List<(XElement At, char Said)>();
        XElement? last = null;
        for (var i = 0; i < lines.Count; i++)
        {
            var path = turns[i].Now;
            var kept = 0;
            while (kept < open.Count && kept < path.Length && open[kept].Said == path[kept])
                kept++;
            open.RemoveRange(kept, open.Count - kept);
            for (; kept < path.Length; kept++)
            {
                var made = new XElement(Table(path[kept] == 't' ? header : group), path[kept] == '1' ? new XAttribute(Table("display"), "false") : null);
                Stand(made);
                open.Add((made, path[kept]));
            }
            Stand(lines[i]);
        }
        mark.Remove();

        void Stand(XElement element)
        {
            if (open.Count > 0)
                open[^1].At.Add(element);
            else
            {
                if (last == null)
                    mark.AddBeforeSelf(element);
                else
                    last.AddAfterSelf(element);
                last = element;
            }
        }
    }

    // ---------------------------------------------------------------- columns

    /// <summary>What a cell style is called that is none: the one all others stand on.</summary>
    const string Standard = "Default";

    /// <summary>The style for cells of the file with what was changed between two others; null for the plain one.</summary>
    string? Celled(string? own, string? was, string? now) => Restyled("table-cell", own ?? (original.Looks.Find("table-cell", Standard, ofMaster: false) != null ? Standard : null), was, now, master: false) is var made && made == Standard ? null : made;

    static bool Alike(string? one, string? other) => (one ?? Standard) == (other ?? Standard);

    void SheetColumns(Leaf leaf)
    {
        var owns = ColumnsOf(leaf.Own).ToList();
        var counts = Counted(owns, Table("number-columns-repeated"), Bounds.Columns);
        (leaf.First, leaf.Last, leaf.Usual) = (new string?[Bounds.Columns], new string?[Bounds.Columns], new string?[Bounds.Columns]);
        for (var i = 0; i < owns.Count; i++)
            Array.Fill(leaf.First, (string?)owns[i].Attribute(Table("default-cell-style-name")), counts[i].First, counts[i].Count);
        foreach (var line in leaf.Lines.Columns)
            Array.Fill(leaf.Usual, line.Cell, line.First, line.Count);
        var olds = leaf.Old?.Columns ?? [];
        var trail = leaf.Fresh ? New : leaf.Lines.Origin!.Columns;
        leaf.Look = trail is not [(0, 0)];
        var far = Reaching(leaf) >= OdsReader.FullHeight;
        var turns = new List<Turn>();
        var gap = new List<Turn>();
        var beyond = -1;
        foreach (var run in Runs(counts, [.. olds.Select(l => (l.First, l.Count))], [.. leaf.Lines.Columns.Select(l => (l.First, l.Count))], trail))
        {
            var (was, now) = (run.Was >= 0 ? olds[run.Was] : null, leaf.Lines.Columns[run.Now]);
            if (run.Own < 0)
            {
                var fresh = new Turn(-1, run.Count, made =>
                {
                    made.SetAttributeValue(Table("style-name"), Named(Look, "table-column", now.Style, master: false));
                    made.SetAttributeValue(Table("default-cell-style-name"), Named(Look, "table-cell", now.Cell!, master: false));
                    made.SetAttributeValue(Table("visibility"), now.Shown);
                }, "", now.Groups);
                if (was != null && was.Style == now.Style && was.Cell == now.Cell && was.Shown == now.Shown && was.Groups == now.Groups || gap.Count > 0 && run.Now == beyond)
                {
                    // Beyond what the file says of its columns nothing has changed: that is said only where something follows. Those that come in at the end of the sheet are like these.
                    gap.Add(fresh);
                    beyond = run.Now;
                    continue;
                }
                turns.AddRange(gap);
                gap.Clear();
                turns.Add(fresh);
                Array.Fill(leaf.Last, Named(Look, "table-cell", now.Cell!, master: false), run.At, run.Count);
                continue;
            }
            var said = (string?)owns[run.Own].Attribute(Table("default-cell-style-name"));
            // Where the table ends before the sheet does its columns have no format of their own: a cell that says nothing looks as the style its column names all the same.
            // What was changed then was changed of the plain style, not of that one.
            var cell = was!.Cell == now.Cell ? said : told!.Styles.GetValueOrDefault(said ?? Standard) is { } meant && meant != was.Cell ? Named(Look, "table-cell", now.Cell!, master: false) : Celled(said, was.Cell, now.Cell);
            if (told!.Styles.GetValueOrDefault(cell ?? Standard) is { } reads && reads != now.Cell)
            {
                // With as many rows as it gets now that would be the format of all cells below: only those that have it are to say it.
                if (far)
                    cell = Named(Look, "table-cell", now.Cell!, master: false);
                else
                    Array.Fill(leaf.Usual, reads, run.At, run.Count);
            }
            Array.Fill(leaf.Last, cell, run.At, run.Count);
            leaf.Look |= !Alike(cell, said);
            Action<XElement>? change = null;
            if (was.Style != now.Style || was.Shown != now.Shown || !Alike(cell, said))
            {
                change = own =>
                {
                    if (was.Style != now.Style)
                        own.SetAttributeValue(Table("style-name"), Restyled("table-column", (string?)own.Attribute(Table("style-name")), was.Style, now.Style, master: false));
                    if (was.Shown != now.Shown)
                        own.SetAttributeValue(Table("visibility"), now.Shown);
                    if (!Alike(cell, said))
                        own.SetAttributeValue(Table("default-cell-style-name"), cell ?? Standard);
                };
            }
            turns.AddRange(gap);
            gap.Clear();
            Add(turns, new Turn(run.Own, run.Count, change, was.Groups, now.Groups));
        }
        // Without any column it would be no table.
        if (turns.Count == 0 && owns.Count > 0 && gap.Count > 0)
            turns.Add(gap[0] with { Count = 1 });
        leaf.Width = turns.Sum(t => t.Count);
        if (turns.TrueForAll(t => t is { Own: >= 0, Make: null } && t.Count == counts[t.Own].Count && t.Was == t.Now) && turns.Count == counts.Count(c => c.Count > 0))
            return;
        var lines = Arrange(owns, counts, turns, Table("table-column"), Table("number-columns-repeated"), first => Enter(leaf.Own, first, Leaves));
        Regroup(leaf.Own, lines, turns, "table-column-group", "table-header-columns");
    }

    // ---------------------------------------------------------------- rows

    /// <summary>How many rows the table comes to have: those beyond what the file says are only said where something of them has changed.</summary>
    static int Reaching(Leaf leaf)
    {
        var counts = Counted(RowsOf(leaf.Own), Table("number-rows-repeated"), Bounds.Rows, rows: true);
        var (olds, news) = (leaf.Old?.Rows ?? [], leaf.Lines.Rows);
        var (reach, beyond) = (0, -1);
        foreach (var run in Runs(counts, [.. olds.Select(l => (l.First, l.Count))], [.. news.Select(l => (l.First, l.Count))], leaf.Fresh ? New : leaf.Lines.Origin!.Rows))
        {
            var (was, now) = (run.Was >= 0 ? olds[run.Was] : null, news[run.Now]);
            if (run.Own < 0 && (was != null && was with { First = now.First, Count = now.Count } == now || run.Now == beyond))
                beyond = run.Now;
            else
                (reach, beyond) = (run.At + run.Count, -1);
        }
        return reach;
    }

    void SheetRows(Leaf leaf)
    {
        var owns = RowsOf(leaf.Own).ToList();
        var counts = Counted(owns, Table("number-rows-repeated"), Bounds.Rows, rows: true);
        var olds = leaf.Old?.Rows ?? [];
        var news = leaf.Lines.Rows;
        if (leaf.Hangs.Count > 0)
            news = Split(news, leaf.Hangs.Keys);
        var turns = new List<Turn>();
        var gap = new List<Turn>();
        var beyond = -1;
        foreach (var run in Runs(counts, [.. olds.Select(l => (l.First, l.Count))], [.. news.Select(l => (l.First, l.Count))], leaf.Fresh ? New : leaf.Lines.Origin!.Rows))
        {
            var (was, now) = (run.Was >= 0 ? olds[run.Was] : null, news[run.Now]);
            var hangs = leaf.Hangs.GetValueOrDefault(run.At);
            var same = was != null && was.Style == now.Style && was.Shown == now.Shown && was.Cells == now.Cells && hangs == null;
            if (run.Own < 0)
            {
                var fresh = new Turn(-1, run.Count, made =>
                {
                    made.SetAttributeValue(Table("style-name"), Named(Look, "table-row", now.Style, master: false));
                    made.SetAttributeValue(Table("visibility"), now.Shown);
                    SheetCells(leaf, made, [], Cells(now.Cells), New, hangs);
                }, "", now.Groups);
                if (same && was!.Groups == now.Groups || gap.Count > 0 && run.Now == beyond)
                {
                    gap.Add(fresh);
                    beyond = run.Now;
                    continue;
                }
                turns.AddRange(gap);
                gap.Clear();
                turns.Add(fresh);
                continue;
            }
            Action<XElement>? change = null;
            if (!same || leaf.Look)
            {
                change = own =>
                {
                    if (was!.Style != now.Style)
                        own.SetAttributeValue(Table("style-name"), Restyled("table-row", (string?)own.Attribute(Table("style-name")), was.Style, now.Style, master: false));
                    if (was.Shown != now.Shown)
                        own.SetAttributeValue(Table("visibility"), now.Shown);
                    if (was.Cells != now.Cells || hangs != null || leaf.Look)
                        SheetCells(leaf, own, Cells(was.Cells), Cells(now.Cells), leaf.Lines.Origin!.Columns, hangs);
                };
            }
            turns.AddRange(gap);
            gap.Clear();
            Add(turns, new Turn(run.Own, run.Count, change, was!.Groups, now.Groups));
        }
        if (turns.Count == 0 && owns.Count > 0 && gap.Count > 0)
            turns.Add(gap[0] with { Count = 1 });

        if (turns.TrueForAll(t => t is { Own: >= 0, Make: null } && t.Count == counts[t.Own].Count && t.Was == t.Now) && turns.Count == counts.Count(c => c.Count > 0))
            return;
        var lines = Arrange(owns, counts, turns, Table("table-row"), Table("number-rows-repeated"), first => Enter(leaf.Own, first, Leaves));
        Regroup(leaf.Own, lines, turns, "table-row-group", "table-header-rows");
    }

    /// <summary>Lines with some of them taken by themselves.</summary>
    static List<OdsLines> Split(List<OdsLines> lines, IEnumerable<int> alone)
    {
        var points = alone.SelectMany(a => new[] { a, a + 1 }).ToHashSet().Order().ToList();
        var result = new List<OdsLines>(lines.Count + points.Count);
        var next = 0;
        foreach (var line in lines)
        {
            var (first, end) = (line.First, line.First + line.Count);
            while (next < points.Count && points[next] <= first)
                next++;
            for (var i = next; i < points.Count && points[i] < end; i++)
            {
                result.Add(line with { First = first, Count = points[i] - first });
                first = points[i];
            }
            result.Add(line with { First = first, Count = end - first });
        }
        return result;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>A cell as it is written, with the column it begins at and how many stand for the same.</summary>
    sealed record Written(XElement At, int First, int Count)
    {
        string? said;

        /// <summary>All it says but how often it stands there.</summary>
        public string Said => said ??= At.ToString(SaveOptions.DisableFormatting);
        public string? Style => (string?)At.Attribute(Table("style-name"));
    }

    readonly Dictionary<string, List<Written>> parsed = new(StringComparer.Ordinal);

    static readonly string Opening = "<x" + string.Concat(OdfNs.Usual.Select(u => $" xmlns:{u.Prefix}=\"{u.Name.NamespaceName}\"")) + $" xmlns:fs=\"{Docx.Wml.Own.NamespaceName}\">";

    /// <summary>The cells of a row from their markup.</summary>
    List<Written> Cells(string markup)
    {
        if (parsed.TryGetValue(markup, out var known))
            return known;
        var root = XElement.Parse(Opening + markup + "</x>", LoadOptions.PreserveWhitespace);
        root.Attributes().Remove();
        var result = new List<Written>();
        var first = 0;
        foreach (var cell in root.Elements())
        {
            var count = (int)(OdfUnits.Whole((string?)cell.Attribute(Table("number-columns-repeated"))) ?? 1);
            cell.SetAttributeValue(Table("number-columns-repeated"), null);
            result.Add(new Written(cell, first, count));
            first += count;
        }
        if (parsed.Count > 5000)
            parsed.Clear();
        return parsed[markup] = result;
    }

    /// <summary>Carries over what was changed in the cells of a row.</summary>
    /// <param name="hangs">What comes to hang on some of them.</param>
    void SheetCells(Leaf leaf, XElement row, List<Written> olds, List<Written> news, (int First, int From)[] trail, SortedDictionary<int, List<XElement>>? hangs)
    {
        var owns = CellsOf(row).ToList();
        var counts = Counted(owns, Table("number-columns-repeated"), Bounds.Columns);
        var usual = (string?)row.Attribute(Table("default-cell-style-name"));
        if (hangs != null)
            news = Split(news, hangs.Keys);
        var turns = new List<Turn>();
        var gap = new List<Turn>();
        // The cells beyond the last ones the file has: how they are to look. And the last ones: how they look, whether they are empty and say it, and whether they say nothing else.
        var rest = new List<(int At, string? Style)>();
        (string? Style, bool Plain, bool Alone) tail = default;
        // Styled cells to a row's end are the row's for Excel, and those of the style Default as good as none.
        var end = counts.FindLastIndex(c => c.Count > 0);
        foreach (var run in Runs(counts, [.. olds.Select(c => (c.First, c.Count))], [.. news.Select(c => (c.First, c.Count))], trail, leaf.Width))
        {
            var (was, now) = (run.Was >= 0 ? olds[run.Was] : null, news[run.Now]);
            var hung = hangs?.GetValueOrDefault(run.At);
            var same = was != null && (was.At == now.At || was.Said == now.Said || Near(was.At, now.At));
            if (run.Own < 0)
            {
                foreach (var (at, count) in Stretches(leaf, run, null, usual))
                {
                    // Empty cells beside others of the same look are more of these: one alone at the end would no longer be the row's look.
                    if (hung == null && gap.Count == 0 && tail is { Plain: true, Alone: true } && tail.Style == now.Style && !now.At.HasElements && now.At.Name == Table("table-cell") && now.At.Attributes().Count() == 1
                        && turns.Count > 0 && turns[^1] is { Own: >= 0 } beside && !owns[beside.Own].HasElements)
                    {
                        turns[^1] = beside with { Count = beside.Count + count };
                        continue;
                    }
                    var fresh = new Turn(-1, count, made => Fill(leaf, made, now, at, usual, hung), "", "");
                    // Where the file has no columns, cells that say nothing are none, and neither are those that look like the row beside them.
                    if (hung == null && (same || at >= leaf.Width && usual == null && !now.At.HasElements && now.At.Name == Table("table-cell") && now.At.Attributes().Count() == 1
                        && (now.Style == leaf.Usual[at] || rest.Count > 0 && rest[^1].Style == now.Style)))
                    {
                        gap.Add(fresh);
                        rest.Add((at, now.Style));
                    }
                    else
                    {
                        turns.AddRange(gap);
                        gap.Clear();
                        rest.Clear();
                        turns.Add(fresh);
                        tail = (now.Style, !now.At.HasElements && now.Style != leaf.Usual[at], now.At.Attributes().Count() == 1);
                    }
                }
                continue;
            }
            turns.AddRange(gap);
            gap.Clear();
            rest.Clear();
            var said = (string?)owns[run.Own].Attribute(Table("style-name"));
            foreach (var (at, count) in Stretches(leaf, run, said, usual))
            {
                var had = said ?? usual ?? leaf.First[run.From + at - run.At];
                // Of a cell that was covered the file need not say how it looks, nor of one whose kind of value said it.
                var kind = (string?)was!.At.Attribute(Office("value-type"));
                var bare = (was.At.Name != now.At.Name || kind is "date" or "time" or "percentage" && kind != (string?)now.At.Attribute(Office("value-type")) || run.Own == end && counts[end].Count > 1 && said != null && (count == 1 || run.From + at - run.At + count < counts[end].First + counts[end].Count))
                    && told!.Styles.GetValueOrDefault(had ?? Standard) != was.Style;
                var has = bare ? Named(Look, "table-cell", now.Style!, master: false) : was.Style == now.Style ? had : Celled(had, was.Style, now.Style);
                // Where a cell says nothing of its style it takes that of its row or column, as these are now.
                var says = said != null ? Alike(has, said) ? null : has ?? Standard : Alike(has, usual ?? leaf.Last[at]) ? null : has ?? Standard;
                // Letters that say what their cell said go with it.
                var lettered = was.Style != now.Style && owns[run.Own].Descendants(Text("span")).Any() && !now.At.Descendants(Text("span")).Any();
                Action<XElement>? change = same && says == null && hung == null && !lettered ? null : own =>
                {
                    if (says != null)
                        own.SetAttributeValue(Table("style-name"), says);
                    if (!same || lettered)
                        SheetCell(leaf, own, was, now, lettered);
                    hung?.ForEach(own.Add);
                };
                Add(turns, new Turn(run.Own, count, change, "", ""));
                tail = (now.Style, now.At.Name == Table("table-cell") && !now.At.HasElements && (says ?? said) is not (null or Standard), now.At.Attributes().Count() == 1);
            }
        }
        // Empty cells of one look at the end of a row may be the whole row's, else those beyond have the look of their columns: where that is not theirs they are said.
        var formed = tail.Plain && turns.Count > 0 && OdsReader.Rowwide(turns[^1].Count, turns.Sum(t => t.Count), leaf.Width, (int)(OdfUnits.Whole((string?)row.Attribute(Table("number-rows-repeated"))) ?? 1));
        if (usual == null && rest.Exists(r => r.Style != (formed ? tail.Style : leaf.Usual[r.At])))
            turns.AddRange(gap);
        if (!turns.TrueForAll(t => t is { Own: >= 0, Make: null } && t.Count == counts[t.Own].Count) || turns.Count != counts.Count(c => c.Count > 0))
            Arrange(owns, counts, turns, Table("table-cell"), Table("number-columns-repeated"), row.Add);
        // A row has a cell, whatever it says: programs refuse the file otherwise.
        if (!CellsOf(row).Any())
            row.Add(new XElement(Table("table-cell"), leaf.Width > 1 ? new XAttribute(Table("number-columns-repeated"), Say(leaf.Width)) : null));
    }

    static List<Written> Split(List<Written> cells, IEnumerable<int> alone)
    {
        var points = alone.SelectMany(a => new[] { a, a + 1 }).ToHashSet().Order().ToList();
        var result = new List<Written>();
        foreach (var cell in cells)
        {
            var first = cell.First;
            foreach (var point in points.Where(p => p > cell.First && p < cell.First + cell.Count))
            {
                result.Add(cell with { First = first, Count = point - first });
                first = point;
            }
            result.Add(cell with { First = first, Count = cell.First + cell.Count - first });
        }
        return result;
    }

    /// <summary>Divides cells alike where the styles of their columns change that they take where they say none.</summary>
    static List<(int At, int Count)> Stretches(Leaf leaf, Run run, string? said, string? usual)
    {
        if (said != null || usual != null)
            return [(run.At, run.Count)];
        var result = new List<(int, int)>();
        var first = run.At;
        for (var c = run.At + 1; c < run.At + run.Count; c++)
        {
            var from = run.From < 0 ? -1 : run.From + c - run.At;
            if (leaf.Last[c] == leaf.Last[c - 1] && leaf.Usual[c] == leaf.Usual[c - 1] && (from < 0 || leaf.First[from] == leaf.First[from - 1]))
                continue;
            result.Add((first, c - first));
            first = c;
        }
        result.Add((first, run.At + run.Count - first));
        return result;
    }

    /// <summary>A new cell, or several alike.</summary>
    void Fill(Leaf leaf, XElement made, Written now, int at, string? usual, List<XElement>? hung)
    {
        var copy = Import(now.At, master: false);
        made.Name = copy.Name;
        made.Add(copy.Attributes(), copy.Nodes());
        // As its column has it, however that is called there.
        var style = usual == null && now.Style == leaf.Usual[at] ? leaf.Last[at] : (string?)copy.Attribute(Table("style-name"));
        made.SetAttributeValue(Table("style-name"), Alike(style, usual ?? leaf.Last[at]) ? null : style ?? Standard);
        if ((string?)now.At.Attribute(Table("content-validation-name")) is { } held)
            made.SetAttributeValue(Table("content-validation-name"), HeldBy(leaf, null, null, held));
        hung?.ForEach(made.Add);
    }

    static readonly XName[] Valued = [Office("value-type"), Office("value"), Office("date-value"), Office("time-value"), Office("boolean-value"), Office("string-value"), Calcext("value-type")];

    static readonly XName[] Spans = [Table("formula"), Table("number-matrix-columns-spanned"), Table("number-matrix-rows-spanned"), Table("number-columns-spanned"), Table("number-rows-spanned")];

    /// <summary>Whether two cells have the same formula and show the same, though what it comes to was reckoned another time: that may differ in the last digits.</summary>
    static bool Near(XElement was, XElement now)
    {
        var (value, formula) = (Office("value"), Table("formula"));
        if (was.Name != now.Name || was.Attribute(formula) == null || !double.TryParse((string?)was.Attribute(value), NumberStyles.Float, CultureInfo.InvariantCulture, out var first)
            || !double.TryParse((string?)now.Attribute(value), NumberStyles.Float, CultureInfo.InvariantCulture, out var second) || Math.Abs(first - second) > 2e-15 * Math.Max(Math.Abs(first), Math.Abs(second)))
            return false;
        var (one, other) = (was.Attributes().Where(a => a.Name != value).ToList(), now.Attributes().Where(a => a.Name != value).ToList());
        return one.Count == other.Count && one.Zip(other).All(p => p.First.Name == p.Second.Name && p.First.Value == p.Second.Value)
            && was.Nodes().Count() == now.Nodes().Count() && was.Nodes().Zip(now.Nodes()).All(p => XNode.DeepEquals(p.First, p.Second));
    }

    /// <summary>Carries over what was changed in a cell: its value, its formula, its text, its note, what it is held to.</summary>
    void SheetCell(Leaf leaf, XElement own, Written old, Written fresh, bool lettered)
    {
        var (was, now) = (old.At, fresh.At);
        if (was.Name != now.Name)
            own.Name = now.Name;
        static string? Of(XElement e, XName name) => (string?)e.Attribute(name);
        var kind = Office("value-type");
        var valued = Array.Exists(Valued, v => Of(was, v) != Of(now, v));
        if (valued)
        {
            static bool Number(string? type) => type is "float" or "percentage" or "currency";
            if (Of(was, kind) == Of(now, kind) && (Of(own, kind) == Of(now, kind) || Number(Of(own, kind)) && Number(Of(now, kind))))
            {
                foreach (var name in Valued.Where(v => v.LocalName != "value-type" && Of(was, v) != Of(now, v)))
                    own.SetAttributeValue(name, Of(now, name));
            }
            else
            {
                var twice = Of(own, Calcext("value-type")) != null;
                foreach (var name in Valued.Append(Office("currency")))
                    own.SetAttributeValue(name, Of(now, name));
                if (twice && Of(now, Calcext("value-type")) == null)
                    own.SetAttributeValue(Calcext("value-type"), Of(now, kind));
            }
        }
        foreach (var name in Spans.Where(s => Of(was, s) != Of(now, s)))
            own.SetAttributeValue(name, name == Spans[0] ? Loosely(Of(own, name), Of(now, name)) : Of(now, name));
        var (first, second) = (was.Elements(Text("p")).ToList(), now.Elements(Text("p")).ToList());
        var spoken = !first.Select(Letters).SequenceEqual(second.Select(Letters));
        // A formula the workbook could not read has gone with the value it had.
        if ((valued || spoken) && now.Attribute(Table("formula")) == null)
        {
            foreach (var name in Spans[..3])
                own.SetAttributeValue(name, null);
        }
        // What a cell says beside its paragraphs would stand for them.
        if (spoken)
            own.SetAttributeValue(Office("string-value"), Of(now, Office("string-value")));
        var holds = Table("content-validation-name");
        if (Of(was, holds) != Of(now, holds))
            own.SetAttributeValue(holds, Of(now, holds) is { } held ? HeldBy(leaf, Of(own, holds), Of(was, holds), held) : null);
        Noted(own, was.Element(Office("annotation")), now.Element(Office("annotation")));
        Traced(leaf, own, was, now);
        if (!lettered && first.Count == second.Count && first.Zip(second).All(p => XNode.DeepEquals(p.First, p.Second)))
            return;
        var there = own.Elements().Where(Paragraph).ToList();
        var made = second.Select(p => Import(p, master: false)).ToList();
        if (there.Count > 0)
            there[0].AddBeforeSelf(made);
        else if (own.Elements().LastOrDefault(e => e.Name == Office("annotation") || e.Name == Table("detective") || e.Name == Table("cell-range-source")) is { } before)
            before.AddAfterSelf(made);
        else
            own.AddFirst(made);
        there.Remove();
    }

    /// <summary>
    /// A formula with the sheets named as the file named them: without a dollar sign, where it named them so, a sheet is counted from the cell's own, and another one is
    /// meant once the cell is copied to another sheet. A workbook knows nothing of that.
    /// </summary>
    static string? Loosely(string? own, string? now)
    {
        if (own == null || now == null || !now.Contains("[$", StringComparison.Ordinal) && !now.Contains(":$", StringComparison.Ordinal))
            return now;
        var (olds, news) = (References().Matches(own), References().Matches(now));
        if (olds.Count != news.Count)
            return now;
        var at = 0;
        return References().Replace(now, reference =>
        {
            var before = SheetNames().Matches(olds[at++].Value).Select(s => (s.Value, Fixed: s.Index > 0 && olds[at - 1].Value[s.Index - 1] == '$')).ToList();
            var name = 0;
            return FixedNames().Replace(reference.Value, s => name++ < before.Count && before[name - 1] is (var said, false) && said == s.Value.TrimStart('$') ? said : s.Value);
        });
    }

    [GeneratedRegex(@"(?<=[\[:])\$?(?:'(?:[^']|'')+'|[^\s.:'$#\[\]]+)(?=\.)")]
    private static partial Regex FixedNames();

    /// <summary>The letters of a paragraph in a cell.</summary>
    static string Letters(XElement paragraph) => string.Concat(paragraph.DescendantNodes().Select(n => n switch
    {
        XText text => text.Value,
        XElement { Name.LocalName: "s" } blanks => new string(' ', Math.Clamp((int?)blanks.Attribute(Text("c")) ?? 1, 0, 32767)),
        XElement { Name.LocalName: "tab" } => "\t",
        XElement { Name.LocalName: "line-break" } => "\n",
        _ => "",
    }));

    /// <summary>Carries over what was changed in the note of a cell.</summary>
    void Noted(XElement own, XElement? was, XElement? now)
    {
        if (now == null && was == null || now != null && was != null && XNode.DeepEquals(was, now))
            return;
        var there = own.Element(Office("annotation"));
        if (now == null)
        {
            there?.Remove();
            return;
        }
        if (there == null || was == null)
        {
            there?.Remove();
            own.AddFirst(Import(now, master: false));
            return;
        }
        var display = Office("display");
        if ((string?)was.Attribute(display) != (string?)now.Attribute(display))
            there.SetAttributeValue(display, (string?)now.Attribute(display));
        XName creator = OdfNs.Dc + "creator";
        if ((string?)was.Element(creator) != (string?)now.Element(creator))
        {
            there.Elements(creator).Remove();
            if (now.Element(creator) is { } author)
                there.AddFirst(new XElement(author));
        }
        // A place the file gives the box is one on the sheet: it moves with the cell. One it leaves to the program is given only where the box was moved from its cell or made larger.
        var moved = (string?)was.Attribute(OdsWriter.NotePlace) != (string?)now.Attribute(OdsWriter.NotePlace);
        if (moved || there.Attribute(Svg("x")) != null || there.Attribute(Svg("y")) != null)
        {
            foreach (var name in new[] { Svg("width"), Svg("height"), Svg("x"), Svg("y") }.Where(n => moved && there.Attribute(n) == null || (string?)was.Attribute(n) != (string?)now.Attribute(n)))
                there.SetAttributeValue(name, (string?)now.Attribute(name));
            // Where the line to the cell ends is said from the box.
            if (moved)
                there.Attributes().Where(a => a.Name == Draw("caption-point-x") || a.Name == Draw("caption-point-y")).Remove();
        }
        var look = Draw("style-name");
        if (Restyled("graphic", (string?)there.Attribute(look), (string?)was.Attribute(look), (string?)now.Attribute(look), master: false) is var style && style != (string?)there.Attribute(look))
            there.SetAttributeValue(look, style);
        if (was.Elements(Text("p")).ToList() is var olds && now.Elements(Text("p")).ToList() is var news && olds.Count == news.Count && olds.Zip(news).All(p => XNode.DeepEquals(p.First, p.Second)))
            return;
        there.Elements().Where(e => Paragraph(e) || e.Name == Text("list")).ToList().ForEach(e => e.Remove());
        there.Add(now.Elements(Text("p")).Select(p => Import(p, master: false)));
    }
}
