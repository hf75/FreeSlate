using System.Xml.Linq;

namespace FreeSlate.Odf;

// Texts: which of their paragraphs and tables are still there, where what is new comes to stand among them, and what has gone.
sealed partial class OdfMerge
{
    /// <summary>A paragraph or table of a text, with what it stands in.</summary>
    sealed class Block
    {
        public required XElement At { get; init; }

        /// <summary>The numbers of what it was made of, and what tells it from others.</summary>
        public required string? Number { get; init; }
        public required string Key { get; init; }
        public string? Print => (string?)At.Attribute(OdfMarks.Print);
        public bool Text => At.Name.Namespace == OdfNs.Text;

        /// <summary>The sections and indexes round it, from the outer to the inner.</summary>
        public required List<XElement> Outer { get; init; }

        /// <summary>The list it stands in: the outermost, and the item it is in; null for one in none.</summary>
        public XElement? Root { get; init; }
        public XElement? Item { get; init; }

        /// <summary>How deep in it, from 0 on, and whether it is what the item begins with.</summary>
        public int Level { get; init; }
        public bool Labelled { get; init; }

        /// <summary>All of that as a text, by which a place can be told from another.</summary>
        public required string Context { get; init; }

        /// <summary>What it was made of: the elements of the file.</summary>
        public List<XElement> Owns { get; init; } = [];

        /// <summary>Its place in the other document; -1 where it is not in that.</summary>
        public int Other { get; set; } = -1;

        /// <summary>The elements that are it in the file now, and whether these are where they belong.</summary>
        public List<XElement> Places { get; set; } = [];
        public bool Fixed { get; set; }
        public bool Stays { get; set; }
    }

    static readonly HashSet<string> Indexes = ["table-of-content", "illustration-index", "table-index", "object-index", "user-index", "alphabetical-index", "bibliography"];

    /// <summary>Whether an element holds paragraphs that are part of the text round it.</summary>
    static bool Holding(XElement e) => e.Name.Namespace == OdfNs.Text && (e.Name.LocalName is "list" or "list-item" or "list-header" or "numbered-paragraph" || Outer(e));

    /// <summary>Whether that is a part of the text, as a section and an index are.</summary>
    static bool Outer(XElement e) => e.Name.Namespace == OdfNs.Text && (e.Name.LocalName is "section" or "index-body" or "index-title" || Indexes.Contains(e.Name.LocalName));

    static bool Paragraph(XElement e) => e.Name == Text("p") || e.Name == Text("h");

    static IEnumerable<XElement> BlocksIn(XElement holder)
    {
        foreach (var e in holder.Elements())
        {
            if (Paragraph(e) || e.Name == Table("table"))
                yield return e;
            else if (Holding(e))
            {
                foreach (var inner in BlocksIn(e))
                    yield return inner;
            }
        }
    }

    /// <summary>The paragraphs and tables of a text of one of the two documents written.</summary>
    List<Block> BlocksOf(XElement? holder, Side side)
    {
        var result = new List<Block>();
        if (holder == null)
            return result;
        var counted = new Dictionary<XElement, string>(ReferenceEqualityComparer.Instance);
        var times = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var e in BlocksIn(holder))
        {
            var chain = e.Ancestors().TakeWhile(a => a != holder).ToList();
            var (outer, lists) = (chain.Where(Outer).Reverse().ToList(), chain.Where(a => a.Name == Text("list")).ToList());
            var item = chain.Find(a => a.Name == Text("list-item") || a.Name == Text("list-header"));
            var labelled = item != null && item.Name == Text("list-item") && item.Elements().First() == e;
            var style = lists.Count > 0 && (string?)lists[^1].Attribute(Text("style-name")) is { } named ? side.Looks.List(named) is { } list ? IdentityOf(list, side) : named : null;
            var context = string.Concat(outer.Select(o =>
            {
                if (!counted.TryGetValue(o, out var said))
                {
                    said = (string?)o.Attribute(OdfMarks.Number) ?? (o.Name != Text("section") ? o.Name.LocalName : (string?)o.Attribute(Text("display")) == "none" ? "hidden" : "section");
                    times[said] = times.GetValueOrDefault(said) + 1;
                    counted[o] = said = o.Attribute(OdfMarks.Number) != null ? said + "#" + Say(times[said]) : said;
                }
                return said + "/";
            })) + "|" + (style != null ? $"{style}|{Say(lists.Count)}|{(labelled ? 1 : 0)}" : "");
            var number = (string?)e.Attribute(OdfMarks.Number);
            var print = (string?)e.Attribute(OdfMarks.Print);
            result.Add(new Block
            {
                At = e, Number = number, Key = number is null or "0" ? print != null ? "=" + print : "~" + Canon(e, side, master: false) : e.Name.LocalName[0] == 't' ? "t" + number : number, Outer = outer, Context = context,
                // What the outline numbers is in no list in the file.
                Root = style == "Outline" ? null : lists.LastOrDefault(), Item = style == "Outline" ? null : item, Level = lists.Count - 1, Labelled = labelled,
                Owns = [.. (number ?? "").Split(' ').Select(n => original.Numbered.GetValueOrDefault(n)).Where(o => o != null && (e.Name == Table("table") ? o.Name == e.Name : Paragraph(o))).Select(o => o!)],
            });
        }
        return result;
    }

    /// <summary>The sections, indexes and lists of the document as it is now, by those of the file they are.</summary>
    readonly Dictionary<XElement, XElement> holders = new(ReferenceEqualityComparer.Instance);

    /// <summary>Sections of the document as it is now the file has none for, though what stands in them is there.</summary>
    readonly HashSet<XElement> loose = new(ReferenceEqualityComparer.Instance);

    /// <summary>Paragraphs and tables that have gone from their places, and are to be found elsewhere now.</summary>
    readonly List<XElement> leaving = [];

    /// <summary>Says of a piece of the file that it has its place, with all that is in it.</summary>
    bool Claim(XElement own)
    {
        if (!used.Add(own))
            return false;
        foreach (var inner in own.Descendants().Where(e => e.Attribute(OdfMarks.Number) != null))
            used.Add(inner);
        return true;
    }

    bool Of(XElement own, bool master) => own.AncestorsAndSelf().Last() == (master ? original.Styles : original.Content);

    /// <summary>Carries over into a text of the file — its body, a header, a note, a box, a cell — what was changed in it.</summary>
    void Story(XElement own, XElement was, XElement now, bool master)
    {
        var (a, b) = (BlocksOf(was, before), BlocksOf(now, after));
        var pairs = Shared([.. a.Select(x => x.Key)], [.. b.Select(x => x.Key)]);
        foreach (var (i, j) in pairs)
            (a[i].Other, b[j].Other) = (j, i);
        // What nobody touched stays as it is.
        foreach (var (i, j) in pairs)
        {
            if (a[i].Print != b[j].Print || a[i].Print == null && a[i].Owns.Count > 0)
                continue;
            b[j].Fixed = true;
            var stands = a[i].Owns.Count > 0 && a[i].Owns.All(o => !used.Contains(o) && Of(o, master));
            if (stands)
                b[j].Places = [.. a[i].Owns.Where(Claim)];
            else if (a[i].Owns.Count > 0)
                b[j].Places = [Import(b[j].At, master)];
            b[j].Stays = stands && a[i].Context == b[j].Context;
        }
        Learn(a, b, own);

        var (i0, j0) = (0, 0);
        foreach (var (i, j) in pairs.Append((a.Count, b.Count)))
        {
            if (i > i0 || j > j0)
            {
                // What is new there is made like what stands beside it.
                var beside = new[] { j0 - 1, j }.Where(n => n >= 0 && n < b.Count && b[n] is { Fixed: true, Text: true, Other: >= 0 } one && one.Places.Count > 0 && one.Places.SequenceEqual(a[one.Other].Owns)).Select(n => b[n]).FirstOrDefault();
                Group(a.GetRange(i0, i - i0), b.GetRange(j0, j - j0), beside != null ? (a[beside.Other], beside) : null, master);
            }
            if (i < a.Count)
                (i0, j0) = b[j].Fixed ? (i + 1, j + 1) : (i, j);
        }
        foreach (var block in b.Where(x => !x.Fixed && x.Other >= 0))
            block.Stays = block.Places.Count > 0 && block.Places.SequenceEqual(a[block.Other].Owns) && a[block.Other].Context == block.Context;

        // One that is made of others than it was stays as well, where these stand between its neighbours.
        var nexts = new Block?[b.Count + 1];
        for (var j = b.Count - 1; j >= 0; j--)
            nexts[j] = b[j].Stays ? b[j] : nexts[j + 1];
        var holds = new Dictionary<XElement, int>(ReferenceEqualityComparer.Instance);
        for (var i = 0; i < a.Count; i++)
        {
            foreach (var one in a[i].Owns)
                holds.TryAdd(one, i);
        }
        var least = -1;
        for (var j = 0; j < b.Count; j++)
        {
            var block = b[j];
            if (block.Stays)
                least = block.Other;
            else if (block.Places.Count > 0 && block.Places.All(p => p.Parent != null && holds.TryGetValue(p, out var i) && i > least && i < (nexts[j]?.Other ?? a.Count) && a[i].Context == block.Context))
                (block.Stays, least) = (true, block.Places.Max(p => holds[p]));
        }
        for (var j = b.Count - 1; j >= 0; j--)
            nexts[j] = b[j].Stays ? b[j] : nexts[j + 1];

        // Each comes behind the one before it.
        Block? previous = null;
        for (var j = 0; j < b.Count; j++)
        {
            var block = b[j];
            if (block.Places.Count == 0)
                continue;
            if (!block.Stays)
            {
                var next = nexts[j + 1];
                foreach (var place in block.Places)
                {
                    if (place.Parent != null)
                        Leave(place);
                }
                var (at, last) = (block, previous);
                foreach (var place in block.Places)
                {
                    Stand(place, at, last, next, own, master);
                    last = new Block { At = block.At, Number = null, Key = "", Outer = block.Outer, Root = block.Root, Item = block.Item, Level = block.Level, Labelled = false, Context = block.Context, Places = [place] };
                }
            }
            previous = block;
        }

        // How it begins and what its list counts from depends on what stands before it.
        var firsts = (Was: First(a), Now: First(b));
        foreach (var block in b.Where(x => x.Stays && x.Other >= 0))
        {
            // Where several paragraphs of the file are one here, the last says what it looks like.
            var (old, place) = (a[block.Other], block.Places[^1]);
            if (block.Fixed)
                Begin(place, old.At, block.At, master);
            if (block.Root == null || old.Root == null || !block.Labelled || place.Parent is not { } item || item.Name != Text("list-item"))
                continue;
            var (start, starts) = ((string?)old.Item!.Attribute(Text("start-value")), (string?)block.Item!.Attribute(Text("start-value")));
            if (start != starts)
                item.SetAttributeValue(Text("start-value"), starts);
            if (firsts.Was.Contains(old.At) && firsts.Now.Contains(block.At))
            {
                var root = place.Ancestors(Text("list")).Last(l => l.AncestorsAndSelf().Contains(own));
                XElement? Follows(XElement list, Side side) => (string?)list.Attribute(Text("continue-list")) is { } id && side.Ids.GetValueOrDefault(id) is { } other ? holders.GetValueOrDefault(other) : null;
                var (on, onto) = (Follows(old.Root, before), Follows(block.Root, after));
                if ((old.Root.Attribute(Text("continue-list")) == null) != (block.Root.Attribute(Text("continue-list")) == null) || on != onto)
                {
                    root.SetAttributeValue(Text("continue-numbering"), null);
                    root.SetAttributeValue(Text("continue-list"), (string?)block.Root.Attribute(Text("continue-list")) is { } id ? ListId(id) : null);
                }
            }
        }

        // What is no longer there goes, but for what has only gone elsewhere.
        var mine = b.Select(x => x.At).ToHashSet<XElement>(ReferenceEqualityComparer.Instance);
        foreach (var gone in a)
        {
            foreach (var element in gone.Owns.Where(o => !used.Contains(o) && o.Parent != null))
            {
                if (gone.Number != null && owners.TryGetValue(gone.Number, out var there) && !mine.Contains(there))
                    leaving.Add(element);
                else
                    Leave(element);
            }
        }
        foreach (var holder in emptied.ToList())
            Empty(holder);
        emptied.Clear();

        static HashSet<XElement> First(List<Block> blocks)
        {
            var (seen, result) = (new HashSet<XElement>(ReferenceEqualityComparer.Instance), new HashSet<XElement>(ReferenceEqualityComparer.Instance));
            foreach (var block in blocks.Where(x => x.Root != null))
            {
                if (seen.Add(block.Root!))
                    result.Add(block.At);
            }
            return result;
        }
    }

    /// <summary>What an element of the file held that has been taken out of it.</summary>
    readonly List<XElement> emptied = [];

    /// <summary>Takes a paragraph or table out of its place.</summary>
    void Leave(XElement element)
    {
        if (element.Parent is { } parent)
            emptied.Add(parent);
        element.Remove();
    }

    /// <summary>Takes a list, an item or a part of the text away nothing is left in.</summary>
    static void Empty(XElement holder)
    {
        while (holder.Parent is { } parent && Holding(holder) && !holder.Elements().Any(e => e.Name != Text("number") && e.Name != Text("soft-page-break") && !e.Name.LocalName.EndsWith("-source", StringComparison.Ordinal)))
        {
            holder.Remove();
            holder = parent;
        }
        // An index without lines goes with what it was made by, one without a title stays.
        if (holder.Name.Namespace == OdfNs.Text && Indexes.Contains(holder.Name.LocalName) && holder.Element(Text("index-body")) == null && holder.Parent is { } round)
        {
            holder.Remove();
            Empty(round);
        }
    }

    /// <summary>Finds which sections, indexes and lists of the file those of the document as it is now are, by what stands in them.</summary>
    void Learn(List<Block> a, List<Block> b, XElement own)
    {
        void Match(Block block, XElement place)
        {
            var chain = place.Ancestors().TakeWhile(e => e != own).Reverse().ToList();
            var at = 0;
            foreach (var outer in block.Outer)
            {
                var number = (string?)outer.Attribute(OdfMarks.Number);
                var found = chain.FindIndex(at, e => e.Name == outer.Name && (outer.Name != Text("section") || number != null && (string?)e.Attribute(OdfMarks.Number) == number));
                if (found >= 0)
                {
                    at = found + 1;
                    if (!holders.ContainsKey(outer) && !holders.ContainsValue(chain[found]))
                        holders[outer] = chain[found];
                }
                else if (!holders.ContainsKey(outer))
                    loose.Add(outer);
            }
            if (block.Root != null && chain.Find(e => e.Name == Text("list")) is { } list)
                holders.TryAdd(block.Root, list);
        }
        var had = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var block in a.Where(x => x.Owns.Count > 0 && x.Owns[0].Parent != null))
        {
            var chain = block.Owns[0].Ancestors().TakeWhile(e => e != own).Reverse().ToList();
            foreach (var outer in block.Outer.Where(o => o.Name != Text("section")))
            {
                if (chain.Find(e => e.Name == outer.Name) is { } there)
                    had.TryAdd(outer, there);
            }
            if (block.Root != null && chain.Find(e => e.Name == Text("list")) is { } list)
                holders.TryAdd(block.Root, list);
        }
        foreach (var block in b.Where(x => x.Other >= 0 && a[x.Other].Owns.Count > 0 && a[x.Other].Owns[0].Parent != null))
        {
            if (a[block.Other].Context == block.Context)
                Match(block, a[block.Other].Owns[0]);
        }
        // An index all lines of which were made anew is the one of its kind and name.
        foreach (var index in b.SelectMany(x => x.Outer).Distinct().Where(o => Indexes.Contains(o.Name.LocalName) && !holders.ContainsKey(o)).ToList())
        {
            var candidates = had.Keys.Where(k => k.Name == index.Name && !holders.ContainsValue(had[k])).ToList();
            var match = candidates.Find(k => (string?)k.Attribute(Text("name")) == (string?)index.Attribute(Text("name"))) ?? candidates.FirstOrDefault();
            if (match == null)
                continue;
            loose.Remove(index);
            holders[index] = had[match];
            foreach (var part in index.Elements().Where(Outer))
            {
                if (had[match].Element(part.Name) is { } there)
                    holders[part] = there;
                foreach (var title in part.Elements().Where(Outer))
                {
                    if (had[match].Descendants(title.Name).FirstOrDefault() is { } inner)
                        holders[title] = inner;
                }
            }
        }
        foreach (var section in b.SelectMany(x => x.Outer).Distinct().Where(o => !holders.ContainsKey(o) && !loose.Contains(o)).ToList())
        {
            if ((string?)section.Attribute(OdfMarks.Number) is { } number && original.Numbered.TryGetValue(number, out var there) && there.Name == section.Name && !holders.ContainsValue(there) && there.Ancestors().Contains(own))
                holders[section] = there;
        }
    }

    /// <summary>Finds the elements for some that follow one another and were changed, in place of others.</summary>
    /// <param name="beside">A paragraph next to them that is still what it was.</param>
    void Group(List<Block> was, List<Block> now, (Block Was, Block Now)? beside, bool master)
    {
        var known = was.Where(x => x.Text && x.Number != null).Select(x => x.Number!).ToHashSet(StringComparer.Ordinal);
        foreach (var block in now)
        {
            if (block.Text && (block.Number == null || known.Contains(block.Number) || !before.Numbered.TryGetValue(block.Number, out var old) || !Paragraph(old)))
                continue;
            if (!block.Text && block.Other >= 0 && was.Find(x => x.Key == block.Key) is { Owns: [var own] } table && Of(own, master) && used.Add(own))
            {
                Grid(own, table.At, block.At, master);
                block.Places = [own];
                continue;
            }
            // A paragraph or table that stood elsewhere, or is new.
            block.Places = [Piece(block.At, master)];
        }
        var (texts, words) = (was.Where(x => x.Text).ToList(), now.Where(x => x.Text && x.Places.Count == 0).ToList());
        if (words.Count == 0)
            return;
        var (at, there, here) = (texts.Select(x => x.At).ToList(), texts.Select(x => x.Owns.All(o => !used.Contains(o) && Of(o, master)) ? x.Owns : []).ToList(), words.Select(x => x.At).ToList());
        var still = beside != null && words.Exists(x => x.Number is null or "0") ? 1 : 0;
        if (still > 0)
        {
            at.Insert(0, beside!.Value.Was.At);
            there.Insert(0, beside.Value.Was.Owns);
            here.Insert(0, beside.Value.Now.At);
        }
        var made = Paragraphs(at, there, here, master, still);
        for (var i = 0; i < words.Count; i++)
            words[i].Places = made[still + i];
    }

    /// <summary>A piece of the document as it is now for the file: that of the file itself where it is one of it, with what was changed in it; else a copy.</summary>
    XElement Piece(XElement now, bool master)
    {
        var numbered = now.Name == Draw("a") ? now.Elements().FirstOrDefault() ?? now : now;
        if ((string?)numbered.Attribute(OdfMarks.Number) is not { } number || !original.Numbered.TryGetValue(number, out var own) || used.Contains(own) || !before.Numbered.TryGetValue(number, out var was)
            || !Of(own, master) || owners.GetValueOrDefault(number) != numbered || own.Name != numbered.Name && !(Paragraph(own) && Paragraph(numbered)) || was.Name != numbered.Name && !Paragraph(own))
            return Import(now, master);
        if (Paragraph(own) && !Untouched(numbered))
        {
            var made = Paragraphs([was], [[own]], [numbered], master)[0][0];
            if (made != own && own.Parent != null)
                Leave(own);
            if (made.Parent != null)
                Leave(made);
            return made;
        }
        if (own.Name == Table("table") && !Untouched(numbered))
        {
            used.Add(own);
            Grid(own, was, numbered, master);
        }
        else if (Paragraph(own) || own.Name == Table("table"))
            Claim(own);
        else if (Shaped(own))
            used.Add(own);
        else
            return Import(now, master);
        var whole = own.Parent is { } around && around.Name == Draw("a") && around.Elements().Count() == 1 ? around : own;
        if (whole.Parent != null)
            Leave(whole);
        return whole;
    }

    /// <summary>Whether an element is one that is changed where it stands: a drawing, a note, a remark.</summary>
    static bool Shaped(XElement e) => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is not ("text-box" or "image" or "page") || e.Name == Text("note") || e.Name == Office("annotation") || e.Name == OdfNs.Dr3d + "scene";

    // Where what is new comes to stand.

    /// <summary>What a paragraph leaves behind as the outermost when the text goes on elsewhere: the list it stands in, or a part of the text the next one is not in.</summary>
    XElement Top(XElement e, XElement holder)
    {
        var chain = e.AncestorsAndSelf().TakeWhile(x => x != holder).ToList();
        if (chain.LastOrDefault(x => x != e && Outer(x) && (holders.ContainsValue(x) || (string?)x.Attribute(OdfMarks.Number) is { } number && before.Numbered.ContainsKey(number))) is { } left)
            return left;
        return chain.TakeWhile(x => !Outer(x)).Last();
    }

    /// <summary>The items of lists an element stands in, from the outer to the inner.</summary>
    static List<XElement> Items(XElement e, XElement holder) => [.. e.Ancestors().TakeWhile(x => x != holder && !Outer(x)).Where(x => x.Name == Text("list-item") || x.Name == Text("list-header")).Reverse()];

    /// <summary>Puts a paragraph or table where it belongs in the file: behind what stands before it now, or before what follows.</summary>
    void Stand(XElement x, Block block, Block? previous, Block? next, XElement own, bool master)
    {
        var (p, n) = (previous?.Places[^1], next?.Places[0]);
        var holder = HolderFor(block, own, p, n);
        bool Beside(XElement? e) => e != null && e.Ancestors().Contains(holder) && !Outer(Top(e, holder));
        if (block.Root is { } root)
        {
            if (Beside(p) && previous!.Root == root)
            {
                Follow(x, block, p!, holder, master);
                return;
            }
            if (Beside(n) && next!.Root == root && Items(n!, holder) is { Count: > 0 } ahead)
            {
                var item = Shell(block.Item!, master);
                if (block.Level < ahead.Count - 1)
                {
                    // What follows stands deeper: it is a part of the item this one begins.
                    ahead[block.Level].AddFirst(x);
                    ahead[block.Level].Name = item.Name;
                    ahead[block.Level].SetAttributeValue(Text("start-value"), (string?)item.Attribute(Text("start-value")));
                    return;
                }
                item.Add(x);
                for (var level = block.Level; level > ahead.Count - 1; level--)
                    item = new XElement(Text("list-item"), new XElement(Text("list"), item));
                ahead[^1].AddBeforeSelf(item);
                return;
            }
            var list = Shell(root, master);
            var inner = Shell(block.Item!, master);
            inner.Add(x);
            for (var level = block.Level; level > 0; level--)
                inner = new XElement(Text("list-item"), new XElement(Text("list"), inner));
            list.Add(inner);
            holders[root] = x = list;
        }
        else if (Beside(p) && previous!.Root == null && p!.Parent is { } item && item != holder && (item.Name == Text("list-item") || item.Name == Text("list-header")) && Margin(previous.At, master) == Margin(block.At, master))
        {
            // It goes on in the item, as the one before it does.
            p.AddAfterSelf(x);
            return;
        }
        // The title of an index stands within it, which Office has no word for: what comes between it and the lines goes with the title.
        if (p?.Ancestors(Text("index-title")).FirstOrDefault() is { } title && n != null && title != holder && title.Ancestors().Contains(holder) && title.Ancestors().FirstOrDefault(e => Indexes.Contains(e.Name.LocalName)) is { } index && n.Ancestors().Contains(index))
            holder = title;
        Insert(x, holder, p, n);
    }

    string? Margin(XElement e, bool master) => Paragraph(e) ? after.Looks.Look("paragraph", (string?)e.Attribute(Text("style-name")), "paragraph", master)[Fo("margin-left")] : null;

    /// <summary>Puts a paragraph of a list behind another one of it.</summary>
    void Follow(XElement x, Block block, XElement p, XElement holder, bool master)
    {
        if (p.Parent is { } single && single.Name == Text("numbered-paragraph"))
        {
            var again = new XElement(single.Name, single.Attributes().Where(a => a.Name != OdfNs.Xml + "id" && a.Name != Text("start-value") && a.Name != OdfMarks.Number));
            again.SetAttributeValue(Text("level"), Say(block.Level + 1));
            again.Add(x);
            single.AddAfterSelf(again);
            return;
        }
        var items = Items(p, holder);
        // A paragraph its style numbers is in no list.
        if (items.Count == 0 || !block.Labelled)
        {
            p.AddAfterSelf(x);
            return;
        }
        var item = Shell(block.Item!, master);
        item.Add(x);
        if (block.Level < items.Count)
        {
            var at = items[block.Level];
            if (Divide(at, p) is { } rest)
            {
                var nodes = rest.Nodes().ToList();
                rest.RemoveNodes();
                item.Add(nodes);
            }
            at.AddAfterSelf(item);
            return;
        }
        var direct = p.AncestorsAndSelf().First(e => e.Parent == items[^1]);
        if (block.Level == items.Count && direct.ElementsAfterSelf().FirstOrDefault() is { } follows && follows.Name == Text("list"))
        {
            follows.AddFirst(item);
            return;
        }
        for (var level = block.Level; level > items.Count; level--)
            item = new XElement(Text("list-item"), new XElement(Text("list"), item));
        direct.AddAfterSelf(new XElement(Text("list"), item));
    }

    /// <summary>What follows an element in one that holds it, as another one like that; null where nothing does.</summary>
    static XElement? Divide(XElement top, XElement behind)
    {
        XElement? tail = null;
        for (var e = behind; e != top; e = e.Parent!)
        {
            var parent = e.Parent!;
            var rest = e.NodesAfterSelf().ToList();
            if (tail == null && !rest.Exists(n => n is XElement))
                continue;
            foreach (var node in rest)
                node.Remove();
            var copy = new XElement(parent.Name, parent.Attributes().Where(a => a.Name != OdfNs.Xml + "id" && a.Name != Text("id") && a.Name != Text("start-value") && a.Name != OdfMarks.Number), tail, rest);
            if (copy.Name == Text("list-item") && copy.Elements().First().Name != Text("list"))
                copy.Name = Text("list-header");
            tail = copy;
        }
        return tail;
    }

    /// <summary>Puts an element into a part of the text behind one that stands in it, or before another.</summary>
    void Insert(XElement x, XElement holder, XElement? p, XElement? n)
    {
        if (p != null && p.Ancestors().Contains(holder))
        {
            var top = Top(p, holder);
            if (top != p && top.Name == Text("list") && Divide(top, p) is { } tail)
            {
                tail.SetAttributeValue(Text("continue-numbering"), null);
                tail.SetAttributeValue(Text("continue-list"), IdFor(top));
                top.AddAfterSelf(tail);
            }
            top.AddAfterSelf(x);
        }
        else if (n != null && n.Ancestors().Contains(holder))
            Top(n, holder).AddBeforeSelf(x);
        else if (holder.Elements().LastOrDefault(e => e.Name == Draw("enhanced-geometry") || e.Name == Draw("glue-point") || Paragraph(e)) is { } last && last.Name == Draw("enhanced-geometry"))
            last.AddBeforeSelf(x);
        else
            holder.Add(x);
    }

    /// <summary>The id of a list of the file, given to it where it has none.</summary>
    string IdFor(XElement list)
    {
        if ((string?)list.Attribute(OdfNs.Xml + "id") is { Length: > 0 } known)
            return known;
        var id = "list1";
        for (var i = 1; usedIds.Contains(id) || !newIds.Add(id); i++)
            id = "list" + Say(i);
        list.SetAttributeValue(OdfNs.Xml + "id", id);
        return id;
    }

    /// <summary>What the list of the document as it is now that has an id is called in the file.</summary>
    string ListId(string id)
    {
        if (after.Ids.GetValueOrDefault(id) is not { } list)
            return IdOf(id);
        if (holders.TryGetValue(list, out var there))
            return IdFor(there);
        // One in a part of the document nobody changed: the list its first paragraph stands in.
        return list.Descendants().Select(e => (string?)e.Attribute(OdfMarks.Number)).FirstOrDefault(n => n != null)?.Split(' ')[0] is { } number && original.Numbered.TryGetValue(number, out var own)
            && own.Ancestors().TakeWhile(a => a.Name.Namespace == OdfNs.Text && a.Name.LocalName.StartsWith("list", StringComparison.Ordinal)).LastOrDefault() is { } top ? IdFor(top) : IdOf(id);
    }

    /// <summary>The part of the text a paragraph belongs to, made where the file does not have it.</summary>
    XElement HolderFor(Block block, XElement own, XElement? p, XElement? n)
    {
        var holder = own;
        foreach (var outer in block.Outer)
        {
            if (loose.Contains(outer))
                continue;
            if (holders.TryGetValue(outer, out var known) && known.Parent != null)
            {
                holder = known;
                continue;
            }
            var made = Shell(outer, master: false);
            foreach (var source in outer.Elements().Where(e => e.Name.LocalName.EndsWith("-source", StringComparison.Ordinal)))
                made.Add(Import(source, master: false));
            Insert(made, holder, p, n);
            holders[outer] = made;
            holder = made;
        }
        return holder;
    }

    // What was changed at a piece itself.

    /// <summary>Carries over what a paragraph, a table, a shape says of itself: its style with what was changed in it, and all else that is said another way now.</summary>
    /// <param name="letters">Whether what a paragraph's style says of its letters counts.</param>
    void Reform(XElement own, XElement was, XElement now, bool master, Func<XName, bool>? but = null, bool letters = true)
    {
        if (was.Name != now.Name && own.Name != now.Name)
            own.Name = now.Name;
        foreach (var name in was.Attributes().Concat(now.Attributes()).Select(a => a.Name).Distinct().ToList())
        {
            if (Passed(now, name) || but?.Invoke(name) == true || name.Namespace == Ns.A && !ours)
                continue;
            var (first, second) = (was.Attribute(name), now.Attribute(name));
            if (Reference(now, name) is (Look, var family))
            {
                if (Restyled(family, (string?)own.Attribute(name), first?.Value, second?.Value, master, letters: letters) is var style && style != (string?)own.Attribute(name))
                    own.SetAttributeValue(name, style);
                continue;
            }
            if (first != null && second != null && Meaning(before, was, first, master) == Meaning(after, now, second, master) || first == null && second == null)
                continue;
            if (second == null)
                own.SetAttributeValue(name, null);
            else
                Say(own, name, first?.Value, Translated(now, second, master));
        }
    }

    /// <summary>Carries over how a paragraph or table begins, which is a matter of what stands before it: a page, one of a page style, a page number.</summary>
    void Begin(XElement own, XElement was, XElement now, bool master)
    {
        var (attribute, family) = was.Name == Table("table") ? (Table("style-name"), "table") : (Text("style-name"), "paragraph");
        string Begins(XElement e, Side side)
        {
            if (side.Looks.Find(family, (string?)e.Attribute(attribute), master) is not { Automatic: true } style)
                return "||";
            var properties = style.Element.Element(Style(family + "-properties"));
            var page = style.Attribute(Style("master-page-name"));
            return $"{(page is { Length: > 0 } ? PageOf(side, page) : page)}|{(string?)properties?.Attribute(Fo("break-before"))}|{(string?)properties?.Attribute(Style("page-number"))}";
        }
        if (Begins(was, before) == Begins(now, after))
            return;
        var name = (string?)own.Attribute(attribute);
        if (Restyled(family, name, (string?)was.Attribute(attribute), (string?)now.Attribute(attribute), master, context: true) is var style && style != name)
            own.SetAttributeValue(attribute, style);
    }

    /// <summary>Carries over what was changed in the drawings, notes and remarks, wherever they stand, and takes away those that have gone.</summary>
    void Objects()
    {
        foreach (var (number, was) in before.Numbered)
        {
            if (!Shaped(was) || !original.Numbered.TryGetValue(number, out var own) || own.Name != was.Name && own.Name != Draw("control") || own.Parent == null)
                continue;
            if (!owners.TryGetValue(number, out var now))
            {
                var whole = own.Parent.Name == Draw("a") ? own.Parent : own;
                whole.Remove();
            }
            else if ((string?)was.Attribute(OdfMarks.Print) != (string?)now.Attribute(OdfMarks.Print) && now.Name == was.Name)
            {
                if (own.Name == was.Name)
                    Object(own, was, now, !Of(own, master: false));
                else if (!Field(own, was, now, !Of(own, master: false)))
                    own.ReplaceWith(Import(now, !Of(own, master: false)));
            }
        }
    }

    /// <summary>Carries over what was changed in the shapes a control of a form is shown as; false where its form has no words for it.</summary>
    bool Field(XElement own, XElement was, XElement now, bool master)
    {
        if (!Control(own, was, now))
            return false;
        Reform(own, was, now, master, name => name == Office("name"));
        // The first shape of one drawn in parts is as large as the control.
        if (now.Name == Draw("g") && was.Elements().FirstOrDefault(IsShape) is { } first && now.Elements().FirstOrDefault(IsShape) is { } second)
        {
            foreach (var spot in Spots.Where(s => (string?)first.Attribute(s) != (string?)second.Attribute(s)))
                own.SetAttributeValue(spot, (string?)second.Attribute(spot));
        }
        return true;
    }

    /// <summary>Takes away what was to stand elsewhere, and does not, and what nothing is left in.</summary>
    void Gone()
    {
        foreach (var element in leaving.Where(e => !used.Contains(e) && e.Parent != null))
        {
            var parent = element.Parent!;
            element.Remove();
            Empty(parent);
        }
        foreach (var holder in emptied)
            Empty(holder);
    }

    /// <summary>Carries over what was changed in one of them.</summary>
    /// <param name="placed">Whether it has its new place already.</param>
    void Object(XElement own, XElement was, XElement now, bool master, bool placed = false)
    {
        Reform(own, was, now, master, name => name == Text("anchor-page-number") || name == Office("name") || placed && Spots.Contains(name));
        // What is in it has its place there until now.
        foreach (var inner in own.Descendants().Where(e => e.Attribute(OdfMarks.Number) != null))
            used.Remove(inner);
        // Its text, where it holds that itself, or in a box or a body of its own, or where it was typed onto the picture.
        if (now.Name.Namespace == OdfNs.Draw && now.Name.LocalName is not ("frame" or "g" or "a") || now.Name == Office("annotation"))
            Story(own.Name == Draw("frame") && (own.Element(Draw("text-box")) ?? own.Elements(Draw("image")).FirstOrDefault(i => i.Elements().Any(Paragraph))) is { } boxed ? boxed : own, was, now, master);
        foreach (var part in new[] { Draw("text-box"), Text("note-body") })
        {
            if (own.Element(part) is { } box && was.Element(part) is { } old && now.Element(part) is { } fresh)
            {
                Reform(box, old, fresh, master);
                Story(box, old, fresh, master);
            }
        }
        // All else that is in it by what it comes to.
        bool Other(XElement e) => !Paragraph(e) && !Holding(e) && e.Name != Table("table") && e.Name != Draw("text-box") && e.Name != Text("note-body") && !((Paged || tells != null) && now.Name == Draw("g") && (e.Name == Draw("a") || IsShape(e)));
        var names = was.Elements().Concat(now.Elements()).Where(Other).Select(e => e.Name).Distinct().ToList();
        foreach (var name in names)
        {
            var (first, second) = (was.Elements(name).ToList(), now.Elements(name).ToList());
            if (first.Count == second.Count && first.Zip(second).All(x => Canon(x.First, before, master) == Canon(x.Second, after, master)))
                continue;
            if (name == Draw("object") && first is [var shown] && second is [var shows] && own.Elements(name).ToList() is [var chart] && Charted(chart, shown, shows))
                continue;
            // The same form in another size: how the file says it goes with the size.
            if (name == Draw("enhanced-geometry") && first is [var form] && second is [var same] && Form(form) is { } said && said == Form(same))
                continue;
            var there = own.Elements(name).ToList();
            var fresh = second.Select(e => Import(e, master)).ToList();
            if (there.Count > 0)
                there[0].AddBeforeSelf(fresh);
            else if (name == Draw("text-box") || name == Draw("image") || name == Draw("object") || name == Draw("object-ole"))
                own.AddFirst(fresh);
            else
                own.Add(fresh);
            there.Remove();
            // The picture of an object shows what it was.
            if ((name == Draw("object") || name == Draw("object-ole")) && own.Element(Draw("image")) is { } picture && now.Element(Draw("image")) == null)
                picture.Remove();
        }
    }

    /// <summary>What the form of a drawn shape is, whatever its size: as the document has it.</summary>
    static string? Form(XElement geometry) => geometry.Elements().Where(e => e.Name.Namespace == Ns.A).Select(e => e.ToString(SaveOptions.DisableFormatting)).ToList() is { Count: > 0 } said
        ? string.Concat(said) + (string?)geometry.Attribute(Draw("text-rotate-angle")) : null;

    /// <summary>Carries over what the parts of the text say of themselves: their columns, whether they are shown.</summary>
    void Sections()
    {
        foreach (var (number, now) in owners)
        {
            if (now.Name == Text("section") && before.Numbered.TryGetValue(number, out var was) && was.Name == now.Name && original.Numbered.TryGetValue(number, out var own) && own.Parent != null && holders.GetValueOrDefault(now) == own)
                Reform(own, was, now, !Of(own, master: false));
        }
    }
}
