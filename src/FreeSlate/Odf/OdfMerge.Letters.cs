using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// Paragraphs, letter by letter: those that are still there keep the elements of the file they stand in, and what the document as it is now has more comes between them.
sealed partial class OdfMerge
{
    /// <summary>A letter of a paragraph, or something else that stands among them: a field, a mark, a note, a drawing, the paragraph's end.</summary>
    sealed class Atom
    {
        /// <summary>What it is, for the two documents written.</summary>
        public required string Key { get; init; }

        /// <summary>What it is, for the file and the document written of it.</summary>
        public required string Like { get; init; }

        /// <summary>The elements round it within the paragraph, from the outer to the inner.</summary>
        public required XElement[] Around { get; init; }
        public required XObject Node { get; init; }

        /// <summary>Which part of a text it is, with the blanks that count for nothing beside it; or which of the blanks of an element.</summary>
        public int From { get; init; }
        public int To { get; set; }

        /// <summary>The field that shows it, by its place among the atoms; -1 for a letter of the text itself.</summary>
        public int Field { get; init; } = -1;
        public bool Letter { get; init; }
        public bool Shows { get; init; }

        /// <summary>Which of the paragraphs it stands in.</summary>
        public required int Paragraph { get; init; }

        /// <summary>Its place in the other document; -1 where it is not in that.</summary>
        public int Other { get; set; } = -1;
        public bool Ends => Key == End;
    }

    const string End = "\u00B6";

    static readonly string[] Signs = [.. Enumerable.Range(0, 256).Select(i => ((char)i).ToString())];

    static readonly HashSet<string> NoFields =
    [
        "s", "tab", "line-break", "span", "a", "meta", "ruby", "note", "bookmark", "bookmark-start", "bookmark-end", "reference-mark", "reference-mark-start", "reference-mark-end", "change", "change-start", "change-end",
        "alphabetical-index-mark", "alphabetical-index-mark-start", "alphabetical-index-mark-end", "toc-mark", "toc-mark-start", "toc-mark-end", "user-index-mark", "user-index-mark-start", "user-index-mark-end",
        "soft-page-break", "script", "number",
    ];

    /// <summary>Whether white space counts for nothing behind an element among letters, as the reader has it, where that was so before it or not.</summary>
    static bool Blank(XElement e, bool before)
    {
        if (e.Name.Namespace == OdfNs.Text)
            return before && e.Name.LocalName is not ("s" or "tab" or "line-break" or "note" or "ruby") && NoFields.Contains(e.Name.LocalName);
        return before && (e.Name.Namespace == OdfNs.Office || e.Name.Namespace == OdfNs.Loext && e.Name.LocalName != "content-control");
    }

    /// <summary>The atoms of paragraphs that follow one another, each with its end.</summary>
    List<Atom> Atoms(IReadOnlyList<XElement?> paragraphs, Side side)
    {
        var result = new List<Atom>();
        for (var p = 0; p < paragraphs.Count; p++)
        {
            if (paragraphs[p] is not { } paragraph)
                continue;
            var spaced = true;
            Read(paragraph, [], p, -1, ref spaced);
            result.Add(new Atom { Key = End, Like = End, Around = [], Node = paragraph, Paragraph = p });
        }
        return result;

        void Read(XElement holder, XElement[] around, int p, int field, ref bool spaced)
        {
            foreach (var node in holder.Nodes())
            {
                if (node is XText text)
                {
                    Letters(text, around, p, field, ref spaced);
                    continue;
                }
                if (node is not XElement e)
                    continue;
                var name = e.Name.Namespace == OdfNs.Text ? e.Name.LocalName : "";
                // All of what a field shows is its text, whatever stands in it.
                if (field >= 0)
                {
                    var whole = result.Count;
                    if (name is "s" or "tab" or "line-break")
                    {
                        var sign = name == "s" ? " " : name == "tab" ? "\t" : "\n";
                        for (var i = name == "s" ? Math.Clamp(OdfUnits.Whole((string?)e.Attribute(Text("c"))) ?? 1, 0, 10000) : 1; i > 0; i--)
                            result.Add(new Atom { Key = sign, Like = sign, Around = around, Node = e, Field = field, Letter = true, Shows = true, Paragraph = p });
                    }
                    else if (e.Name.Namespace == OdfNs.Text && name != "note")
                        Read(e, around, p, field, ref spaced);
                    if (name.Length == 0 || result.Count > whole)
                        spaced = Blank(e, spaced);
                    continue;
                }
                if ((name is "span" or "a" or "meta" || OdfNs.Foreign(e.Name)) && e.Nodes().Any())
                {
                    Read(e, [.. around, e], p, -1, ref spaced);
                    continue;
                }
                if (name == "s")
                {
                    var count = Math.Clamp(OdfUnits.Whole((string?)e.Attribute(Text("c"))) ?? 1, 0, 10000);
                    for (var i = 0; i < count; i++)
                        result.Add(new Atom { Key = " ", Like = " ", Around = around, Node = e, From = i, To = i + 1, Letter = true, Shows = true, Paragraph = p });
                }
                else if (name is "tab" or "line-break")
                {
                    var sign = name == "tab" ? "\t" : "\n";
                    result.Add(new Atom { Key = sign, Like = sign, Around = around, Node = e, To = 1, Letter = true, Shows = true, Paragraph = p });
                }
                else if (name.Length > 0 && name != "drop-down" && !NoFields.Contains(name) || e.Name.Namespace == OdfNs.Presentation)
                {
                    var bare = new XElement(e.Name, e.Attributes());
                    var place = result.Count;
                    result.Add(new Atom { Key = "field:" + Canon(bare, side, master: false), Like = "field", Around = around, Node = e, Shows = true, Paragraph = p });
                    Read(e, around, p, place, ref spaced);
                }
                else
                {
                    var key = KeyOf(e, side);
                    result.Add(new Atom { Key = key, Like = key.StartsWith("x:", StringComparison.Ordinal) ? "x:" + (name == "drop-down" ? "content-control" : e.Name.LocalName) : key, Around = around, Node = e, Shows = e.Name == Text("note") || e.Name == Text("ruby") || e.Name.Namespace == OdfNs.Draw, Paragraph = p });
                }
                spaced = Blank(e, spaced);
            }
        }

        void Letters(XText text, XElement[] around, int p, int field, ref bool spaced)
        {
            var value = text.Value;
            var from = 0;
            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                var blank = c is ' ' or '\t' or '\n' or '\r';
                if (blank && spaced)
                {
                    if (from < i && result.Count > 0 && ReferenceEquals(result[^1].Node, text))
                        (result[^1].To, from) = (i + 1, i + 1);
                    else if (result.Count > 0 && ReferenceEquals(result[^1].Node, text) && result[^1].To == i)
                        (result[^1].To, from) = (i + 1, i + 1);
                    continue;
                }
                spaced = blank;
                var pair = char.IsHighSurrogate(c) && i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]);
                var sign = blank ? " " : pair ? value.Substring(i, 2) : c < 256 ? Signs[c] : c.ToString();
                if (pair)
                    i++;
                // The document has small letters where the style of the file asks for them.
                result.Add(new Atom { Key = sign, Like = c < 256 && !char.IsUpper(c) ? sign : sign.ToLowerInvariant(), Around = around, Node = text, From = from, To = i + 1, Field = field, Letter = true, Shows = true, Paragraph = p });
                from = i + 1;
            }
        }
    }

    /// <summary>What a mark, a note or a drawing among the letters is, by its number or its name in the file.</summary>
    string KeyOf(XElement e, Side side)
    {
        var numbered = e.Name == Draw("a") ? e.Elements().FirstOrDefault() ?? e : e;
        if ((string?)numbered.Attribute(OdfMarks.Number) is { } number)
            return "piece:" + number;
        var kind = e.Name.LocalName;
        switch (kind)
        {
            case "bookmark" or "bookmark-start" or "bookmark-end" or "reference-mark" or "reference-mark-start" or "reference-mark-end":
                var name = (string?)e.Attribute(Text("name")) ?? "";
                var called = side == original ? (kind.StartsWith("reference", StringComparison.Ordinal) ? "ref:" : "") + name : side.Called.GetValueOrDefault(name) ?? "\u0001" + name;
                return (kind.EndsWith("-end", StringComparison.Ordinal) ? "to:" : "from:") + called;
            case "change" or "change-start" or "change-end":
                var id = (string?)e.Attribute(Text("change-id")) ?? "";
                return kind + ":" + (side == original ? id : side.Called.GetValueOrDefault(id) ?? "\u0001" + id);
            case "annotation-end":
                return "said:" + (side.Remarks.GetValueOrDefault((string?)e.Attribute(Office("name")) ?? "") is { } remark ? (string?)remark.Attribute(OdfMarks.Number) : null) ?? "\u0001" + (string?)e.Attribute(Office("name"));
            case "soft-page-break" or "number" or "script":
                return kind;
            default:
                return "x:" + Canon(e, side, master: false);
        }
    }

    readonly Dictionary<XElement[], string> formats = new(ReferenceEqualityComparer.Instance);

    /// <summary>What the elements round a letter say of it: where it leads, and the style of letters.</summary>
    string FormatOf(XElement[] around, Side side)
    {
        if (around.Length == 0)
            return "\n";
        if (formats.TryGetValue(around, out var known))
            return known;
        var links = string.Concat(around.Where(e => e.Name == Text("a")).Select(e => "a" + Canon(new XElement(e.Name, e.Attributes()), side, master: false)));
        var spans = string.Concat(around.Where(e => e.Name == Text("span")).Select(e => "|" + LookOf(side, "text", (string?)e.Attribute(Text("style-name")), master: false)));
        return formats[around] = links + "\n" + spans;
    }

    readonly Dictionary<(XElement?, string, string), XElement[]> rewrapped = [];

    /// <summary>The elements round a letter of the file whose look was changed.</summary>
    XElement[] Rewrapped(XElement[] own, XElement[] was, XElement[] now, bool master)
    {
        var (first, second) = (FormatOf(was, before), FormatOf(now, after));
        if (first == second)
            return own;
        if (rewrapped.TryGetValue((own.LastOrDefault(), first, second), out var known))
            return known;
        var result = new List<XElement>();
        // Where it leads.
        if (first.Split('\n')[0] == second.Split('\n')[0])
            result.AddRange(own.Where(e => e.Name != Text("span")));
        else
            result.AddRange(own.Where(e => e.Name != Text("span") && e.Name != Text("a")).Concat(now.Where(e => e.Name == Text("a")).Select(e => Shell(e, master))));
        var spans = own.Where(e => e.Name == Text("span")).ToList();
        string? StyleOf(XElement[] of) => (string?)of.LastOrDefault(e => e.Name == Text("span"))?.Attribute(Text("style-name"));
        var (old, wanted) = (StyleOf(was), StyleOf(now));
        if (first.Split('\n')[1] == second.Split('\n')[1])
            result.AddRange(spans);
        else if (spans.Count <= 1)
        {
            if (Restyled("text", (string?)spans.FirstOrDefault()?.Attribute(Text("style-name")), old, wanted, master) is { } name)
            {
                var span = new XElement(Text("span"), spans.FirstOrDefault()?.Attributes());
                span.SetAttributeValue(Text("style-name"), name);
                result.Add(span);
            }
        }
        else if (wanted != null)
            result.Add(new XElement(Text("span"), new XAttribute(Text("style-name"), Named(Look, "text", wanted, master))));
        return rewrapped[(own.LastOrDefault(), first, second)] = [.. result];
    }

    /// <summary>Something to be put into a paragraph, with what is to stand round it; null where that is what stands round its neighbours.</summary>
    sealed record Put(XElement[]? Around, XObject Node, int From, int To, string? Sign);

    /// <summary>
    /// The paragraphs of the file for some that follow one another in the document as it is now, in place of others: each its own where it
    /// has one, with all of what is still in it.
    /// </summary>
    /// <param name="owns">
    /// The paragraphs of the file the former ones were made of: none for those it does not have, several where those before the last have no
    /// end anyone sees.
    /// </param>
    /// <param name="still">How many of the first are only there for what comes new beside them to look like: they stay as they are.</param>
    List<List<XElement>> Paragraphs(IReadOnlyList<XElement> was, IReadOnlyList<IReadOnlyList<XElement>> owns, IReadOnlyList<XElement> now, bool master, int still = 0)
    {
        var parts = owns.SelectMany(o => o).ToList();
        var (own, first, second) = (Atoms(parts, original), Atoms(was, before), Atoms(now, after));

        // Which letter of the file is which of the document written of it: paragraph by paragraph, for these are the same.
        var whole = new bool[was.Count];
        var firsts = new int[was.Count + 1];
        for (var p = 0; p < was.Count; p++)
            firsts[p + 1] = firsts[p] + owns[p].Count;
        var (starts, begins) = (Starts(own, parts.Count), Starts(first, was.Count));
        // The paragraphs of the file by their places among these, and which of the former ones each is of.
        var (places, of) = (new Dictionary<XElement, int>(ReferenceEqualityComparer.Instance), new int[parts.Count]);
        for (var p = 0; p < was.Count; p++)
        {
            for (var i = firsts[p]; i < firsts[p + 1]; i++)
                (places[parts[i]], of[i]) = (i, p);
        }
        for (var p = 0; p < was.Count; p++)
        {
            if (owns[p].Count == 0)
                continue;
            var (a, b) = (own.GetRange(starts[firsts[p]], starts[firsts[p + 1]] - starts[firsts[p]]), first.GetRange(begins[p], begins[p + 1] - begins[p]));
            foreach (var (x, y) in Shared([.. a.Select(l => l.Like)], [.. b.Select(l => l.Like)]))
                (a[x].Other, b[y].Other) = (begins[p] + y, starts[firsts[p]] + x);
            var (letters, lost) = (b.Count(l => l.Letter), b.Count(l => l.Letter && l.Other < 0));
            var (mine, only) = (a.Count(l => l.Letter && l.Field < 0), a.Count(l => l.Letter && l.Field < 0 && l.Other < 0));
            whole[p] = lost * 3 <= letters && only * 2 <= mine;
        }
        // Letters that look as they did are looked for first: of several that are the same these have stayed.
        var (at0, at1) = (0, 0);
        foreach (var (x, y) in Shared([.. first.Select(l => l.Letter ? l.Key + FormatOf(l.Around, before) : l.Key)], [.. second.Select(l => l.Letter ? l.Key + FormatOf(l.Around, after) : l.Key)]).Append((first.Count, second.Count)).ToList())
        {
            if (x > at0 && y > at1)
            {
                foreach (var (i, j) in Shared([.. first.GetRange(at0, x - at0).Select(l => l.Key)], [.. second.GetRange(at1, y - at1).Select(l => l.Key)]))
                    second[at1 + j].Other = at0 + i;
            }
            if (x < first.Count)
                second[y].Other = x;
            (at0, at1) = (x + 1, y + 1);
        }
        int OwnOf(Atom atom) => atom.Other >= 0 && first[atom.Other] is var there && whole[there.Paragraph] ? there.Other : -1;
        bool Known(Atom atom) => atom.Other >= 0 && whole[first[atom.Other].Paragraph];

        // What was written anew is not what stood there, for the few letters both have.
        var ends = Starts(second, now.Count);
        for (var q = 0; q < now.Count; q++)
        {
            var mine = second.GetRange(ends[q], ends[q + 1] - ends[q]);
            if (now[q].Attribute(OdfMarks.Number) == null && mine.Count(l => l.Letter && l.Other >= 0) * 2 < mine.Count(l => l.Letter))
            {
                foreach (var letter in mine.Where(l => l.Letter))
                    letter.Other = -1;
            }
        }

        // The paragraph of the file a new one is made like: that its letters come from, or one beside it that looks the same.
        int Model(int q)
        {
            for (var k = ends[q]; k < ends[q + 1] - 1; k++)
            {
                if (OwnOf(second[k]) is >= 0 and var o)
                    return own[o].Paragraph;
            }
            string Look(int n) => now[n].Name.LocalName + LookOf(after, "paragraph", (string?)now[n].Attribute(Text("style-name")), master);
            foreach (var step in new[] { -1, 1 })
            {
                for (var n = q + step; n >= 0 && n < now.Count && Look(n) == Look(q); n += step)
                {
                    foreach (var number in ((string?)now[n].Attribute(OdfMarks.Number) ?? "").Split(' '))
                    {
                        if (original.Numbered.GetValueOrDefault(number) is { } o && places.TryGetValue(o, out var at) && whole[of[at]])
                            return at;
                    }
                }
            }
            return -1;
        }

        var results = new List<List<XElement>>();
        var done = new HashSet<int>();
        // What the paragraphs of the file say of themselves before anything is changed at them: a new one is made like that.
        var heads = parts.ConvertAll(p => new XElement(p.Name, p.Attributes()));
        for (var q = 0; q < now.Count; q++)
        {
            if (q < still)
            {
                results.Add([.. owns[q]]);
                continue;
            }
            var mine = ((string?)now[q].Attribute(OdfMarks.Number) ?? "").Split(' ').Select(n => original.Numbered.GetValueOrDefault(n) is { } o && places.TryGetValue(o, out var at) && whole[of[at]] && used.Add(o) ? at : -1).Where(at => at >= 0).ToList();
            var (target, part, filled) = (mine.Count > 0 ? parts[mine[0]] : null, 0, new List<XElement>());
            var model = target == null ? Model(q) : -1;
            var paragraph = (string?)(target ?? (model >= 0 ? heads[model] : null))?.Attribute(Text("style-name"));
            var puts = new List<Put>();
            var fresh = new Dictionary<string, XElement[]>(StringComparer.Ordinal);
            if (mine.Count > 0)
                Beside(starts[mine[0]], mine[0]);
            for (var k = ends[q]; k < ends[q + 1] - 1; k++)
            {
                var atom = second[k];
                var o = OwnOf(atom);
                // Several paragraphs of the file that are one here: each gets what is its.
                while (o >= 0 && part + 1 < mine.Count && own[o].Paragraph != mine[part] && mine.IndexOf(own[o].Paragraph, part + 1) > 0)
                    Next();
                if (atom.Node is XElement field && atom.Like == "field")
                {
                    if (o < 0 && Known(atom))
                        continue;
                    var shown = field.Nodes().OfType<XText>().Aggregate("", (s, t) => s + t.Value);
                    if (o >= 0)
                    {
                        var its = (XElement)own[o].Node;
                        if (shown != ((XElement)first[atom.Other].Node).Nodes().OfType<XText>().Aggregate("", (s, t) => s + t.Value))
                        {
                            its.Nodes().OfType<XText>().Remove();
                            its.Add(shown);
                            // Every program puts there what the document says of itself, unless it is told to leave it.
                            if (SaidOf(its.Name.LocalName) is { } said && said != shown)
                                its.SetAttributeValue(Text("fixed"), "true");
                        }
                        Take(o, atom);
                        for (var c = o + 1; c < own.Count && own[c].Field == o; c++)
                            done.Add(c);
                    }
                    else
                        puts.Add(new Put(AroundNew(k), Piece(field, master), 0, 0, null));
                    var here = k;
                    while (k + 1 < ends[q + 1] - 1 && second[k + 1].Field == here)
                        k++;
                    if (o >= 0)
                        After(o);
                    continue;
                }
                if (o >= 0)
                {
                    if (own[o].Field is >= 0 and var shows && !done.Contains(shows))
                    {
                        // A field of the file that is plain text here: it stays one where all of its text is still there.
                        var length = 0;
                        while (shows + 1 + length < own.Count && own[shows + 1 + length].Field == shows)
                            length++;
                        if (o == shows + 1 && k + length <= ends[q + 1] - 1 && Enumerable.Range(0, length).All(i => OwnOf(second[k + i]) == o + i && FormatOf(second[k + i].Around, after) == FormatOf(atom.Around, after)))
                        {
                            Take(shows, atom);
                            for (var i = 0; i < length; i++)
                                done.Add(o + i);
                            k += length - 1;
                            After(o + length - 1);
                            continue;
                        }
                        done.Add(shows);
                    }
                    if (!done.Add(o))
                        continue;
                    var letter = own[o];
                    puts.Add(new Put(Rewrapped(letter.Around, first[atom.Other].Around, atom.Around, master), letter.Node, letter.From, letter.To, letter.Letter ? letter.Key : null));
                    Kept(letter.Node);
                    After(o);
                    continue;
                }
                if (Known(atom))
                    continue;
                if (atom.Letter)
                {
                    puts.Add(new Put(AroundNew(k), atom.Node, atom.From, atom.To, atom.Key) { });
                    continue;
                }
                // A mark that only stands elsewhere now is that of the file.
                if ((atom.Key.StartsWith("from:", StringComparison.Ordinal) || atom.Key.StartsWith("to:", StringComparison.Ordinal) || atom.Key.StartsWith("change", StringComparison.Ordinal)) && own.FindIndex(l => l.Like == atom.Key) is >= 0 and var same && done.Add(same))
                {
                    puts.Add(new Put(null, own[same].Node, 0, 0, null));
                    continue;
                }
                puts.Add(new Put(atom.Shows ? AroundNew(k) : null, Piece((XElement)atom.Node, master), 0, 0, null));

                XElement[] AroundNew(int place)
                {
                    var format = FormatOf(second[place].Around, after);
                    // It looks like the letter before it or behind it, or one of its script where that looks another way, or like one written newly already.
                    var (near, script) = (-1, second[place].Letter ? ScriptOf(second, place) : null);
                    foreach (var step in new[] { -1, 1 })
                    {
                        for (var n = place + step; n >= ends[q] && n < ends[q + 1] - 1; n += step)
                        {
                            if (!second[n].Shows)
                                continue;
                            if (FormatOf(second[n].Around, after) != format)
                                break;
                            if (OwnOf(second[n]) < 0)
                                continue;
                            if (script == null || ScriptOf(second, n) == script || near < 0 && Like(n) is var same && ReferenceEquals(Scripted(same), same))
                                return Like(n);
                            if (near < 0)
                                near = n;
                        }
                    }
                    XElement[] Like(int n) => Rewrapped(own[OwnOf(second[n])].Around, first[second[n].Other].Around, second[n].Around, master);
                    if (near >= 0)
                        return Scripted(Like(near));
                    if (model >= 0)
                    {
                        // Or like one of the paragraph this one is made like.
                        XElement[]? like = null;
                        for (var n = begins[of[model] + 1] - 2; n >= begins[of[model]]; n--)
                        {
                            if (!first[n].Shows || first[n].Other < 0 || FormatOf(first[n].Around, before) != format)
                                continue;
                            like ??= own[first[n].Other].Around;
                            if (script == null || ScriptOf(first, n) == script)
                            {
                                like = own[first[n].Other].Around;
                                break;
                            }
                        }
                        if (like != null)
                            return Scripted(like);
                    }
                    if (second[place].Around.Length == 0)
                        return Scripted([]);
                    if (!fresh.TryGetValue(format, out var made))
                        fresh[format] = made = [.. second[place].Around.Select(e => Shell(e, master))];
                    return Scripted(made);

                    // Letters of another script than those beside them may have a size and a font of their own there.
                    XElement[] Scripted(XElement[] around) => script == null ? around
                        : Lettered(around, target != null || model >= 0 ? paragraph : null, (string?)now[q].Attribute(Text("style-name")), second[place].Around, script, master);
                }
            }
            while (part + 1 < mine.Count)
                Next();
            // The style of a slide's paragraph says of the first of its letters what they look like: that is not to become the look of the others.
            var alike = !Paged || second.Skip(ends[q]).Take(ends[q + 1] - 1 - ends[q]).Where(l => l.Letter).Select(l => FormatOf(l.Around, after)).Distinct().Count() < 2;
            if (target == null && model >= 0)
            {
                target = new XElement(heads[model].Name, heads[model].Attributes().Where(a => a.Name != OdfMarks.Number && a.Name != OdfNs.Xml + "id" && a.Name != Text("id") && a.Name != Text("restart-numbering") && a.Name != Text("start-value")
                    && a.Name.Namespace != Docx.Wml.W));
                Reform(target, was[of[model]], now[q], master, letters: alike);
                Plain(target, now[q], master);
            }
            else if (target == null)
                Plain(target = Shell(now[q], master), now[q], master);
            else
                Reform(target, was[of[mine[^1]]], now[q], master, letters: alike);
            Fill(target, puts);
            filled.Add(target);
            if (target.Parent != null ? Inward(target, original, master) : Inward(now[q], after, master))
                filled.ForEach(OdfTextWriter.Inward);
            results.Add(filled);

            // Goes on with the next of the paragraphs that are one here.
            void Next()
            {
                Fill(target!, puts);
                filled.Add(target!);
                puts = [];
                target = parts[mine[++part]];
                paragraph = (string?)target.Attribute(Text("style-name"));
                Beside(starts[mine[part]], mine[part]);
            }

            // What only the file has stands by what stood before it, or by what stood behind it.
            void After(int place)
            {
                for (var n = place + 1; n < own.Count && own[n].Other < 0 && own[n].Paragraph == own[place].Paragraph && !own[n].Ends; n++)
                    Only(n);
            }

            void Beside(int place, int paragraph)
            {
                for (var n = place; n < own.Count && own[n].Paragraph == paragraph && own[n].Other < 0 && !own[n].Ends; n++)
                    Only(n);
            }

            void Only(int n)
            {
                if (own[n].Field >= 0)
                    return;
                // A field that is plain text in the document comes with that.
                for (var c = n + 1; c < own.Count && own[c].Field == n; c++)
                {
                    if (own[c].Other >= 0)
                        return;
                }
                if (!done.Add(n))
                    return;
                puts.Add(new Put(own[n].Around, own[n].Node, own[n].From, own[n].To, own[n].Letter ? own[n].Key : null));
                Kept(own[n].Node);
            }

            void Take(int place, Atom atom)
            {
                done.Add(place);
                puts.Add(new Put(atom.Other >= 0 ? Rewrapped(own[place].Around, first[atom.Other].Around, atom.Around, master) : own[place].Around, own[place].Node, 0, 0, null));
            }

            void Kept(XObject node)
            {
                if (node is XElement e && (string?)(e.Name == Draw("a") ? e.Elements().FirstOrDefault() ?? e : e).Attribute(OdfMarks.Number) is { } piece && original.Numbered.TryGetValue(piece, out var known))
                    used.Add(known);
            }
        }
        return results;

        static int[] Starts(List<Atom> atoms, int count)
        {
            var result = new int[count + 1];
            var (at, p) = (0, 0);
            for (; p < count; p++)
            {
                result[p] = at;
                while (at < atoms.Count && atoms[at].Paragraph == p)
                    at++;
            }
            result[count] = at;
            return result;
        }
    }

    /// <summary>Takes off a new paragraph what its style says in the file alone: what a page begins with, and large first letters, which stand by themselves in the document.</summary>
    void Plain(XElement own, XElement now, bool master)
    {
        if (OwnStyle("paragraph", (string?)own.Attribute(Text("style-name")), master) is not { } style)
            return;
        var wanted = after.Looks.Find("paragraph", (string?)now.Attribute(Text("style-name")), master);
        XElement? made = null;
        XElement Made() => made ??= style.Automatic ? new XElement(style.Element)
            : new XElement(Style("style"), new XAttribute(Style("name"), ""), new XAttribute(Style("family"), "paragraph"), new XAttribute(Style("parent-style-name"), style.Name));
        static bool Drops(OdfStyle? style, Func<string, OdfStyle?> find)
        {
            for (var i = 0; style != null && i < 50; i++)
            {
                if (style.Element.Element(Style("paragraph-properties"))?.Element(Style("drop-cap")) is { } drop)
                    return OdfUnits.Whole((string?)drop.Attribute(Style("lines"))) > 1;
                style = style.Parent is { } parent ? find(parent) : null;
            }
            return false;
        }
        if (style.Automatic && Begins(style) && !Begins(wanted))
        {
            Made().SetAttributeValue(Style("master-page-name"), null);
            foreach (var name in new[] { Fo("break-before"), Style("page-number") })
                Made().Element(Style("paragraph-properties"))?.SetAttributeValue(name, null);
        }
        if (Drops(style, name => OwnStyle("paragraph", name, master)) && !Drops(wanted, name => after.Looks.Find("paragraph", name, master)))
        {
            if (Made().Element(Style("paragraph-properties")) is not { } lines)
                Join(Made(), lines = new XElement(Style("paragraph-properties")));
            lines.Element(Style("drop-cap"))?.Remove();
            lines.Add(new XElement(Style("drop-cap")));
        }
        if (made != null)
            own.SetAttributeValue(Text("style-name"), Automatic(made, master));
    }

    /// <summary>What a field shows that says what the document as it is now says of itself; null for any other.</summary>
    string? SaidOf(string field)
    {
        XName? name = field switch
        {
            "title" => OdfNs.Dc + "title", "subject" => OdfNs.Dc + "subject", "description" => OdfNs.Dc + "description", "keywords" => OdfNs.Meta + "keyword", "initial-creator" => OdfNs.Meta + "initial-creator",
            "creator" => OdfNs.Dc + "creator", _ => null,
        };
        return name == null ? null : string.Join(", ", after.Meta?.Descendants(name).Select(e => e.Value) ?? []);
    }

    /// <summary>The script of a letter of a paragraph; blanks and signs that all scripts have go with the letter before them, or else with that behind them.</summary>
    static string? ScriptOf(List<Atom> atoms, int place)
    {
        foreach (var step in new[] { -1, 1 })
        {
            for (var n = step < 0 ? place : place + 1; n >= 0 && n < atoms.Count && atoms[n].Paragraph == atoms[place].Paragraph; n += step)
            {
                if (atoms[n].Letter && Rune.TryGetRuneAt(atoms[n].Key, 0, out var rune) && OdfText.Script(rune) is { } script)
                    return script;
            }
        }
        return null;
    }

    readonly Dictionary<(XElement?, string?, string?, string, string), XElement[]> lettered = [];

    /// <summary>What is to stand round a letter so that it looks in the file as it does in the document as it is now, in its script.</summary>
    /// <param name="own">The style of the paragraph of the file; null for one that looks like that of the document.</param>
    XElement[] Lettered(XElement[] around, string? own, string? now, XElement[] wanted, string script, bool master)
    {
        var key = (around.LastOrDefault(), own, now, FormatOf(wanted, after), script);
        if (lettered.TryGetValue(key, out var known))
            return known;
        var (there, here) = (LettersIn(original, own, around, master, own == null ? now : null), LettersIn(after, now, wanted, master));
        var differs = new List<XAttribute>();
        foreach (var name in new[] { "font-size", "font-weight", "font-style" })
        {
            var property = script.Length == 0 ? Fo(name) : Style(name + script);
            var (a, b) = (there[property] ?? (name == "font-size" ? "12pt" : "normal"), here[property]);
            if (b != null && a != b && !(OdfUnits.Points(a) is { } x && OdfUnits.Points(b) is { } y && Math.Abs(x - y) < 0.06))
                differs.Add(new XAttribute(property, b));
        }
        if (here[Style("font-name" + script)] is { } font && original.Looks.Family(there, script) is { } family && family != after.Looks.Family(here, script))
        {
            Declare(font);
            differs.Add(new XAttribute(Style("font-name" + script), font));
        }
        if (differs.Count == 0)
            return lettered[key] = around;
        var last = Array.FindLast(around, e => e.Name == Text("span"));
        var made = OwnStyle("text", (string?)last?.Attribute(Text("style-name")), master) is var style && style is { Automatic: true } ? new XElement(style.Element)
            : new XElement(Style("style"), new XAttribute(Style("name"), ""), new XAttribute(Style("family"), "text"), style != null ? new XAttribute(Style("parent-style-name"), style.Name) : null);
        var letters = made.Element(Style("text-properties"));
        if (letters == null)
            Join(made, letters = new XElement(Style("text-properties")));
        foreach (var property in differs)
            Say(letters, property.Name, null, property.Value);
        var span = new XElement(Text("span"), last?.Attributes());
        span.SetAttributeValue(Text("style-name"), Automatic(made, master));
        return lettered[key] = last != null ? [.. around.Select(e => e == last ? span : e)] : [.. around, span];
    }

    /// <summary>What letters look like in a paragraph of a style and within the elements round them.</summary>
    /// <param name="other">The style of a paragraph of the document as it is now, for one of the file that is made like it.</param>
    OdfLook LettersIn(Side side, string? paragraph, XElement[] around, bool master, string? other = null)
    {
        if (other != null)
            return LettersIn(side, Tried("paragraph", other, master), around, master);
        var look = side.Looks.DefaultLook("paragraph", "text");
        void Lay(string family, string? name)
        {
            var chain = new List<OdfStyle>();
            OdfStyle? Find(string? name) => side == original ? OwnStyle(family, name, master) : side.Looks.Find(family, name, master);
            for (var style = Find(name); style != null && chain.Count < 50; style = Find(style.Parent))
                chain.Add(style);
            for (var i = chain.Count - 1; i >= 0; i--)
                look = side.Looks.Over(look, chain[i], "text");
        }
        Lay("paragraph", paragraph);
        foreach (var span in around.Where(e => e.Name == Text("span")))
            Lay("text", (string?)span.Attribute(Text("style-name")));
        return look;
    }

    /// <summary>Whether the links of a paragraph stand within its spans (<see cref="OdfTextWriter.Inward"/>): everywhere but in a text itself, in its frames and in shapes whose words are one.</summary>
    static bool Inward(XElement paragraph, Side side, bool master)
    {
        if (side.Body.Name != Office("text"))
            return true;
        var around = paragraph.Ancestors().FirstOrDefault(e => e.Name == Office("annotation") || e.Name == Text("note") || e.Name == Draw("frame") || e.Name != Draw("text-box") && IsShape(e));
        if (around == null || around.Name == Text("note"))
            return false;
        var below = (string?)side.Looks.Find("graphic", (string?)around.Attribute(Draw("style-name")), master)?.Element.Attribute(Style("parent-style-name"));
        return around.Name == Draw("frame") ? around.Parent?.Name == Draw("g") || below == null : around.Name != Draw("custom-shape") || below != "Frame";
    }

    /// <summary>Puts letters and what stands among them into a paragraph, each within what is to stand round it.</summary>
    static void Fill(XElement paragraph, List<Put> puts)
    {
        paragraph.RemoveNodes();
        // What only marks a place stands within what is round both of its neighbours.
        for (var i = 0; i < puts.Count; i++)
        {
            if (puts[i].Around != null)
                continue;
            var (left, right) = (i > 0 ? puts[i - 1].Around : null, puts.Skip(i + 1).FirstOrDefault(p => p.Around != null)?.Around);
            puts[i] = puts[i] with { Around = left != null && right != null ? [.. left.TakeWhile((e, n) => n < right.Length && ReferenceEquals(e, right[n]))] : [] };
        }
        var open = new List<(XElement Of, XElement Made)>();
        var plain = new StringBuilder();
        XElement? blanks = null;
        var (count, spaced) = (0, true);
        Put? last = null;
        XElement Holder() => open.Count > 0 ? open[^1].Made : paragraph;
        void Flush()
        {
            if (plain.Length > 0)
                Holder().Add(new XText(plain.ToString()));
            plain.Clear();
            if (count > 0)
                Holder().Add(new XElement(Text("s"), count > 1 ? new XAttribute(Text("c"), count.ToString(CultureInfo.InvariantCulture)) : null));
            (count, blanks) = (0, null);
        }
        foreach (var put in puts)
        {
            var around = put.Around!;
            var shared = 0;
            while (shared < open.Count && shared < around.Length && ReferenceEquals(open[shared].Of, around[shared]))
                shared++;
            if (shared < open.Count || shared < around.Length)
            {
                Flush();
                open.RemoveRange(shared, open.Count - shared);
                foreach (var wrapper in around.Skip(shared))
                {
                    var made = new XElement(wrapper.Name, wrapper.Attributes());
                    Holder().Add(made);
                    open.Add((wrapper, made));
                }
            }
            if (put.Node is XText text)
            {
                // Letters that stood beside each other stay as they are written, with their blanks.
                var follows = last?.Node is XText before && ReferenceEquals(before, text) && last.To == put.From;
                if (put.Sign == " " && spaced && !follows)
                {
                    if (plain.Length > 0)
                        Flush();
                    count++;
                }
                else
                {
                    if (count > 0)
                        Flush();
                    plain.Append(follows ? text.Value[put.From..put.To] : put.Sign);
                    spaced = put.Sign == " ";
                }
            }
            else if (put.Node is XElement { Name.LocalName: "s" } blank && blank.Name.Namespace == OdfNs.Text)
            {
                if (plain.Length > 0)
                    Flush();
                count++;
            }
            else if (put.Node is XElement e)
            {
                Flush();
                if (put.Sign != null)
                    Holder().Add(new XElement(e.Name, e.Attributes()));
                else
                {
                    if (e.Parent != null)
                        e.Remove();
                    Holder().Add(e);
                }
                spaced = Blank(e, spaced);
            }
            last = put;
        }
        Flush();
    }

    /// <summary>
    /// The places two sequences have in common, in their order and as many as there are (E. W. Myers, An O(ND) difference algorithm, 1986);
    /// only those at both ends where the two differ in more than a sequence can be told apart in.
    /// </summary>
    static List<(int First, int Second)> Shared(IReadOnlyList<string> first, IReadOnlyList<string> second)
    {
        const int Most = 2500;
        var result = new List<(int, int)>();
        var start = 0;
        while (start < first.Count && start < second.Count && first[start] == second[start])
        {
            result.Add((start, start));
            start++;
        }
        var (endA, endB) = (first.Count, second.Count);
        while (endA > start && endB > start && first[endA - 1] == second[endB - 1])
            (endA, endB) = (endA - 1, endB - 1);
        var (n, m) = (endA - start, endB - start);
        if (n > 0 && m > 0)
        {
            var most = Math.Min(n + m, Most);
            var furthest = new int[2 * most + 3];
            var trace = new List<int[]>();
            var (found, steps) = (false, 0);
            for (var d = 0; d <= most && !found; d++)
            {
                trace.Add(furthest[(most + 1 - d)..(most + 2 + d)]);
                for (var k = -d; k <= d; k += 2)
                {
                    var x = k == -d || k != d && furthest[most + 1 + k - 1] < furthest[most + 1 + k + 1] ? furthest[most + 1 + k + 1] : furthest[most + 1 + k - 1] + 1;
                    var y = x - k;
                    while (x < n && y < m && first[start + x] == second[start + y])
                        (x, y) = (x + 1, y + 1);
                    furthest[most + 1 + k] = x;
                    if (x >= n && y >= m)
                    {
                        (found, steps) = (true, d);
                        break;
                    }
                }
            }
            if (found)
            {
                var middle = new List<(int, int)>();
                var (x, y) = (n, m);
                for (var d = steps; d > 0; d--)
                {
                    // The furthest places before this step, from the diagonal -d on.
                    var had = trace[d];
                    int At(int k) => had[k + d];
                    var k = x - y;
                    var from = k == -d || k != d && At(k - 1) < At(k + 1) ? k + 1 : k - 1;
                    var (px, py) = (At(from), At(from) - from);
                    while (x > px && y > py)
                        middle.Add((start + --x, start + --y));
                    (x, y) = (px, py);
                }
                while (x > 0 && y > 0)
                    middle.Add((start + --x, start + --y));
                middle.Reverse();
                result.AddRange(middle);
            }
        }
        for (var i = 0; endA + i < first.Count; i++)
            result.Add((endA + i, endB + i));
        return result;
    }
}
