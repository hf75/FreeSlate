using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Rendering;
using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate.Pdf;

/// <summary>Some of what a page draws, in the order in which it draws it. All of it belongs to the same element. The programs of the
/// page can have it in several places.</summary>
sealed class DrawnPart(FlowSheet? sheet)
{
    internal readonly FlowSheet? Sheet = sheet;
    /// <summary>The element that it belongs to.</summary>
    internal TagNode? Node;
    /// <summary>Where the programs have it: the numbers of marked content, and when each of them is drawn.</summary>
    internal readonly List<(TaggedProgram Program,int Number,int Order)> Contents = [];
    /// <summary>14.8.2.2. What belongs to no element: lines and colors, and what stands on each page again.</summary>
    internal static readonly DrawnPart Ornament = new((FlowSheet?)null), Pagination = new((FlowSheet?)null);
    internal bool Decorates => Sheet == null;
    /// <summary>Whether some of it is marked within a text object.</summary>
    internal bool Within;
}

/// <summary>A program with marked content: that of a page, or of a form that it draws.</summary>
sealed class TaggedProgram(int page)
{
    internal readonly int Page = page;
    /// <summary>The page or the form.</summary>
    internal Reference Owner;
    internal bool Form;
    /// <summary>What the content with each number is.</summary>
    internal readonly List<DrawnPart> Parts = [];
}

/// <summary>An annotation among the kids of an element.</summary>
/// <param name="Index">Its place among those of its page.</param>
sealed record TaggedAnnotation(int Page,int Index);

/// <summary>14.7. The elements of a document that has none, as its pages tell them, and what belongs to each of them.</summary>
sealed class FlowTags
{
    internal readonly TagNode Document = new("Document");
    /// <summary>What each letter of a string belongs to, and every other mark.</summary>
    internal readonly Dictionary<ContentTrace.TextMark,DrawnPart?[]> Letters = new(ReferenceEqualityComparer.Instance);
    internal readonly Dictionary<ContentTrace.Mark,DrawnPart> Marks = new(ReferenceEqualityComparer.Instance);
    /// <summary>The annotations that belong to an element, by their pages and their places there.</summary>
    internal readonly Dictionary<(int Page,int Index),TagNode> Notes = [];
    /// <summary>The words over which a link lies.</summary>
    internal readonly Dictionary<(int Page,int Index),StringBuilder> Leads = [];
    /// <summary>Whether what the programs call an ornament is most of the text, and so none.</summary>
    internal bool Doubted;
    /// <summary>Where something can follow that stands beside a text: behind an element, or at the end of one.</summary>
    internal readonly List<(FlowSheet Sheet,(double X,double Y,double R,double T) Box,List<object> Into,TagNode? Behind)> Places = [];
    internal readonly List<(FlowSheet Sheet,FlowRoom Room,TagNode Node)> Cells = [];
    /// <summary>The pictures and drawings, each with its element.</summary>
    internal readonly List<(FlowFigure Figure,TagNode Node)> Figures = [];

    internal void Own(ContentTrace.TextMark mark,int index,DrawnPart part)
    {
        if (!Letters.TryGetValue(mark,out var parts)) Letters[mark] = parts = new DrawnPart?[mark.Letters.Count];
        if (index < parts.Length) parts[index] ??= part;
    }

    internal DrawnPart? Of(ContentTrace.TextMark mark,int index) => Letters.TryGetValue(mark,out var parts) && index < parts.Length ? parts[index] : null;

    internal DrawnPart? Of(ContentTrace.Mark mark) => Marks.GetValueOrDefault(mark);
}

sealed partial class FlowDocument
{
    /// <summary>The elements of the document.</summary>
    /// <param name="links">The links of a page.</param>
    /// <param name="fields">The places of its fields, by their numbers among its annotations.</param>
    internal FlowTags FindTags(Func<int,IReadOnlyList<PdfLink>> links,Func<int,IReadOnlyList<(int Index,PdfViewBox Box)>> fields) => new Tagging(this,links,fields).Tags;

    sealed partial class Tagging
    {
        // Tables can stand in the cells of others, and boxes in boxes.
        const int MostDepth = 60;

        readonly FlowDocument flow;
        internal readonly FlowTags Tags = new();
        readonly Func<int,IReadOnlyList<PdfLink>> links;
        readonly Dictionary<FlowSheet,(int Index,(double X,double Y,double R,double T) Box)[]> areas = [];
        readonly Dictionary<FlowPassage,FlowContents> entries = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<FlowSheet,HashSet<FlowMark>> plain = [];
        readonly HashSet<FlowText> said = [];
        readonly HashSet<FlowNote> noted = [];
        // What is drawn again and again as small as a letter is a bullet.
        readonly Dictionary<string,int> small = [];
        readonly List<int> levels = [];
        int nested;

        internal Tagging(FlowDocument flow,Func<int,IReadOnlyList<PdfLink>> links,Func<int,IReadOnlyList<(int Index,PdfViewBox Box)>> fields)
        {
            (this.flow,this.links) = (flow,links);
            Ornaments();
            foreach (var contents in flow.Contents)
                foreach (var entry in contents.Entries.Keys) entries[entry] = contents;
            foreach (var sheet in flow.Sheets)
                foreach (var mark in sheet.Pictures.Concat(sheet.Shapes))
                    if (Little(mark.Box)) small[Motif(mark)] = small.GetValueOrDefault(Motif(mark))+1;
            // 14.8.2.2.2. Headers and footers. Some say nothing else than what stands there, and some words at the edges of the pages belong to a drawing.
            bool alone = 2*flow.margins.Values.SelectMany(m => m.Above.Items.Concat(m.Below.Items)).SelectMany(Texts).Sum(Length) > flow.Sheets.SelectMany(s => s.Texts).Sum(Length);
            foreach (var (sheet,margin) in flow.margins)
                foreach (var (part,home) in new[] { (margin.Above,above),(margin.Below,below) })
                    foreach (var item in part.Items)
                        if (alone && Texts(item).Any() || sheet == flow.Sheets[0] && Raised(item) || Texts(item).Any(t => Labels(sheet,t)))
                        {
                            if (!home.TryGetValue(sheet,out var own)) home[sheet] = own = [];
                            own.Add(item);
                        }
                        else foreach (var text in Texts(item)) Again(text);
            foreach (var again in flow.Sections.SelectMany(s => Tables(s.Items)).SelectMany(t => t.Again))
                foreach (var text in Texts(again)) Again(text);
            var into = Tags.Document.Kids;
            var whole = new TagFlow(into);
            Put(Items(),whole,into,0);
            foreach (var note in flow.Notes) if (Note(note,0) is { } own) whole.Add(own);
            Rest();
            Leads();
            foreach (var sheet in flow.Sheets) Fields(sheet,fields(sheet.Number));
            Settle(Tags.Document,0);
            // Nothing that the pages say may be missing in the document.
            foreach (var part in Tags.Letters.Values.SelectMany(p => p).Concat(Tags.Marks.Values).OfType<DrawnPart>().Distinct())
                if (part is { Decorates:false, Node:null }) Tags.Document.Kids.Add(part.Node = new TagNode("P").With(part));
        }

        // 14.8.2.2.1. What a program calls an ornament is one, unless that is most of what the document says.
        void Ornaments()
        {
            static bool Called(ContentTrace.Mark mark)
            {
                for (var part = mark.Within; part != null; part = part.Outer)
                    if (part.Tag == "Artifact") return true;
                return false;
            }

            var apart = new List<Letter>();
            int all = 0, own = 0;
            foreach (var letter in flow.Sheets.SelectMany(s => s.Reading.Letters))
            {
                if (!letter.Blank) all++;
                if (!Called(letter.Mark)) continue;
                apart.Add(letter);
                if (!letter.Blank) own++;
            }
            if (Tags.Doubted = 2*own > all) return;
            foreach (var letter in apart) Own(letter,DrawnPart.Ornament);
            foreach (var mark in flow.Sheets.SelectMany(s => s.Trace.Runs).SelectMany(r => r.Marks))
                if (mark is not ContentTrace.TextMark && Called(mark)) Tags.Marks.TryAdd(mark,DrawnPart.Ornament);
        }

        // What stands at the edges of the pages and belongs to the text.
        readonly Dictionary<FlowSheet,List<FlowItem>> above = [], below = [];

        static int Length(FlowText text) => text.Text.Length;

        // Whether a text stands directly at something drawn that other pages do not have, for example at the axis of a chart.
        bool Labels(FlowSheet sheet,FlowText text)
        {
            const double near = 8;
            var (x,y,r,t) = text.Box;
            return sheet.Shapes.Concat(sheet.Rules.Where(l => !l.Used).Select(l => l.Mark)).Concat(sheet.Surfaces.SelectMany(s => s.Marks)).Any(m => m.Box is var (left,top,right,bottom) && Math.Max(right-left,bottom-top) > 40 &&
                left < r+near && right > x-near && top < t+near && bottom > y-near && (right-left)*(bottom-top) < .5*sheet.Width*sheet.Height && !flow.repeated.ContainsKey(m));
        }

        // Everything in its order. Only an ornament stands between the parts of some tables and paragraphs on two pages.
        List<FlowItem> Items()
        {
            var items = flow.Sections.SelectMany(s => s.Items.Select(i => (Item:i,Section:s))).Where(i => !Adorns(i.Item)).ToList();
            foreach (var (sheet,own) in above) items.InsertRange(items.FindIndex(i => i.Item.LastSheet.Number >= sheet.Number) is >= 0 and var at ? at : items.Count,own.Select(i => (i,Of(sheet))));
            foreach (var (sheet,own) in below) items.InsertRange(items.FindIndex(i => i.Item.Sheet.Number > sheet.Number) is >= 0 and var at ? at : items.Count,own.Select(i => (i,Of(sheet))));
            FlowSection Of(FlowSheet sheet) => flow.Sections.Find(s => s.Sheets.Contains(sheet)) ?? flow.Sections[^1];
            for (int i = 0; i+1 < items.Count; i++)
            {
                var ((above,section),(below,_)) = (items[i],items[i+1]);
                if (above.LastSheet == below.Sheet) continue;
                if (above is FlowPassage passage && below is FlowPassage next && FlowDocument.Continues(passage,next,section.Columns[Math.Min(passage.LastColumn,section.Columns.Count-1)])) passage.Continue(next);
                else if (!(above is FlowTable table && below is FlowTable other && flow.Continue(table,other,0))) continue;
                items.RemoveAt(i--+1);
            }
            return items.ConvertAll(i => i.Item);

            bool Adorns(FlowItem item) => item is FlowPassage { Figures.Count:0 } passage && passage.Pieces.SelectMany(p => p.Text.Source.Lines).SelectMany(l => l.Letters).Where(l => !l.Blank).ToArray() is { Length:>0 } letters &&
                Array.TrueForAll(letters,l => Tags.Of(l.Mark,l.Index) is { Decorates:true });
        }

        static bool Little((double X,double Y,double R,double T) box) => box.R-box.X < 14 && box.T-box.Y < 14;

        bool Raised(FlowItem item) => Texts(item).Any(t => !t.Known.Running) || item is FlowFigure { Marks.Count:>0 } figure && figure.Marks.Exists(m => !flow.repeated.ContainsKey(m));

        // All texts in something.
        static IEnumerable<FlowText> Texts(FlowItem item)
        {
            if (item is FlowPassage passage)
                foreach (var piece in passage.Pieces)
                {
                    if (piece.Text.Cap is { } cap) yield return cap;
                    yield return piece.Text;
                }
            if (item is FlowFigure own)
                foreach (var text in own.Texts) yield return text;
            foreach (var table in new[] { item as FlowTable,(item as FlowFigure)?.Body })
                if (table != null)
                    foreach (var inner in table.Cells.SelectMany(c => c.Items).Concat(table.Again))
                        foreach (var text in Texts(inner)) yield return text;
            foreach (var figure in item.Figures)
                foreach (var text in Texts(figure)) yield return text;
        }

        static IEnumerable<FlowTable> Tables(IEnumerable<FlowItem> items)
        {
            foreach (var item in items)
            {
                foreach (var table in item.Figures.Select(f => f.Body).Append((item as FlowFigure)?.Body).Prepend(item as FlowTable))
                    if (table != null)
                    {
                        yield return table;
                        foreach (var inner in Tables(table.Cells.SelectMany(c => c.Items))) yield return inner;
                    }
            }
        }

        void Again(FlowText text)
        {
            if (!said.Add(text)) return;
            foreach (var letter in text.Source.Lines.SelectMany(l => l.Letters)) Own(letter,DrawnPart.Pagination);
        }

        void Own(Letter letter,DrawnPart part)
        {
            Tags.Own(letter.Mark,letter.Index,part);
            // A shadow, or what makes letters bold, says nothing.
            foreach (var (text,index) in letter.Twins ?? []) Tags.Own(text,index,part.Decorates ? part : DrawnPart.Ornament);
            foreach (var inner in letter.Inset?.Letters ?? []) Own(inner,part);
            foreach (var mark in letter.Inset?.Marks ?? []) Tags.Marks.TryAdd(mark,part);
        }

        void Put(IEnumerable<FlowItem> items,TagFlow into,List<object> list,int depth)
        {
            TagNode? contents = null;
            FlowContents? open = null;
            FlowItem? before = null;
            var all = items.ToList();
            // A figure is read behind the last thing in its column that begins above its middle.
            var homes = new Dictionary<FlowFigure,(int At,bool Before)>(ReferenceEqualityComparer.Instance);
            for (int i = 0; i < all.Count; i++)
                foreach (var figure in all[i].Figures)
                {
                    double middle = (figure.Box.Y+figure.Box.T)/2;
                    int at = i;
                    while (at+1 < all.Count && all[at+1] is var next && next.Sheet == figure.Sheet && all[at].LastSheet == figure.Sheet && next.Box.Y >= all[at].Box.Y-1 && next.Box.Y < middle) at++;
                    homes[figure] = (at,at == i && all[i].Sheet == figure.Sheet && middle < all[i].Box.Y);
                }
            var placed = homes.ToLookup(h => h.Value,h => h.Key);
            for (int i = 0; i < all.Count; i++)
            {
                var item = all[i];
                flow.token.ThrowIfCancellationRequested();
                foreach (var figure in placed[(i,true)].OrderBy(f => f.Box.Y).ThenBy(f => f.Box.X)) Draw(figure,into.Beside,depth);
                switch (item)
                {
                    case FlowPassage passage when entries.TryGetValue(passage,out var own):
                        var (sign,entry) = Words(passage,depth);
                        if (sign.Count+entry.Count == 0) break;
                        if (contents == null || open != own) into.Add(contents = new("TOC"));
                        open = own;
                        contents.Kids.Add(new TagNode("TOCI").With(new TagNode("Reference").With(sign,entry)));
                        break;
                    case FlowPassage passage:
                        Paragraph(passage,before,into,list,depth);
                        contents = null;
                        break;
                    case FlowTable { Cells: [var only] }:
                        if (++nested < MostDepth) Put(only.Items,into,list,depth);
                        nested--;
                        contents = null;
                        break;
                    // Words that stand beside each other only once.
                    case FlowTable { Heights.Count:1, Ruled:false } row:
                        if (++nested < MostDepth) Put(row.Cells.OrderBy(c => c.Column).SelectMany(c => c.Items),into,list,depth);
                        nested--;
                        contents = null;
                        break;
                    case FlowTable table:
                        if (Table(table,depth) is not { } made) break;
                        into.Add(made);
                        Tags.Places.Add((table.Sheet,table.Box,list,made));
                        contents = null;
                        break;
                    case FlowFigure figure:
                        Draw(figure,into.Add,depth);
                        contents = null;
                        break;
                }
                foreach (var figure in placed[(i,false)].OrderBy(f => f.Box.Y).ThenBy(f => f.Box.X)) Draw(figure,into.Beside,depth);
                before = item;
            }
        }

        void Paragraph(FlowPassage passage,FlowItem? before,TagFlow into,List<object> list,int depth)
        {
            var (label,words) = Words(passage,depth);
            if (label.Count+words.Count == 0) return;
            // What stands at the edge of a page has no style.
            if (depth == 0 && passage.Style is { } style && (style.Level != null || style.Id == "Title"))
            {
                // No level is left out on the way down.
                int level = style.Level ?? 0;
                while (levels.Count != 0 && levels[^1] >= level) levels.RemoveAt(levels.Count-1);
                levels.Add(level);
                Add("H"+Math.Min(6,levels.Count).ToString(CultureInfo.InvariantCulture));
            }
            else if (passage.Entry is var (entries,at) && at < entries.Levels.Count)
            {
                var body = into.Item(at,entries,Numbering(entries.Levels[at],passage),label,words);
                foreach (var (sheet,box) in Boxes(passage)) Tags.Places.Add((sheet,box,body.Kids,null));
            }
            else Add(before is FlowTable or FlowFigure { Marks.Count:>0 } && passage.Main.Rows < 4 && Caption().IsMatch(passage.Text) ? "Caption" : "P");

            void Add(string role)
            {
                var node = new TagNode(role == "Caption" ? "P" : role).With(label,words);
                // 14.8.4.2. A caption holds elements.
                if (role == "Caption") node = new TagNode(role).With(node);
                into.Add(node);
                foreach (var (sheet,box) in Boxes(passage)) Tags.Places.Add((sheet,box,list,node));
            }
        }

        static IEnumerable<(FlowSheet,(double X,double Y,double R,double T))> Boxes(FlowPassage passage) =>
            passage.Pieces.GroupBy(p => p.Text.Sheet).Select(g => (g.Key,g.Select(p => p.Text.Box).Aggregate(ContentTrace.Union)));

        [GeneratedRegex(@"^(Abb(ildung|\.)|Bild|Diagramm|Grafik|Tab(elle|leau|ell?a|la|le|\.)|Fig(ure|ura|uur|\.)|Chart|Exhibit|Plate) ?\d",RegexOptions.CultureInvariant)]
        private static partial Regex Caption();

        // Table 347. The names of what stands before the entries of a list.
        static string Numbering(FlowLevel level,FlowPassage passage) => level.Kind switch
        {
            FlowCounting.Decimal => "Decimal", FlowCounting.LowerLetter => "LowerAlpha", FlowCounting.UpperLetter => "UpperAlpha", FlowCounting.LowerRoman => "LowerRoman",
            FlowCounting.UpperRoman => "UpperRoman",
            _ => passage.Label?.Text switch { "o" or "\u25cb" or "\u25e6" => "Circle", "\u25aa" or "\u25a0" or "\u25a1" or "\uf0a7" or "\uf06e" => "Square", _ => "Disc" }
        };

        // The kids of an element as they are read. What belongs together there and is drawn in this order is one part of its page.
        sealed class Reading(Tagging owner)
        {
            readonly List<object> kids = [];
            DrawnPart? part;
            (int Order,int Index) last;
            object? wrapped;
            TagNode? wrapper;
            Letter? before;

            internal List<object> Kids => kids;

            /// <param name="key">What the letter belongs to within the text: a link, a sign that leads to a note.</param>
            /// <param name="wrap">Makes the element for that, and the one in it that has the letters.</param>
            internal void Add(FlowSheet sheet,Letter letter,object? key,Func<(TagNode Outer,TagNode Inner)?>? wrap)
            {
                if (!Equals(key,wrapped))
                {
                    (wrapped,part) = (key,null);
                    var made = wrap?.Invoke();
                    wrapper = made?.Inner;
                    if (made != null) kids.Add(made.Value.Outer);
                }
                var place = (letter.Mark.Look?.Order ?? 0,letter.Index);
                // 14.8.2.3.3. Programs draw text that is read from the right to the left in the order in which it stands on the page.
                bool turned = letter.Line == before?.Line && (letter.Line.Backwards || letter.Line.Logical != null);
                if (part == null || part.Sheet != sheet || place.CompareTo(last) <= 0 && !turned) (wrapper?.Kids ?? kids).Add(part = new(sheet));
                owner.Own(letter,part);
                (last,before) = (turned && place.CompareTo(last) < 0 ? last : place,letter);
            }

            internal void Insert(TagNode node)
            {
                kids.Add(node);
                (wrapped,wrapper,part) = (null,null,null);
            }
        }

        // What a paragraph says, with the notes behind the signs that lead to them.
        (List<object> Label,List<object> Said) Words(FlowPassage passage,int depth)
        {
            var (label,words) = (new Reading(this),new Reading(this));
            bool apart = passage.Pieces.Count > 1 && passage.Pieces[1].Tab && passage.First.Label == null;
            for (int i = 0; i < passage.Pieces.Count; i++)
            {
                var text = passage.Pieces[i].Text;
                if (!said.Add(text)) continue;
                if (text.Cap is { } cap && said.Add(cap)) Say(cap,null,words,words,depth);
                int? body = i != 0 || passage.Entry == null ? null : text.Label != null ? text.Sheet.Reading.Label(text.Source.Lines[0]) : apart ? int.MaxValue : null;
                Say(text,body,label,words,depth);
            }
            return (label.Kids,words.Kids);
        }

        void Say(FlowText text,int? body,Reading label,Reading words,int depth)
        {
            var sheet = text.Sheet;
            var starts = new Dictionary<Letter,int>(ReferenceEqualityComparer.Instance);
            foreach (var (letter,start,_) in text.Places) starts.TryAdd(letter,start);
            var notes = text.Notes.OrderBy(n => n.Start).ToArray();
            var signs = body is int from ? text.Source.Lines[0].Letters.Take(from).ToHashSet() : [];
            // 14.8.4.4.1. A letter can belong to a sign that leads to a note, to a formula or to a link.
            var letters = new List<(Letter Letter,int At,object? Key)>();
            int at = 0;
            Letter? done = null;
            foreach (var piece in sheet.Reading.Say(text.Source).Pieces)
            {
                if (piece.Letter is not { } letter || letter == done) continue;
                done = letter;
                object? key = null;
                if (starts.TryGetValue(letter,out int start))
                {
                    at = start;
                    if (Array.Find(notes,n => start >= n.Start && start < n.End) is { Note: { } note } sign)
                        if (sign.Own) signs.Add(letter);
                        else key = note;
                }
                letters.Add((letter,at,key ?? letter.Inset ?? (object?)Link(sheet,letter)));
            }
            // The spaces between the words of a link belong to it, also those between two lines.
            for (int i = 0, last = -1; i < letters.Count; i++)
            {
                if (letters[i].Letter.Blank) continue;
                if (last >= 0 && letters[last].Key is int link && link.Equals(letters[i].Key))
                    for (int k = last+1; k < i; k++) letters[k] = letters[k] with { Key = link };
                last = i;
            }
            int next = 0;
            foreach (var (letter,place,key) in letters)
            {
                while (next < notes.Length && place >= notes[next].End) Follow(notes[next++]);
                if (signs.Contains(letter))
                {
                    label.Add(sheet,letter,null,null);
                    continue;
                }
                // The room behind a sign belongs to it.
                if (letter.Blank && words.Kids.Count == 0 && label.Kids.Count != 0)
                {
                    label.Add(sheet,letter,null,null);
                    continue;
                }
                int? lead = key is int own1 ? own1 : key is FlowNote ? Link(sheet,letter) : null;
                words.Add(sheet,letter,key,() =>
                {
                    var link = lead is int number && !Tags.Notes.ContainsKey((sheet.Number,number)) ? Tags.Notes[(sheet.Number,number)] = new("Link") : null;
                    var outer = key switch
                    {
                        FlowNote => new TagNode("Reference"),
                        PageReading.Inset inset => new("Formula") { Alternative = inset.Text, Owner = (sheet,inset.Box) },
                        _ => null
                    };
                    if (outer != null && link != null) outer.Kids.Add(link);
                    return (outer ?? link) is { } made ? (made,link ?? made) : null;
                });
                if (lead == null) continue;
                if (!Tags.Leads.TryGetValue((sheet.Number,lead.Value),out var own)) Tags.Leads[(sheet.Number,lead.Value)] = own = new();
                own.Append(letter.Text);
            }
            while (next < notes.Length) Follow(notes[next++]);

            void Follow((int Start,int End,FlowNote Note,bool Own) sign)
            {
                if (!sign.Own && Note(sign.Note,depth+1) is { } node) words.Insert(node);
            }
        }

        // Which link lies over a letter. The last one counts, as it does for a click.
        int? Link(FlowSheet sheet,Letter letter)
        {
            if (!areas.TryGetValue(sheet,out var known))
                areas[sheet] = known = [.. links(sheet.Number).SelectMany(l => l.Areas.Select(a => a.Bounds).Select(b => (l.Index,(b.Left,b.Top,b.Left+b.Width,b.Top+b.Height)))).Reverse()];
            if (known.Length == 0 || letter.Blank && letter.Line.Letters[0] == letter) return null;
            var (x,y) = letter.Line.At((letter.From+letter.To)/2,letter.Line.Level+.3*letter.Line.Size);
            foreach (var (index,box) in known)
                if (x >= box.X && x <= box.R && y >= box.Y && y <= box.T) return index;
            return null;
        }

        TagNode? Note(FlowNote note,int depth)
        {
            if (depth > MostDepth || !noted.Add(note)) return null;
            var node = new TagNode("Note");
            foreach (var item in note.Items)
            {
                if (item is not FlowPassage passage)
                {
                    Put([item],new(node.Kids),node.Kids,depth+1);
                    continue;
                }
                var (label,words) = Words(passage,depth);
                if (label.Count != 0) node.Kids.Add(new TagNode("Lbl").With(label));
                if (words.Count != 0) node.Kids.Add(new TagNode("P").With(words));
            }
            return node.Kids.Count == 0 ? null : node;
        }

        TagNode? Table(FlowTable table,int depth)
        {
            if (depth >= MostDepth || table.Cells.TrueForAll(c => c.Items.Count == 0)) return null;
            var (rows,columns) = (table.Heights.Count,table.Columns.Length-1);
            int heads = table.Heads != 0 ? Math.Min(table.Heads,rows-1) : Headed(table) ? 1 : 0;
            bool first = Named(table,heads);
            var node = new TagNode("Table") { Owner = table.LastSheet == table.Sheet ? (table.Sheet,table.Box) : null };
            var (head,main) = (new TagNode("THead"),new TagNode("TBody"));
            var places = table.Cells.ToLookup(c => (c.Row,c.Column));
            var taken = new int[columns];
            // A program can say itself that the heads on the other pages are an ornament.
            var spoken = table.Cells.GroupBy(c => c.Row).Where(g => g.All(c => c.LastRow == c.Row) && g.SelectMany(c => c.Items).SelectMany(Texts).SelectMany(t => t.Source.Lines).SelectMany(l => l.Letters).Where(l => !l.Blank).ToArray() is { Length:>0 } own &&
                Array.TrueForAll(own,l => Tags.Of(l.Mark,l.Index) is { Decorates:true })).Select(g => g.Key).ToHashSet();
            for (int r = 0; r < rows; r++)
            {
                var line = new TagNode("TR");
                for (int c = 0; c < columns; c++)
                {
                    if (taken[c] > r) continue;
                    var cell = places[(r,c)].FirstOrDefault();
                    // A cell takes the places that no other one has.
                    int wide = 1, last = Math.Min(cell?.LastRow ?? r,r < heads ? heads-1 : rows-1);
                    while (cell != null && c+wide <= Math.Min(cell.LastColumn,columns-1) && taken[c+wide] <= r) wide++;
                    for (int k = c; k < c+wide; k++) taken[k] = last+1;
                    string? scope = r < heads ? "Column" : first && c == 0 ? "Row" : null;
                    var made = new TagNode(scope != null ? "TH" : "TD") { ColumnSpan = wide, RowSpan = last-r+1, Scope = scope };
                    line.Kids.Add(made);
                    if (cell == null) continue;
                    Tags.Cells.Add((cell.Sheet ?? table.Sheet,cell.Room,made));
                    Put(cell.Items,new(made.Kids),made.Kids,depth+1);
                }
                if (!(spoken.Contains(r) && line.Kids.TrueForAll(k => ((TagNode)k).RowSpan == 1) && line.Kids.Count != 0 && Array.TrueForAll(taken,t => t == r+1))) (r < heads ? head : main).Kids.Add(line);
            }
            if (head.Kids.Count != 0) node.Kids.Add(head);
            if (main.Kids.Count != 0) node.Kids.Add(main);
            return node;
        }

        static bool? Strong(FlowCell cell)
        {
            var own = Within(cell.Items,boxes:false).ToArray();
            return own.Length == 0 ? null : own.All(p => p.Look.Bold);
        }

        // Whether the first row says what stands in the columns: it is bold or has a ground, and the others are and have not.
        static bool Headed(FlowTable table)
        {
            if (table.Heights.Count < 2) return false;
            var above = table.Cells.FindAll(c => c.Row == 0);
            var below = table.Cells.FindAll(c => c.Row > 0 && c.Column > 0);
            if (above.Exists(c => c.LastRow >= table.Heights.Count-1) || above.Count(c => c.Items.Count != 0) < Math.Min(2,table.Columns.Length-1) || below.Count == 0) return false;
            var strong = above.ConvertAll(Strong);
            var others = below.ConvertAll(Strong);
            if (strong.TrueForAll(s => s != false) && 2*others.Count(o => o == true) < others.Count(o => o != null)) return true;
            var ground = above[0].Ground;
            return ground is not (null or 0xffffff) && above.TrueForAll(c => c.Ground == ground) && below.FindAll(c => c.Row == above.Max(a => a.LastRow)+1).TrueForAll(c => c.Ground != ground) && below.Count(c => c.Ground == ground) < .2*below.Count;
        }

        // Whether the first column says what stands in the rows: it is bold, and the others are not.
        static bool Named(FlowTable table,int heads)
        {
            var own = table.Cells.FindAll(c => c.Row >= heads && c.Column == 0).ConvertAll(Strong);
            var others = table.Cells.FindAll(c => c.Row >= heads && c.Column > 0).ConvertAll(Strong);
            return own.Count(s => s == true) > 1 && own.TrueForAll(s => s != false) && others.Exists(o => o != null) && 2*others.Count(o => o == true) < others.Count(o => o != null);
        }

        void Draw(FlowFigure figure,Action<TagNode> put,int depth)
        {
            if (figure.Body is { } body)
            {
                if (depth >= MostDepth) return;
                var box = new TagNode("Sect");
                Put(body.Cells.SelectMany(c => c.Items),new(box.Kids),box.Kids,depth+1);
                if (box.Kids.Count != 0) put(box);
                return;
            }
            var inner = figure.Texts.OrderBy(t => t.Source.Order).ToArray();
            if (figure.Marks.Count == 0 || Decorates(figure))
            {
                foreach (var text in inner) if (Text(text) is { } alone) put(alone);
                return;
            }
            string? says = string.Join(' ',figure.Marks.Select(m => m.Says ?? (m.Item as PdfPictureItem)?.Description).Where(s => !string.IsNullOrWhiteSpace(s)).Distinct());
            var node = new TagNode("Figure") { Owner = (figure.Sheet,figure.Box), Alternative = says.Length == 0 ? null : says };
            var part = new DrawnPart(figure.Sheet);
            foreach (var mark in figure.Marks) Tags.Marks.TryAdd(mark.Mark,part);
            node.Kids.Add(part);
            // 9.3.6. Text that nobody sees and that says what the picture shows.
            foreach (var paragraph in figure.Marks.SelectMany(m => m.Words ?? []))
            {
                var words = new Reading(this);
                foreach (var letter in paragraph.Lines.SelectMany(l => l.Read)) words.Add(figure.Sheet,letter,null,null);
                node.Kids.AddRange(words.Kids);
            }
            foreach (var text in inner) if (Text(text) is { } own) node.Kids.Add(own);
            Tags.Figures.Add((figure,node));
            put(node);
            Tags.Places.Add((figure.Sheet,figure.Box,node.Kids,null));

            TagNode? Text(FlowText text)
            {
                if (!said.Add(text)) return null;
                var words = new Reading(this);
                Say(text,null,words,words,depth);
                return words.Kids.Count == 0 ? null : new TagNode("P").With(words.Kids);
            }
        }

        // Whether a figure is only there for the looks of its page.
        bool Decorates(FlowFigure figure)
        {
            var sheet = figure.Sheet;
            var (x,y,r,t) = figure.Marks.Select(m => m.Box).Aggregate(ContentTrace.Union);
            if (r-x < 3 || t-y < 3 || r-x < 10 && t-y < 10) return true;
            if (figure.Marks is [var only] && Little(only.Box) && small.GetValueOrDefault(Motif(only)) > 2) return true;
            // A ground behind everything.
            if (figure is { Place:FlowPlace.Behind, Texts.Count:0 } && (r-x)*(t-y) > .5*sheet.Width*sheet.Height && figure.Fixed) return true;
            if (!plain.TryGetValue(sheet,out var known)) plain[sheet] = known = [.. sheet.Surfaces.SelectMany(s => s.Marks),.. sheet.Rules.Select(l => l.Mark)];
            // Lines and boxes alone show something if there are several of them with words, as in a chart.
            return figure.Marks.TrueForAll(known.Contains) && (figure.Texts.Count == 0 || figure.Marks.Count < 4);
        }

        // Nothing that a page says gets lost, for example what is covered or lies on a layer that is off.
        void Rest()
        {
            var kids = Tags.Document.Kids;
            var pages = new List<int>();
            foreach (var sheet in flow.Sheets)
                foreach (var paragraph in sheet.Reading.Paragraphs)
                {
                    if (paragraph.Lines.TrueForAll(l => l.Letters.TrueForAll(c => c.Blank || Tags.Of(c.Mark,c.Index) != null))) continue;
                    var words = new Reading(this);
                    foreach (var letter in paragraph.Lines.SelectMany(l => l.Read))
                        if (Tags.Of(letter.Mark,letter.Index) == null) words.Add(sheet,letter,null,null);
                    if (words.Kids.Count == 0) continue;
                    if (pages.Count != kids.Count)
                    {
                        pages.Clear();
                        foreach (var kid in kids) pages.Add(Page((TagNode)kid,0) ?? pages.LastOrDefault());
                    }
                    int at = pages.FindLastIndex(p => p <= sheet.Number)+1;
                    kids.Insert(at,new TagNode("P").With(words.Kids));
                    pages.Insert(at,sheet.Number);
                }
        }

        // 14.8.4.4.2. A link over a picture stands around it, one over a part of the picture in it.
        void Leads()
        {
            var parents = new Dictionary<TagNode,TagNode>(ReferenceEqualityComparer.Instance);
            Climb(Tags.Document,0);
            var figures = Tags.Figures.ToLookup(f => f.Figure.Sheet);
            foreach (var sheet in flow.Sheets)
                foreach (var link in links(sheet.Number))
                {
                    var place = new TaggedAnnotation(sheet.Number,link.Index);
                    if (Tags.Notes.TryGetValue((sheet.Number,link.Index),out var known))
                    {
                        known.Kids.Add(place);
                        continue;
                    }
                    TagNode? best = null;
                    double most = 0;
                    bool whole = false;
                    foreach (var (figure,node) in figures[sheet])
                    {
                        var (x,y,r,t) = figure.Box;
                        double common = 0;
                        foreach (var area in link.Areas.Select(a => a.Bounds)) common += Math.Max(0,Math.Min(r,area.Left+area.Width)-Math.Max(x,area.Left))*Math.Max(0,Math.Min(t,area.Top+area.Height)-Math.Max(y,area.Top));
                        if (common <= most || common < .5*Math.Min((r-x)*(t-y),link.Areas.Sum(a => a.Bounds.Width*a.Bounds.Height))) continue;
                        (best,most,whole) = (node,common,common > .5*(r-x)*(t-y));
                    }
                    if (best == null) continue;
                    var made = Tags.Notes[(sheet.Number,link.Index)] = new TagNode("Link");
                    if (whole && parents.TryGetValue(best,out var parent) && parent.Role != "Link")
                    {
                        parent.Kids[parent.Kids.IndexOf(best)] = made;
                        made.Kids.Add(best);
                        (parents[made],parents[best]) = (parent,made);
                    }
                    else best.Kids.Add(made);
                    made.Kids.Add(place);
                }

            void Climb(TagNode node,int depth)
            {
                foreach (var kid in node.Kids)
                    if (kid is TagNode inner)
                    {
                        parents[inner] = node;
                        if (depth < 8*MostDepth) Climb(inner,depth+1);
                    }
            }
        }

        // 14.8.4.4.3. The fields of a form stand where one fills them in: in their cell, behind the words on the same line, or below what stands above them.
        void Fields(FlowSheet sheet,IReadOnlyList<(int Index,PdfViewBox Box)> fields)
        {
            if (fields.Count == 0) return;
            var cells = Tags.Cells.FindAll(c => c.Sheet == sheet);
            var places = Tags.Places.FindAll(p => p.Sheet == sheet);
            var added = new HashSet<object>(ReferenceEqualityComparer.Instance);
            var rows = new List<(double Bottom,List<(int Index,PdfViewBox Box)> Fields)>();
            foreach (var field in fields.OrderBy(f => f.Box.Top+f.Box.Height/2))
                if (rows.Count != 0 && field.Box.Top+field.Box.Height/2 < rows[^1].Bottom) rows[^1].Fields.Add(field);
                else rows.Add((field.Box.Top+field.Box.Height,[field]));
            foreach (var (index,box) in rows.SelectMany(r => r.Fields.OrderBy(f => f.Box.Left)))
            {
                var node = new TagNode("Form").With(new TaggedAnnotation(sheet.Number,index));
                Tags.Notes[(sheet.Number,index)] = node;
                added.Add(node);
                double x = box.Left+box.Width/2, y = box.Top+box.Height/2;
                var inside = cells.FindAll(c => x >= c.Room.Left && x <= c.Room.Right && y >= c.Room.Top && y <= c.Room.Bottom);
                if (inside.Count != 0)
                {
                    inside.MinBy(c => (c.Room.Right-c.Room.Left)*(c.Room.Bottom-c.Room.Top)).Node.Kids.Add(node);
                    continue;
                }
                var beside = places.FindAll(p => p.Box.Y < y && p.Box.T > y && p.Box.X < x);
                var above = beside.Count != 0 ? beside : places.FindAll(p => p.Box.T <= y+2);
                if (above.Count == 0)
                {
                    // Before everything else on its page.
                    int first = Tags.Document.Kids.FindIndex(k => k is TagNode own && !added.Contains(own) && Page(own,0) >= sheet.Number);
                    Tags.Document.Kids.Insert(first < 0 ? Tags.Document.Kids.Count : first,node);
                    continue;
                }
                var (_,_,into,behind) = beside.Count != 0 ? above.MaxBy(p => p.Box.X) : above.MaxBy(p => p.Box.T);
                int at = behind == null ? into.Count : into.IndexOf(behind)+1;
                while (at < into.Count && added.Contains(into[at])) at++;
                into.Insert(at,node);
            }
        }

        // The page on which an element begins.
        static int? Page(TagNode node,int depth)
        {
            foreach (var kid in node.Kids)
                if (kid is DrawnPart part) return part.Sheet!.Number;
                else if (kid is TagNode inner && depth < 4*MostDepth && Page(inner,depth+1) is int page) return page;
            return null;
        }

        void Settle(TagNode node,int depth)
        {
            foreach (var kid in node.Kids)
                if (kid is DrawnPart part) part.Node = node;
                else if (kid is TagNode inner && depth < 8*MostDepth) Settle(inner,depth+1);
        }
    }
}
