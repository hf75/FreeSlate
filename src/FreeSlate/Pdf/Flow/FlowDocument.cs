namespace FreeSlate.Pdf;

/// <summary>A part of the new document whose pages have the same size, edges, columns, headers and footers.</summary>
sealed class FlowSection
{
    internal double Width, Height;
    /// <summary>The upper and the lower edge of the text, from the top of the page.</summary>
    internal double Top, Bottom;
    /// <summary>How far down its text goes, without notes.</summary>
    internal double Lowest;
    /// <summary>The left and right edges of its columns, from the left of the page.</summary>
    internal List<(double Left,double Right)> Columns = [];
    internal double Left => Columns.Min(c => c.Left);
    internal double Right => Columns.Max(c => c.Right);
    /// <summary>Whether its columns follow each other from the right to the left.</summary>
    internal bool Backwards => Columns.Count > 1 && Columns[0].Left > Columns[1].Left;
    /// <summary>Whether it begins on the page on which the one before it ends.</summary>
    internal bool Continues;
    /// <summary>Whether lines are drawn between its columns.</summary>
    internal bool Parted;
    internal readonly List<FlowItem> Items = [];

    /// <summary>The pages whose headers and footers are those of this section, and what they are: on its first page, on its left pages, and on all others.</summary>
    internal readonly List<FlowSheet> Sheets = [];
    internal FlowDocument.Margins? First, Even, Usual;
    /// <summary>The lines around its pages, and whether only its first page has them, or only the others.</summary>
    internal FlowBorder? Border;
    internal bool? Framed;
    /// <summary>The number of its first page, if it shows one.</summary>
    internal int? Number;
    /// <summary>How far its headers and footers are from the edges of the page.</summary>
    internal double Header = 36, Footer = 36;
}

/// <summary>A document that goes on from page to page, made of the pages of one in which everything has its fixed place.</summary>
sealed partial class FlowDocument
{
    readonly CancellationToken token;
    internal readonly PdfDocument Document;
    internal readonly FlowFonts Letters;
    internal readonly List<FlowSheet> Sheets;
    internal readonly List<FlowSection> Sections = [];

    /// <param name="comments">Whether the comments of the document come along.</param>
    /// <param name="keeps">Whether everything keeps its place on its page. If nothing is said that is so for slides.</param>
    /// <param name="placed">Whether the texts keep where each of their letters stands.</param>
    /// <param name="slides">Whether each page becomes a slide: then everything on it stays on it, also what other pages have at the same place, and no text belongs to
    /// another one as its note or its first letter.</param>
    /// <param name="controls">Whether the fields of a form can be filled out in the new document as well.</param>
    /// <param name="word">Whether it is for Word, which knows notes at the end of a document, and in which a diagram has to stay together.</param>
    internal FlowDocument(PdfDocument document,IEnumerable<int> pages,bool comments,bool? keeps,CancellationToken token,bool placed = false,bool slides = false,bool controls = false,bool word = false)
    {
        (Document,this.token,Letters) = (document,token,new(Fonts.FontLocator.Default) { Placed = placed, Step = slides ? .1 : .5 });
        Sheets = [.. pages.Select(p => document.ReadForFlow(p,Letters,comments,token,controls:controls))];
        Fixed = slides || (keeps ?? Presented(document,Sheets));
        FindKerning();
        FindLanguage();
        FindHeld();
        FindSqueezing();
        Comparing.FindRunning(Sheets.ConvertAll(s => s.Known));
        // Fields at the same place of each page can say something else on each of them.
        foreach (var text in Sheets.SelectMany(s => s.Texts))
            if (text.Insets.Exists(i => i.Inset.Field != null)) text.Known.Running = false;
        foreach (var sheet in Sheets) Free(sheet);
        FreeNotes();
        foreach (var sheet in Sheets)
            if (!slides && Border(sheet) is { } border) borders[sheet] = border;
        // First the tables, so that what is left on several pages can belong to their headers.
        var things = new Dictionary<FlowSheet,List<Thing>>();
        foreach (var sheet in Sheets)
        {
            token.ThrowIfCancellationRequested();
            things[sheet] = [.. sheet.Texts.Where(t => t.Runs.Count != 0).Select(Thing.Of)];
            if (!slides) FindCaps(things[sheet]);
            Charts(sheet,things[sheet]);
            if (word && !Fixed) Diagrams(sheet,things[sheet],token);
            foreach (var table in RuledTables(sheet,things[sheet])) Settle(table);
        }
        if (!slides) FindRepeated();
        foreach (var sheet in Sheets) margins[sheet] = slides ? new(new("",[],0),new("",[],0)) : Margin(sheet,things[sheet]);
        if (word) FindEndnotes(things);
        if (!slides) FindNotes(things);
        var bands = new List<FlowBand>();
        foreach (var sheet in Sheets)
        {
            token.ThrowIfCancellationRequested();
            bands.AddRange(Read(sheet,things[sheet]));
        }
        Divide(bands);
        Join();
        CountNotes();
        FindRemarks();
        FindContents();
        FindLoose();
        Anchor();
        Style();
        FindGoals();
        Measure();
        List();
        if (slides) return;
        Gaps();
        Space();
    }

    /// <summary>What stands on a page that keeps its place, in the order in which it lies above each other.</summary>
    internal IEnumerable<FlowFigure> Placed(FlowSheet sheet) => floating[sheet].Where(f => !f.Empty).OrderBy(f => f.Place == FlowPlace.Behind ? 0 : stuck.Contains(f) ? 2 : 1);

    /// <summary>Whether formulas are to become formulas again where that is possible.</summary>
    internal bool Equations { get; init; }

    /// <summary>The looks of comments.</summary>
    readonly HashSet<FlowFigure> stuck = [];

    // What comments draw and say by themselves lies over everything else.
    static IEnumerable<FlowFigure> Stuck(FlowSheet sheet)
    {
        foreach (var laid in sheet.Laid)
        {
            List<FlowMark> marks = [.. Marks(laid)];
            if (marks.Count == 0 && laid.Texts.Count == 0) continue;
            var figure = new FlowFigure(sheet) { Place = FlowPlace.Front, LastSheet = sheet, Box = marks.Select(m => m.Box).Concat(laid.Texts.Select(t => t.Box)).Aggregate(ContentTrace.Union) };
            figure.Marks.AddRange(marks.OrderBy(m => m.Mark.Look!.Order));
            figure.Texts.AddRange(laid.Texts);
            yield return figure;
        }
    }

    List<FlowBand> Read(FlowSheet sheet,List<Thing> things)
    {
        var room = new FlowRoom(0,0,sheet.Width,sheet.Height);
        var figures = floating[sheet] = Drawn(sheet,[.. Marks(sheet)],things,room,page:true);
        // What is written upwards or across keeps its place.
        figures.AddRange(things.Where(t => t.Text is { Flat:false }).Select(t => Figure(t.Text!)));
        things.RemoveAll(t => t.Text is { Flat:false });
        var above = Stuck(sheet).ToArray();
        stuck.UnionWith(above);
        figures.AddRange(above);
        if (Fixed) Lay(sheet,things,figures);
        if (things.Count == 0 && ending.Contains(sheet))
        {
            figures.AddRange(Left(sheet,Marks(sheet)));
            if (figures.Count == 0) return [];
        }
        // A page without anything else still needs something they can belong to, and an empty one is a page as well.
        if (things.Count == 0) things.Add(Thing.Of(new FlowFigure(sheet) { LastSheet = sheet, Box = (0,72,1,73) }));
        var bands = Arrange(sheet,things,room);
        foreach (var band in bands)
        {
            foreach (var items in band.Items) Take(items);
            // 17.6.4. Lines between the columns.
            if (band.Columns.Count < 2) continue;
            var order = band.Columns.OrderBy(c => c.Left).ToArray();
            foreach (var rule in sheet.Rules)
                if (!rule.Across && !rule.Used && Enumerable.Range(1,order.Length-1).Any(i => rule.At > order[i-1].Right-1 && rule.At < order[i].Left+1)) rule.Used = rule.Mark.Used = band.Parted = true;
        }
        figures.AddRange(Left(sheet,Marks(sheet)));
        return bands;
    }

    /// <summary>All paragraphs, also those in tables and boxes.</summary>
    IEnumerable<FlowPassage> Passages => Sections.SelectMany(s => Within(s.Items));

    IEnumerable<FlowPassage> Marginal => Sections.SelectMany(s => new[] { s.First, s.Even, s.Usual }).OfType<Margins>().Distinct().SelectMany(m => Within(m.Above.Items).Concat(Within(m.Below.Items)));

    /// <summary>The figures among them, also those in tables and boxes.</summary>
    static IEnumerable<FlowFigure> Drawings(IEnumerable<FlowItem> items)
    {
        foreach (var item in items)
        {
            var own = item is FlowFigure itself ? item.Figures.Append(itself) : item.Figures;
            foreach (var figure in own) yield return figure;
            foreach (var table in own.Select(f => f.Body).Prepend(item as FlowTable))
                if (table != null)
                    foreach (var figure in Drawings(table.Cells.SelectMany(c => c.Items))) yield return figure;
        }
    }

    internal static IEnumerable<FlowPassage> Within(IEnumerable<FlowItem> items,bool boxes = true)
    {
        foreach (var item in items)
        {
            if (item is FlowPassage passage) yield return passage;
            foreach (var table in (boxes ? item.Figures.Select(f => f.Body).Append((item as FlowFigure)?.Body) : []).Prepend(item as FlowTable))
                if (table != null)
                    foreach (var cell in table.Cells)
                        foreach (var inner in Within(cell.Items,boxes)) yield return inner;
        }
    }

    // The texts in boxes of their own. They have nothing to do with the table in which such a box perhaps stands.
    static IEnumerable<FlowPassage> Boxed(IEnumerable<FlowItem> items)
    {
        foreach (var item in items)
        {
            if (item is FlowTable table)
                foreach (var inner in Boxed(table.Cells.SelectMany(c => c.Items))) yield return inner;
            foreach (var body in item.Figures.Select(f => f.Body).Prepend((item as FlowFigure)?.Body))
                if (body != null)
                    foreach (var cell in body.Cells)
                    {
                        foreach (var passage in cell.Items.OfType<FlowPassage>()) yield return passage;
                        foreach (var inner in Boxed(cell.Items)) yield return inner;
                    }
        }
    }

    // Pages of the same size whose texts stand in the same columns are a section.
    void Divide(List<FlowBand> bands)
    {
        FlowBand? before = null;
        var changes = Changes();
        bool changed = false;
        foreach (var band in bands)
        {
            if (band.Items.All(i => i.Count == 0)) continue;
            var section = Sections.LastOrDefault();
            changed |= before?.Sheet != band.Sheet && changes.Contains(band.Sheet);
            bool other = section == null || before == null || Math.Abs(before.Sheet.Width-band.Sheet.Width) > 1 || Math.Abs(before.Sheet.Height-band.Sheet.Height) > 1 || !Alike(before,band);
            // A paragraph that goes on on the next page belongs to one section. Another header then has to wait.
            if (other || changed && before!.Sheet != band.Sheet && !(section!.Items[^1] is FlowPassage last && band.Items[0].FirstOrDefault() is FlowPassage next &&
                Continues(last,next,section.Columns.Count == 1 ? Edges([.. section.Items],section.Width) ?? section.Columns[0] : section.Columns[last.LastColumn])))
            {
                Sections.Add(section = new() { Width = band.Sheet.Width, Height = band.Sheet.Height, Columns = [.. band.Columns], Continues = before?.Sheet == band.Sheet });
                changed = false;
            }
            section!.Parted |= band.Parted;
            for (int i = 0; i < band.Items.Length; i++)
                foreach (var item in band.Items[i])
                {
                    item.Column = item.LastColumn = i;
                    section.Items.Add(item);
                }
            before = band;
        }
        foreach (var group in Sections.GroupBy(s => (Math.Round(s.Width),Math.Round(s.Height)))) Frame([.. group]);
        Raise();
        Part();
        foreach (var section in Sections) Even(section);
        // The header of a page is that of the first section on it.
        var known = new HashSet<FlowSheet>();
        foreach (var section in Sections) Attach(section,[.. section.Items.Select(i => i.Sheet).Distinct().Where(known.Add)]);
        if (Paired) Pair();

        static bool Alike(FlowBand a,FlowBand b) => a.Columns.Count == b.Columns.Count && (a.Columns.Count == 1 || a.Columns.Zip(b.Columns).All(c => Math.Abs(c.First.Left-c.Second.Left) < 8));
    }

    // The edges of the text, as far as its lines tell them.
    void Frame(List<FlowSection> sections)
    {
        double width = sections[0].Width, height = sections[0].Height;
        FlowItem[] across = [.. sections.Where(s => s.Columns.Count == 1).SelectMany(s => s.Items)];
        var single = Edges(across,width);
        foreach (var section in sections.Where(s => s.Columns.Count > 1))
            for (int i = 0; i < section.Columns.Count; i++)
            {
                var (from,to) = section.Columns[i];
                if (Edges([.. section.Items.Where(t => t.Column == i)],width,(from,to)) is { } own) (from,to) = own;
                section.Columns[i] = (from,to);
            }
        // Lines in the middle do not tell the edges, while columns beside or below them do.
        if (single is var (low,high) && !Array.Exists(across,t => t is FlowTable || t is FlowPassage { Frame:null, Alignment: not PdfTextAlignment.Center }) && sections.Where(s => s.Columns.Count > 1).MaxBy(s => s.Items.Count) is { } wide &&
            wide.Left <= low+2 && wide.Right >= high-2) single = (wide.Left,wide.Right);
        foreach (var section in sections)
        {
            if (section.Columns.Count == 1)
            {
                section.Columns = [single ?? (72,width-72)];
                continue;
            }
            if (single is not var (left,right)) continue;
            int first = section.Backwards ? section.Columns.Count-1 : 0, last = section.Columns.Count-1-first;
            if (Math.Abs(section.Left-left) < 4) section.Columns[first] = section.Columns[first] with { Left = left };
            if (Math.Abs(section.Right-right) < 6) section.Columns[last] = section.Columns[last] with { Right = right };
        }
        // Some texts go on beyond the edge of the page. Word gives them no room at all if the text may end there, and sets each letter on a line of its own.
        foreach (var section in sections)
            for (int i = 0; i < section.Columns.Count; i++)
                if (section.Columns[i] is var (from,to) && (from < 0 || to > width)) section.Columns[i] = (Math.Clamp(from,0,width-20),Math.Clamp(to,20,width));
        Limit(sections,height);
    }

    // Most columns are as wide as each other. The lines of all of them together tell how wide that is.
    static void Even(FlowSection section)
    {
        var columns = section.Columns;
        double wide = columns.Max(c => c.Right-c.Left), step = columns.Count < 2 ? 0 : Math.Abs(columns[1].Left-columns[0].Left);
        if (columns.Count < 2 || step < wide+2 || columns.Exists(c => wide-c.Right+c.Left > 8) || Enumerable.Range(1,columns.Count-1).Any(i => Math.Abs(Math.Abs(columns[i].Left-columns[i-1].Left)-step) > 3)) return;
        bool back = section.Backwards;
        var claims = new List<(double Low,double High,double Weight)>();
        double longest = 0;
        foreach (var passage in section.Items.OfType<FlowPassage>().Where(p => p.Frame == null && p.Backwards == back))
        {
            double from = back ? -columns[passage.Column].Right : columns[passage.Column].Left;
            claims.AddRange(Claims(passage,back).Select(c => (c.Low-from,c.High-from,c.Weight)));
            if (passage.LastColumn == passage.Column) longest = Math.Max(longest,(back ? -passage.Box.X : passage.Box.R)-from);
        }
        // The margins on both sides of the page are the same in most documents.
        double wanted = back ? columns[^1].Right+columns[0].Right-section.Width : section.Width-columns[0].Left-columns[^1].Left;
        wide = Math.Min(step-2,Math.Max(longest+.1,Agree(claims,wanted) ?? wide));
        for (int i = 0; i < columns.Count; i++) columns[i] = back ? (columns[i].Right-wide,columns[i].Right) : (columns[i].Left,columns[i].Left+wide);
    }

    // Where the lines of a paragraph say that its edge must be: behind the longest of them, but before the word that has not found room any more.
    static IEnumerable<(double Low,double High,double Weight)> Claims(FlowPassage passage,bool back)
    {
        var text = passage.Main;
        if (text.Rows < 2 || text.Backwards != back) yield break;
        var (least,most) = text.Reach();
        if (passage.Alignment == PdfTextAlignment.Justify) yield return (least-.5,least+.5,text.Rows-1);
        else if (passage.Alignment == (back ? PdfTextAlignment.Right : PdfTextAlignment.Left) && most > least) yield return (least,most,text.Rows-1);
    }

    // Where the text of most pages begins. The first one can have a letterhead above that, or begin farther down.
    double Begin(FlowItem[] items)
    {
        var pages = items.GroupBy(i => i.Sheet).Select(g => (Sheet:g.Key,Top:g.Min(Upper),Figure:g.MinBy(Upper) is FlowFigure)).ToArray();
        if (pages.Length == 0) return 72;
        double first = pages.Where(p => p.Sheet == Sheets[0]).Select(p => p.Top).FirstOrDefault(double.MaxValue);
        var others = pages.Where(p => p.Sheet != Sheets[0]).Select(p => p.Top).Order().ToArray();
        if (others.Length == 0) return first;
        var (at,count) = others.Select(t => (At:t,Count:others.Count(o => Math.Abs(o-t) < 1))).MaxBy(c => c.Count);
        return count > 1 || Array.Exists(pages,p => p.Figure && p.Top < at) ? at : Math.Min(first,others[0]);
    }

    // What stands above the text of the other pages: a letterhead belongs to the header of the first page, and figures have a place of their own.
    void Raise()
    {
        for (int i = 0; i < Sections.Count; i++)
        {
            var section = Sections[i];
            if (section.Continues) continue;
            if (i == 0 && section.Columns.Count == 1 && Sheets.Count > 1 && section.Items.Exists(t => t.Sheet == Sheets[0] && Upper(t) >= section.Top-4))
            {
                int count = section.Items.FindIndex(t => Upper(t) >= section.Top-4);
                var own = section.Items.GetRange(0,count);
                double usual = Sheets.SelectMany(s => s.Texts).GroupBy(t => t.Look.Size).MaxBy(g => g.Sum(t => t.Text.Length))?.Key ?? 0;
                if (count != 0 && own.TrueForAll(t => t.Sheet == Sheets[0] && t.LastSheet == Sheets[0]) && own.Exists(t => t is not FlowFigure) && (own.Exists(t => t is FlowFigure or FlowTable) || Upper(section.Items[count])-Lower(own[^1]) > 18 && own.TrueForAll(t => t is not FlowPassage p || p.Look.Size < 1.35*usual)))
                {
                    var there = margins[Sheets[0]];
                    margins[Sheets[0]] = there with { Above = new(there.Above.Key+"\n\u00a7",[.. there.Above.Items.Concat(own).OrderBy(t => t.Box.Y)],Math.Min(own.Min(Upper),there.Above.Items.Count == 0 ? double.MaxValue : there.Above.Distance)) };
                    section.Items.RemoveRange(0,count);
                }
            }
            foreach (var figure in section.Items.OfType<FlowFigure>().Where(f => f is { Empty:false, Body:null } && f.Box.Y < section.Top-4).ToArray())
            {
                if (!section.Items.Exists(t => t != figure && t.Sheet == figure.Sheet && t is not FlowFigure)) continue;
                section.Items.Remove(figure);
                (figure.Place,figure.Fixed) = (FlowPlace.Front,true);
                floating[figure.Sheet].Add(figure);
            }
            // So do a few words that only some pages have up there, for example fields, or that go beyond the paper below.
            if (section.Columns.Count != 1) continue;
            var raised = section.Items.OfType<FlowPassage>().Where(p => p.Sheet == p.LastSheet && p.Frame == null && (Upper(p) < section.Top-4 && (Upper(p)+Lower(p))/2 < section.Top+2 || Lower(p) > section.Height))
                .GroupBy(p => p.Sheet).Where(g => g.Sum(p => p.Pieces.Sum(e => e.Text.Rows)) < 7 && section.Items.Exists(t => t.Sheet == g.Key && t is not FlowFigure && !g.Contains(t))).ToArray();
            if (4*raised.Length > section.Items.Select(t => t.Sheet).Distinct().Count()+3) continue;
            foreach (var passage in raised.SelectMany(g => g).ToArray())
            {
                section.Items.Remove(passage);
                foreach (var figure in passage.Pieces.Select(p => p.Text).Distinct().Select(Figure).Concat(passage.Figures))
                {
                    (figure.Place,figure.Fixed) = (FlowPlace.Front,true);
                    floating[passage.Sheet].Add(figure);
                }
            }
        }
    }

    // Lines that are close to the text belong to it even if they stand on other pages as well.
    static void Free(FlowSheet sheet)
    {
        foreach (bool top in new[] { true,false })
            foreach (var text in sheet.Texts.Where(t => t.Known.Running && t.Flat && t.Box.Y < sheet.Height/2 == top).OrderBy(t => top ? -t.Last : t.First).ToArray())
                if (sheet.Texts.Exists(o => o.Flat && !o.Known.Running && o.Look.Font == text.Look.Font && o.Look.Size == text.Look.Size && o.Box.X < text.Box.R && o.Box.R > text.Box.X &&
                    (top ? o.First-text.Last : text.First-o.Last) is var way && way > 0 && way < 1.5*text.Look.Size)) text.Known.Running = false;
    }

    /// <summary>17.3.1.44. Whether a single line of a paragraph can stand at the end of a page or at its beginning.</summary>
    internal bool Loose { get; private set; }

    void FindLoose()
    {
        var (parted,alone) = Count(Sections.SelectMany(s => s.Items).OfType<FlowPassage>());
        Loose = alone != 0 && 12*alone >= parted;
        // Before Word 2013 the lines in the rows of a table did not count.
        if (Loose || Older) return;
        var tables = Sections.SelectMany(s => s.Items).OfType<FlowTable>().Where(t => t.Cuts.Count != 0).ToArray();
        var cells = tables.SelectMany(t => Within([t])).ToArray();
        (parted,alone) = Count(cells);
        if (alone == 0 || 12*alone < parted) return;
        foreach (var passage in Sections.SelectMany(s => s.Items).OfType<FlowTable>().SelectMany(t => Within([t]))) passage.Loose = passage.Pieces.Sum(p => p.Text.Rows) > 1;
    }

    static (int Parted,int Alone) Count(IEnumerable<FlowPassage> passages)
    {
        int parted = 0, alone = 0;
        foreach (var passage in passages)
        {
            var rows = new List<int>();
            foreach (var piece in passage.Pieces)
                if (piece.Tab && rows.Count != 0) rows[^1] = Math.Max(rows[^1],piece.Text.Rows);
                else rows.Add(piece.Text.Rows);
            if (rows.Count < 2) continue;
            parted += rows.Count-1;
            alone += (rows[0] == 1 ? 1 : 0)+(rows[^1] == 1 ? 1 : 0);
        }
        return (parted,alone);
    }

    static (double Left,double Right)? Edges(FlowItem[] items,double width,(double Left,double Right)? known = null)
    {
        var passages = items.OfType<FlowPassage>().Where(p => p.Frame == null).ToArray();
        var tables = items.OfType<FlowTable>().ToArray();
        // Where there is little text but tables, those tell the edges.
        if (tables.Length != 0 && passages.Sum(p => p.Pieces.Sum(e => e.Text.Rows)) < .25*tables.Sum(t => t.Heights.Count))
        {
            var lefts = tables.Select(t => t.Box.X).ToArray();
            double begin = lefts.MaxBy(l => tables.Where(t => Math.Abs(t.Box.X-l) < 1).Sum(t => t.Heights.Count)), end = tables.Where(t => Math.Abs(t.Box.X-begin) < 1).Max(t => t.Box.R);
            var starts = passages.Where(p => p.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify && Math.Abs(p.Box.X-begin) < 9).Select(p => p.Box.X).ToArray();
            return (starts.Length != 0 ? starts.Min() : begin,Math.Max(end,passages.Length == 0 ? 0 : passages.Max(p => p.Box.R)));
        }
        if (passages.Length == 0) return null;
        // For text that is read from the right to the left everything is mirrored at the left edge of the page.
        bool back = 2*passages.Sum(p => p.Backwards ? p.Main.Rows : 0) > passages.Sum(p => p.Main.Rows);
        var begins = back ? PdfTextAlignment.Right : PdfTextAlignment.Left;
        var firsts = passages.Where(p => p.Backwards == back && (p.Alignment == begins || p.Alignment == PdfTextAlignment.Justify)).SelectMany(p => p.Main.Source.Lines.Select((l,i) => back ? -l.To : i == 0 && p.Main.Label is var (_,_,from,_,_) ? from : l.From)).Order().ToArray();
        double first = firsts.Length == 0 ? back ? -passages.Max(p => p.Box.R) : passages.Min(p => p.Box.X) : firsts.Select(l => (At:l,Count:firsts.Count(o => Math.Abs(o-l) < 1))).First(c => c.Count >= Math.Max(1,.04*firsts.Length)).At;
        var claims = passages.SelectMany(p => Claims(p,back)).ToList();
        double farthest = back ? -passages.Min(p => p.Box.X) : passages.Max(p => p.Box.R), wanted = known is var (l,r) ? back ? -l : r : (back ? -width : width)-first;
        double last = Agree(claims,wanted) ?? Math.Max(wanted,farthest);
        return back ? (-last,-first) : (first,last);
    }

    // The place that most of some intervals have in common, a wanted one or a round one if possible.
    static double? Agree(List<(double Low,double High,double Weight)> claims,double wanted)
    {
        if (claims.Count == 0) return null;
        var turns = claims.SelectMany(c => new[] { (At:c.Low,By:c.Weight),(At:c.High,By:-c.Weight) }).OrderBy(t => t.At).ThenBy(t => -t.By).ToArray();
        double sum = 0, best = double.MinValue, from = 0, to = 0;
        for (int i = 0; i+1 < turns.Length; i++)
        {
            sum += turns[i].By;
            if (sum <= best+1e-9) continue;
            (best,from,to) = (sum,turns[i].At,turns[i+1].At);
        }
        if (wanted >= from-.3 && wanted <= to+.3) return wanted;
        return to-from < 1.2 ? (from+to)/2 : Math.Min(from+Math.Max(.6,(to-from)/3),to);
    }

    double Upper(FlowItem item) => item is FlowPassage passage ? passage.First.First-Height(passage.First,first:true).Above : item.Box.Y;
    double Lower(FlowItem item) => item is FlowPassage passage ? passage.Last.Last+Height(passage.Last,first:false).Below : (item as FlowTable)?.End ?? item.Box.T;

    // How far a line reaches above and below the letters' line, as its largest letters want it.
    (double Above,double Below) Height(FlowText text,bool first)
    {
        var line = text.Source.Lines[first ? 0 : ^1];
        double above = 0, below = 0;
        foreach (var group in line.Letters.Where(l => !l.Blank).Select(l => (l.Style,Size:Math.Round(l.Size*2,MidpointRounding.AwayFromZero)/2)).Distinct())
        {
            if (group.Size < .85*line.Size) continue;
            var (up,down) = Letters.Height(Letters.Name(group.Style.Font),group.Style.Bold,group.Style.Italic);
            (above,below) = (Math.Max(above,up*group.Size),Math.Max(below,down*group.Size));
        }
        return (above,below);
    }

    // What goes on on the next page or in the next column.
    void Join()
    {
        foreach (var section in Sections)
            for (int i = 0; i+1 < section.Items.Count; i++)
            {
                var (above,below) = (section.Items[i],section.Items[i+1]);
                if (above.LastSheet == below.Sheet && above.LastColumn == below.Column) continue;
                bool joined = above switch
                {
                    FlowPassage passage when below is FlowPassage next && Continues(passage,next,section.Columns[passage.LastColumn]) => Joined(passage,next),
                    FlowTable table when below is FlowTable next => Continue(table,next,Floor(section,table.LastSheet)-Lower(table)-table.Lines[^1]/2),
                    _ => false,
                };
                if (joined) section.Items.RemoveAt(i--+1);
            }

        static bool Joined(FlowPassage above,FlowPassage below)
        {
            above.Continue(below);
            return true;
        }
    }

    static bool Ended(FlowText text) => text.Text.AsSpan().TrimEnd() is [.., '.' or '!' or '?' or ':' or ';' or '”' or '"' or '“'];

    static bool Continues(FlowPassage above,FlowPassage below,(double Left,double Right) room)
    {
        var (a,b) = (above.Last,below.First);
        if (above.Frame != null || below.Frame != null || !a.Flat || !b.Flat || above.Look.Font != below.Look.Font || Math.Abs(above.Look.Size-below.Look.Size) > .5 || b.Label != null || a.Leader != null || below.Pieces.Count > 1) return false;
        if (above.Look.Bold != below.Look.Bold || a.Text.Length == 0 || b.Text.Length == 0) return false;
        var (last,next) = (a.Source.Lines[^1],b.Source.Lines[0]);
        // The first word would still have found room above.
        if (a.Sheet.Reading.Follower(last,next,b.Sheet.Reading) < room.Right-last.To-.5) return false;
        bool ended = Ended(a), lower = char.IsLower(b.Text[0]);
        if (lower && !ended) return true;
        if (above.Alignment != below.Alignment && b.Rows > 1 && a.Rows > 1) return false;
        // A paragraph that begins further to the right than its lines is a new one.
        if (b.Rows > 1 && next.From > b.Source.Left+2) return false;
        return !ended || Math.Abs(next.From-(b.Rows > 1 ? b.Source.Left : a.Source.Left)) < 2 && a.Rows > 1;
    }
}
