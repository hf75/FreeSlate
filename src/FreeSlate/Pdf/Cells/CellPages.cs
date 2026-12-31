namespace FreeSlate.Pdf;

/// <summary>A page and what it has for cells. A sheet can be printed on several pages, which lie below each other and beside each other then.</summary>
sealed class CellPage(FlowSheet sheet,List<CellStrip> strips)
{
    internal readonly FlowSheet Sheet = sheet;
    internal readonly List<CellStrip> Strips = strips;
    /// <summary>The sheet of a workbook that it shows, if the document says so.</summary>
    internal object? Home { get; set; }
    /// <summary>Its place among the pages of its sheet.</summary>
    internal int Down, Over;
    /// <summary>The first row of pages of what it belongs to, if a sheet shows several things one below the other.</summary>
    internal int From;
    /// <summary>Whether it goes on where the page above it ends.</summary>
    internal bool Follows;
    /// <summary>The rows of a page before it that it has again, because the table that they begin goes on on it.</summary>
    internal List<List<CellPiece>>? Again;
    /// <summary>Where what it has begins, without what it repeats, and how wide it is.</summary>
    internal double Left, Top, Wide;
    /// <summary>Where it begins in its sheet.</summary>
    internal double At;
    /// <summary>Whether there is nothing on it but a header and a footer, and nobody has said something about that.</summary>
    internal bool Empty => !Sheet.Remarks.Exists(r => r.Speaks) && Strips.TrueForAll(s => s.Pieces.Count+s.Rules.Count+s.Surfaces.Count+s.Figures.Count == 0);

    /// <summary>What it has fills this much of it.</summary>
    internal (double X,double Y,double R,double T) Box
    {
        get
        {
            var box = ContentTrace.Nothing;
            foreach (var strip in Strips)
            {
                foreach (var piece in strip.Pieces) box = ContentTrace.Union(box,(piece.Room ?? piece.Cut) is { } room ? (room.Left,room.Top,room.Right,room.Bottom) : piece.Box);
                foreach (var rule in strip.Rules) box = ContentTrace.Union(box,rule.Across ? (rule.From,rule.At,rule.To,rule.At) : (rule.At,rule.From,rule.At,rule.To));
                foreach (var surface in strip.Surfaces) box = ContentTrace.Union(box,surface.Box);
                foreach (var figure in strip.Figures) box = ContentTrace.Union(box,figure.Box);
            }
            return box;
        }
    }
}

sealed partial class FlowDocument
{
    /// <summary>The sheets that these pages make.</summary>
    internal List<CellSheet> Cells(PdfWorkbookSheets kind)
    {
        var pages = new List<CellPage>();
        foreach (var page in Sheets)
        {
            token.ThrowIfCancellationRequested();
            pages.Add(new(page,Strips(page)) { Home = Home(page) ?? Marked(page.Number) });
        }
        // What goes on over another page can be there without a word about the sheet.
        for (int i = 1; i < pages.Count; i++)
            if (pages[i].Home == null && pages[i].Sheet.Reading.Tags != null && pages[i].Sheet.Number == pages[i-1].Sheet.Number+1) pages[i].Home = pages[i-1].Home;
        var groups = Together(pages);
        // Pages without anything need no sheet.
        if (groups.Exists(g => g.Exists(p => !p.Empty))) groups.RemoveAll(g => g.TrueForAll(p => p.Empty));
        if (kind == PdfWorkbookSheets.Tables) return Tables(groups);
        if (kind == PdfWorkbookSheets.Document) groups = [Joined(groups)];
        var sheets = groups.ConvertAll(Laid);
        Name(sheets);
        return sheets;
    }

    static object? Home(FlowSheet sheet) => sheet.Reading.Worksheet(sheet.Pictures.Concat(sheet.Shapes).Concat(sheet.Rules.Select(r => r.Mark)).Take(500).Select(m => m.Mark));

    // Whether a page is one of a printed sheet. All of it has the same rows then.
    bool Printed(FlowSheet sheet) => Sheeted || Home(sheet) != null;

    /// <summary>Whether Excel has made the document, so that everything has the room that Excel gives it.</summary>
    internal bool Exact => Document.Creator.Contains("Excel",StringComparison.Ordinal) || Document.Producer.Contains("Excel",StringComparison.Ordinal);

    /// <summary>Whether a program for sheets has made the document.</summary>
    bool Sheeted => sheeted ??= Document.Creator is var creator && (creator.Contains("Excel",StringComparison.Ordinal) || creator == "Calc") || Document.Title.StartsWith("Microsoft Excel - ",StringComparison.Ordinal) || Clipped();
    bool? sheeted;

    // Only such programs cut off each text at the edges of a place of its own.
    bool Clipped()
    {
        int all = 0, own = 0;
        foreach (var sheet in Sheets)
            foreach (var text in sheet.Texts)
            {
                if (text.Source.Lines[0].Letters.Find(l => !l.Blank)?.Mark.Look is not { } look) continue;
                all++;
                if (look.Clip.R-look.Clip.X < .5*sheet.Width && look.Clip.T-look.Clip.Y < .2*sheet.Height) own++;
            }
        return own > 7 && own > .6*all;
    }

    // Such programs name their sheets in the bookmarks. The pages behind one belong to the same sheet, up to the next one.
    object? Marked(int page)
    {
        if (!Sheeted) return null;
        marked ??= Tops() is var tops && tops.Select(b => b.Page).Distinct().Count() == tops.Length ? tops : [];
        return Array.FindLast(marked,b => b.Page <= page);
    }

    PdfBookmark[]? marked;

    // The bookmarks without another one above them, in the order of their pages.
    PdfBookmark[] Tops() => [.. Document.Bookmarks.Where(b => b.Level == 0 && b.Page != null).OrderBy(b => b.Page)];

    // A sheet has the name that a bookmark gives to its pages, or else their numbers.
    void Name(List<CellSheet> sheets)
    {
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var tops = Tops();
        foreach (var sheet in sheets)
        {
            int[] pages = [.. sheet.Pages.Select(p => p.Sheet.Number)];
            var own = Array.FindAll(tops,b => pages.Contains(b.Page!.Value));
            if (own.Length == 0 && Sheeted && sheet.Pages[0].Home is PdfBookmark home) own = [home];
            string name = own.Length == 1 ? Sound(own[0].Title) : "";
            if (name.Length == 0) name = pages.Length == 1 ? $"Page {pages[0]}" : Enumerable.Range(1,pages.Length-1).All(i => pages[i] == pages[i-1]+1) ? $"Pages {pages[0]}-{pages[^1]}" : $"Pages {pages[0]}, ...";
            sheet.Name = name;
            for (int i = 2; !taken.Add(sheet.Name); i++) sheet.Name = $" ({i})" is var end && name.Length+end.Length > 31 ? name[..(31-end.Length)]+end : name+end;
        }

        // Excel takes no name with some signs, none with more than 31 of them, and none with an apostrophe at one of its ends.
        static string Sound(string title)
        {
            string said = string.Join(' ',string.Concat(title.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? ' ' : c)).Split(' ',StringSplitOptions.RemoveEmptyEntries)).Trim('\'',' ');
            if (said.Length > 31) said = said[..(char.IsHighSurrogate(said[30]) ? 30 : 31)].Trim('\'',' ');
            return said.Equals("History",StringComparison.OrdinalIgnoreCase) ? said+" 1" : said;
        }
    }

    // Pages that show parts of the same sheet, and those over which a table goes on.
    List<List<CellPage>> Together(List<CellPage> pages)
    {
        var result = new List<List<CellPage>>();
        foreach (var page in pages)
            if (result.Count != 0 && Next(result[^1],page) is var (down,over))
            {
                (page.Down,page.Over,page.Follows) = (down,over,true);
                result[^1].Add(page);
            }
            else result.Add([page]);
        return result;
    }

    // Where a page lies among those before it. Pages beside each other have the same rows, and pages below each other have the same columns.
    (int Down,int Over)? Next(List<CellPage> group,CellPage page)
    {
        var last = group[^1];
        bool known = page.Home != null && page.Home.Equals(last.Home);
        if (!known)
        {
            if (page.Home != null || last.Home != null || page.Sheet.Number != last.Sheet.Number+1) return null;
            // The document can say itself that it is the same table.
            var tables = last.Strips.SelectMany(s => s.Pieces).Select(TableOf).Where(t => t != null).ToHashSet();
            if (tables.Count != 0 && page.Strips.Exists(s => s.Pieces.Exists(p => tables.Contains(TableOf(p))))) return (last.Down+1,last.Over);
            if (Math.Abs(page.Sheet.Width-last.Sheet.Width) > 1 || Math.Abs(page.Sheet.Height-last.Sheet.Height) > 1 || margins[page.Sheet].Key != margins[last.Sheet].Key) return null;
            if (Continues(last,page)) return (last.Down+1,last.Over);
            if (!Printed(page.Sheet) || page.Strips.Count != 1 || last.Strips.Count != 1) return null;
        }
        // Pages follow each other from the top to the bottom first.
        if (page.Empty) return (last.Down+1,last.Over);
        int rows = group.Max(p => p.Down)+1, columns = group.Max(p => p.Over)+1;
        // The pages beside begin with that at the top, unless it is empty and was left out.
        int top = Enumerable.Range(0,rows).Where(r => group.Exists(p => p.Down == r && Level(p,page) > .6)).FirstOrDefault();
        List<(int Down,int Over)> places = [(last.Down+1,last.Over),(top,columns),(rows,0)];
        var box = page.Box;
        double margin = group.Append(page).Min(p => p.Box.X), high = group.Append(page).Min(p => p.Box.Y);
        // The first column goes to where the next one begins, or to a line.
        CellPiece[] pieces = [.. page.Strips.SelectMany(s => s.Pieces)];
        double begins = pieces.Select(p => p.Box.X).DefaultIfEmpty(box.X).Min(), ends = pieces.Where(p => p.Box.X < begins+20).Select(p => p.Box.R).DefaultIfEmpty(box.X).Max();
        double wide = Math.Max(50,pieces.Select(p => p.Box.X).Concat(page.Strips.SelectMany(s => s.Rules).Where(r => !r.Across).Select(r => r.At)).Where(x => x > ends-1).DefaultIfEmpty(ends).Min()-box.X);
        (int,int)? best = null;
        double most = known ? double.MinValue : .8;
        foreach (var (down,over) in places)
        {
            if (group.Exists(p => p.Down == down && p.Over == over)) continue;
            double sum = 0;
            int count = 0;
            // Pages full of rows of the same height always have them at the same places, which tells nothing.
            if (group.FindAll(p => p.Down == down && !p.Empty) is { Count:>0 } beside) (sum,count) = (sum+(beside.Exists(p => Below(p) <= 0) && Even(page) ? .4 : beside.Max(p => known ? Level(p,page) : Math.Max(Level(p,page),Shared(Lines(p),Lines(page),.35)))),count+1);
            if (group.FindAll(p => p.Over == over && !p.Empty) is { Count:>0 } above) (sum,count) = (sum+.4+.6*above.Max(p => Upright(p,page)),count+1);
            if (count == 0) continue;
            double score = sum/count+(down < rows && over < columns ? .2 : 0);
            // The same words with other numbers in the same columns are further rows of the same kind.
            if (down > 0 && group.Exists(p => p.Down == down-1 && p.Over == over && Kindred(p,page))) score += .6;
            // So are those below rows that it has again, as long tables repeat their titles on each page. What stands beside others has titles of its own.
            if (down > 0 && group.Exists(p => p.Over == over && Headed(p,page))) score += .6;
            else if (group.Exists(p => p.Down == down && Headed(p,page))) score -= .6;
            // Lines or colors that end at the same height.
            if (page.Strips.Exists(s => s.Rules.Count+s.Surfaces.Count != 0) && group.Exists(p => p.Down == down && p.Box is var other && Math.Abs(other.Y-box.Y)+Math.Abs(other.T-box.T) < 1)) score += .3;
            // Nothing goes on elsewhere as long as there is room.
            if (over > 0 && group.Find(p => p.Down == down && p.Over == over-1) is { } left && left.Sheet.Width-margin-2-wide-left.Box.R is > 0 and var free) score -= Math.Min(1,.3+2*free/left.Sheet.Width);
            if (down > 0 && group.Find(p => p.Down == down-1 && p.Over == over) is { } upper && Below(upper) is > 0 and var room) score -= Math.Min(1,.3+2*room/upper.Sheet.Height);
            // What stands on both pages is no other part of the sheet.
            if (!known && over > 0 && group.Exists(p => p.Down == down && Again(p,page) > .3)) score--;
            if (score > most+1e-6) (best,most) = ((down,over),score);
        }
        return best;

        double Below(CellPage above) => Free(above,page,high);
    }

    static Dict? TableOf(CellPiece piece) => piece.First.Sheet.Reading.TableOf(piece.First.Source.Lines[0]);

    // With which rows a table begins that goes on on a page: those the page above it had again, those of the table that the document names, or those within the last lines on the page above.
    static IEnumerable<List<List<CellPiece>>> Heads(CellPage above,CellStrip strip,Dictionary<Dict,List<List<CellPiece>>> known)
    {
        if (above.Again is { } again) yield return again;
        if (strip.Pieces.MinBy(p => p.Box.Y) is { } first && TableOf(first) is { } table && known.TryGetValue(table,out var own)) yield return own;
        var last = above.Strips[^1];
        if (last.Frames.Where(f => f.IsGrid).MaxBy(f => f.Bottom) is { } frame)
        {
            var room = new FlowRoom(frame.Left,frame.Top,frame.Right,frame.Bottom);
            yield return Levels(last).FindAll(r => r.Exists(p => room.Holds(p.Box)));
        }
    }

    // 14.8.4.8.3. A row for which a page was too short goes on on the next one. The document can say that it is the same.
    static void Rejoin(CellStrip upper,CellPage page)
    {
        var lower = page.Strips[0];
        if (upper.Pieces.MaxBy(p => p.Box.T) is not { } last || Around(last,"TR") is not { } row) return;
        var rest = lower.Pieces.FindAll(p => Around(p,"TR") == row);
        if (rest.Count == 0) return;
        double top = rest.Min(p => p.Room?.Top ?? p.Box.Y), cut = rest.Max(p => p.Room?.Bottom ?? p.Box.T+.3*p.Size);
        var homes = rest.ConvertAll(p => upper.Pieces.Find(o => Around(o,"TD") is { } cell && cell == Around(p,"TD") || Around(o,"TH") is { } title && title == Around(p,"TH")));
        // A cell that was empty until then has its place between the same lines.
        if (lower.Pieces.Exists(p => !rest.Contains(p) && p.Box.Y < cut-1) || homes.Contains(null) && (last.Room == null || rest.Exists(p => p.Room == null))) return;
        foreach (var (piece,home) in rest.Zip(homes))
        {
            var there = home;
            if (there == null)
            {
                var room = piece.Room!.Value with { Top = last.Room!.Value.Top, Bottom = last.Room.Value.Bottom };
                upper.Pieces.Add(there = new() { Room = room, Box = (piece.Box.X,room.Top+1,piece.Box.R,room.Bottom-1), Alignment = piece.Alignment });
                there.Texts.AddRange(piece.Texts);
                continue;
            }
            // A paragraph goes on in the middle of a sentence.
            bool same = (there.Rest.Count == 0 ? there.Last : there.Rest[^1].Text).Source.Element is { } own && own == piece.First.Source.Element;
            there.Rest.AddRange(piece.Texts.Select((t,i) => i == 0 ? t with { On = same } : t));
        }
        upper.More += cut-top;
        lower.Pieces.RemoveAll(rest.Contains);
        lower.Rules.RemoveAll(r => r.Across ? r.At < cut-1 : r.To < cut+1);
        lower.Surfaces.RemoveAll(s => s.Box.T < cut+1);
        if (lower.Pieces.Count+lower.Figures.Count+lower.Surfaces.Count == 0 && lower.Rules.TrueForAll(r => r.Across)) page.Strips.RemoveAt(0);
        page.Top = cut;

        static Dict? Around(CellPiece piece,string role) => piece.First.Source.Lines[0].Letters.Find(l => !l.Blank) is { } letter ? piece.First.Sheet.Reading.Around(letter.Mark,role) : null;
    }

    // How much room a page has left for the first row of the next one. The margin at the bottom is hardly larger than that at the top, or it has a footer.
    double Free(CellPage above,CellPage below,double top)
    {
        double end = above.Box.T, last = running[above.Sheet].Where(t => t.Box.Y > end).Select(t => t.Box.Y-t.Look.Size).DefaultIfEmpty(double.MaxValue).Min(), next = 15;
        if (below.Strips.SelectMany(s => s.Pieces).MinBy(p => p.Box.Y) is { } first)
            next = below.Strips.SelectMany(s => s.Pieces).Where(p => p.Box.Y < first.Box.Y+.5*first.Size).Max(p => p.Room is { } room ? room.Bottom-room.Top : p.Box.T-p.Box.Y+.68*p.Size);
        return Math.Min(last,above.Sheet.Height-Math.Max(77,Math.Min(top,.2*above.Sheet.Height)+2))-end-next;
    }

    // Whether the lines of two pages are at the same heights.
    static double Level(CellPage a,CellPage b) => Both(Shared(Lines(a),Lines(b),.35),Edges(a,true),Edges(b,true));

    // Where the lines and the colors of a table end tells as much as its texts do.
    static double Both(double said,double[] a,double[] b) => a.Length < 3 || b.Length < 3 ? said : said == 0 ? Shared(a,b,.6) : (said+Shared(a,b,.6))/2;

    static double[] Edges(CellPage page,bool across) =>
        [.. page.Strips.SelectMany(s => s.Rules.Where(r => r.Across == across).Select(r => r.At).Concat(s.Surfaces.SelectMany(f => across ? new[] { f.Box.Y,f.Box.T } : [f.Box.X,f.Box.R]))).Order()];

    static double[] Lines(CellPage page) => [.. page.Strips.SelectMany(s => s.Pieces).Where(p => p.First.Flat).SelectMany(p => p.Texts).Select(t => t.Text.First).Order()];

    // Whether all rows have the same height.
    static bool Even(CellPage page)
    {
        double[] steps = [.. Lines(page) is var lines ? lines.Skip(1).Select((l,i) => l-lines[i]).Where(s => s > 1) : []];
        if (steps.Length == 0) return true;
        double least = steps.Min();
        return steps.Count(s => Math.Abs(s/least-Math.Round(s/least)) < .04) > .9*steps.Length;
    }

    // Whether what two pages have begins at the same places, ends there or has its middle there.
    static double Upright(CellPage a,CellPage b)
    {
        CellPiece[] one = [.. a.Strips.SelectMany(s => s.Pieces)], other = [.. b.Strips.SelectMany(s => s.Pieces)];
        return Both(one.Length == 0 || other.Length == 0 ? 0 : .3*Share(one,other)+.7*Share(other,one),Edges(a,false),Edges(b,false));
    }

    // Whether a page begins with a row that another one has at the same place.
    static bool Headed(CellPage a,CellPage b)
    {
        if (a.Strips.Count == 0 || b.Strips.Count == 0 || Levels(b.Strips[0]) is not [{ Count:>1 } first,..] || !first.Exists(p => p.Said.Any(char.IsLetter))) return false;
        var rows = Levels(a.Strips[0]);
        return Enumerable.Range(0,Math.Min(12,rows.Count)).Any(i => Math.Abs(rows[i][0].Foot-first[0].Foot) < .5 && Equal(rows[i],first) && !(i+1 < rows.Count && Equal(rows[i+1],first)));
    }

    // Whether two rows have the same texts at the same places.
    static bool Equal(List<CellPiece> a,List<CellPiece> b)
    {
        if (a.Count != b.Count) return false;
        for (int i = 0; i < a.Count; i++)
            if (Math.Abs(a[i].Box.X-b[i].Box.X) > 1 || !Alike(a[i],b[i])) return false;
        return true;
    }

    static bool Kindred(CellPage a,CellPage b)
    {
        var known = a.Strips.SelectMany(s => s.Pieces).Select(p => (Math.Round(p.Box.X),Masked(p.Said))).ToHashSet();
        var said = b.Strips.SelectMany(s => s.Pieces).Select(p => (Place:Math.Round(p.Box.X),Text:Masked(p.Said))).Where(p => p.Text.Count(char.IsLetter) > 2 && p.Text.Contains('#')).ToArray();
        return said.Length > 2 && said.Count(p => known.Contains(p) || known.Contains((p.Place-1,p.Text)) || known.Contains((p.Place+1,p.Text))) > .5*said.Length;

        static string Masked(string text) => string.Concat(text.Where((c,i) => !char.IsDigit(c) || i == 0 || !char.IsDigit(text[i-1])).Select(c => char.IsDigit(c) ? '#' : c));
    }

    // How many have others at the same place.
    static double Share(CellPiece[] own,CellPiece[] others)
    {
        double[] lefts = [.. others.Select(p => p.Box.X).Order()], rights = [.. others.Select(p => p.Box.R).Order()], middles = [.. others.Select(p => (p.Box.X+p.Box.R)/2).Order()];
        int same = own.Count(p => Has(lefts,p.Box.X,.6) || Has(rights,p.Box.R,.6) || Has(middles,(p.Box.X+p.Box.R)/2,.6));
        return (same+.5)/(own.Length+1.5);
    }

    static double Shared(double[] one,double[] other,double near)
    {
        if (one.Length == 0 || other.Length == 0) return 0;
        one = Apart(one,near);
        other = Apart(other,near);
        int same = one.Count(p => Has(other,p,near));
        return (same+.5)/(Math.Min(one.Length,other.Length)+1.5);

        static double[] Apart(double[] places,double near) => [.. places.Where((p,i) => i == 0 || p-places[i-1] > near)];
    }

    static bool Has(double[] places,double at,double near)
    {
        int index = Array.BinarySearch(places,at-near);
        if (index < 0) index = ~index;
        return index < places.Length && places[index] <= at+near;
    }

    // How much of a page stands on another one as well, at the same place.
    static double Again(CellPage a,CellPage b)
    {
        CellPiece[] one = [.. a.Strips.SelectMany(s => s.Pieces)], other = [.. b.Strips.SelectMany(s => s.Pieces)];
        return other.Length == 0 ? 0 : (double)other.Count(p => Array.Exists(one,o => Twin(o,p)))/other.Length;
    }

    static bool Twin(CellPiece a,CellPiece b) => Math.Abs(a.Box.X-b.Box.X) < 1 && Math.Abs(a.First.First-b.First.First) < .5 && Alike(a,b);
    static bool Alike(CellPiece a,CellPiece b) => a.Said == b.Said && Math.Abs(a.Size-b.Size) < .1 && a.First.Look.Bold == b.First.Look.Bold && a.First.Look.Font == b.First.Look.Font;

    // What stands in the rows of a part, from the top.
    static List<List<CellPiece>> Levels(CellStrip strip)
    {
        var result = new List<List<CellPiece>>();
        foreach (var piece in strip.Pieces.OrderBy(p => p.Foot).ThenBy(p => p.Box.X))
            if (result.Count != 0 && piece.Foot-result[^1][0].Foot < .3*piece.Size) result[^1].Add(piece);
            else result.Add([piece]);
        foreach (var row in result) row.Sort(static (a,b) => a.Box.X.CompareTo(b.Box.X));
        return result;
    }

    // Whether the table at the end of a page goes on at the beginning of the next one.
    bool Continues(CellPage above,CellPage below)
    {
        if (above.Strips.Count == 0 || below.Strips.Count == 0 || Free(above,below,Math.Min(above.Box.Y,below.Box.Y)) > 0 || below.Box.Y > .3*below.Sheet.Height) return false;
        var (a,b) = (above.Strips[^1],below.Strips[0]);
        double end = above.Box.T, begin = below.Box.Y;
        // Its columns have lines between them.
        double[] walls = [.. Walls(a.Rules.Where(r => r.To > end-30))], others = [.. Walls(b.Rules.Where(r => r.From < begin+30))];
        if (walls.Length > 2 || others.Length > 2) return walls.Count(w => Has(others,w,1.2)) >= .7*Math.Max(walls.Length,others.Length);
        CellPiece[] tail = [.. Table(Levels(a).AsEnumerable().Reverse()).SelectMany(r => r)], head = [.. Table(Levels(b)).SelectMany(r => r)];
        return tail.Length > 3 && head.Length > 1 && Share(head,tail) > (head.Length < 6 ? .55 : .75) && Share(tail,head) > (head.Length < 6 ? .3 : .55) &&
            head.Select(p => Math.Round(p.Box.X/6)).Distinct().Count() > 1;

        static IEnumerable<double> Walls(IEnumerable<FlowRule> rules)
        {
            double last = double.MinValue;
            foreach (double at in rules.Where(r => !r.Across).Select(r => r.At).Order())
            {
                if (at-last > 2) yield return at;
                last = at;
            }
        }

        // Rows with several texts. One of them can have a single one.
        static IEnumerable<List<CellPiece>> Table(IEnumerable<List<CellPiece>> rows)
        {
            int count = 0, single = 0;
            foreach (var row in rows)
            {
                if (++count > 15 || row.Count == 1 && (count == 1 || ++single > 1)) yield break;
                if (row.Count > 1) single = 0;
                yield return row;
            }
        }
    }

    // All sheets and all pages below each other. Each page keeps the place that it has among those of its own sheet.
    static List<CellPage> Joined(List<List<CellPage>> groups)
    {
        int down = 0;
        foreach (var group in groups)
        {
            int next = down+group.Max(p => p.Down)+1;
            foreach (var page in group) (page.Down,page.From) = (page.Down+down,down);
            down = next;
        }
        return [.. groups.SelectMany(g => g)];
    }

    CellSheet Laid(List<CellPage> pages)
    {
        var sheet = Stacked(pages);
        LayColumns(sheet);
        Fill(sheet);
        Mirror(sheet);
        return sheet;
    }

    // What pages have, one below the other or beside each other, and the rows of that.
    CellSheet Stacked(List<CellPage> pages)
    {
        var sheet = new CellSheet { Backwards = FromRight(pages) };
        sheet.Pages.AddRange(pages);
        sheet.Scale = Shrunk(pages);
        if (Printed(pages[0].Sheet)) sheet.Fresh = Fresh(sheet);
        Attach(sheet);
        var starts = pages.ToDictionary(p => p,Begin);
        // The rows of a sheet are at most 409 points high, and print a little lower than that.
        double most = 330*sheet.Scale, begin = double.MaxValue;
        // Each page of a sheet can stand in the middle of its paper, however wide it is.
        sheet.Middle = pages.Count > 1 && pages.TrueForAll(p => p.Empty || p.Box is var box && Math.Abs((box.X+box.R)/2-p.Sheet.Width/2) < 2) && pages.FindAll(p => !p.Empty).ConvertAll(p => p.Box.X) is var begun && begun.Max()-begun.Min() > 5;
        // The first rows of the tables that the document names.
        var heads = new Dictionary<Dict,List<List<CellPiece>>>(ReferenceEqualityComparer.Instance);
        // Each printed sheet begins with its first row and its first column, while the pages of a text all have the same margins.
        CellPage[][] parts = [.. pages.GroupBy(p => p.From).Select(g => g.ToArray())], texts = Array.FindAll(parts,p => !Printed(p[0].Sheet));
        foreach (var part in parts)
        {
            var kin = parts.Length > 1 && texts.Contains(part) ? texts.SelectMany(t => t).ToArray() : part;
            double left = kin.Select(p => p.Box).Where(b => b.X < b.R).Select(b => b.X).DefaultIfEmpty(0).Min(), top = kin.Select(p => starts[p]).Where(y => y < double.MaxValue).DefaultIfEmpty(0).Min();
            foreach (var page in part)
            {
                (page.Left,page.Top) = (sheet.Middle ? part.Where(p => p.Over == page.Over && !p.Empty).Select(p => p.Box.X).DefaultIfEmpty(left).Min() : left,top);
                if (page.Strips.Count == 0) continue;
                var above = page.Follows ? Array.FindLast(part,p => p.Down < page.Down && p.Over == page.Over && p.Strips.Count != 0) : null;
                if (page.Follows && Array.Find(part,p => p.Down == page.From && p.Over == page.Over && p != page && p.Strips.Count != 0) is { } upper)
                    Titles(sheet,upper.Strips,page,above == null ? [] : Heads(above,page.Strips[0],heads),Array.Find(part,p => p.Down == page.Down && p.Over < page.Over && p.Top > top+1)?.Top);
                if (above != null) Rejoin(above.Strips[^1],page);
                // Notes can stand below a table that goes on.
                if (page.Strips.Count != 0 && page.Strips[^1].Pieces.OrderByDescending(p => p.Box.T).Take(30).Select(TableOf).FirstOrDefault(t => t != null) is { } table && !heads.ContainsKey(table))
                    heads[table] = Levels(page.Strips[^1]).FindAll(r => r.Exists(p => TableOf(p) == table));
                if (page.Strips.Count == 0) continue;
                if (page.Over > 0 && Array.Find(part,p => p.Down == page.Down && p.Over == 0) is { Strips.Count:1 } first && page.Strips.Count == 1) Aside(sheet,first.Strips[0],page);
                page.Wide = page.Box is var box && box.X < box.R ? box.R-page.Left : 0;
                for (int over = page.Over-1; over >= 0; over--)
                    if (Array.Find(part,p => p.Down == page.Down && p.Over == over) is { } before) Overflow(before,page);
            }
            begin = Math.Min(begin,part.Where(p => p.Over == 0 && p.Strips.Count != 0).Select(p => p.Left).DefaultIfEmpty(left).Min());
            // Excel repeats rows only behind the page where they stand, but then on all of them.
            if (sheet.Titles.Count == 0 && Array.Find(part,p => p.Again != null)?.Again is { } again && Array.Find(part,p => p.Strips.Exists(s => s.Pieces.Contains(again[0][0]))) is { } home &&
                Array.TrueForAll(part,p => p.Down <= home.Down || p.Again?[0][0] == again[0][0])) sheet.Titles.AddRange(again.SelectMany(r => r));
        }
        // Rows can only be repeated on all pages below them.
        if (parts.Length > 1)
        {
            sheet.Titles.Clear();
            sheet.Sides.Clear();
        }
        // Where the columns of pages beside each other begin.
        foreach (var part in parts)
        {
            var begins = new double[part.Max(p => p.Over)+1];
            begins[0] = begin;
            for (int i = 1; i < begins.Length; i++)
                begins[i] = sheet.Backwards ? begins[i-1]-part.Where(p => p.Over == i).Select(p => p.Wide).DefaultIfEmpty(0).Max() : begins[i-1]+part.Where(p => p.Over == i-1).Select(p => p.Wide).DefaultIfEmpty(0).Max();
            foreach (var page in part) page.At = begins[page.Over];
            sheet.Walls.AddRange(sheet.Backwards ? begins.SkipLast(1) : begins.Skip(1));
        }
        foreach (var level in pages.GroupBy(p => p.Down).OrderBy(g => g.Key))
        {
            token.ThrowIfCancellationRequested();
            CellPage[] own = [.. level.OrderBy(p => p.Over)];
            foreach (var page in own)
                foreach (var strip in page.Strips)
                {
                    // What stands beside other parts of the page stands below them in the sheet, and begins at the left as they do.
                    var (x,y,_,t) = Extent(strip);
                    strip.Shift = (page.Strips.TakeWhile(s => s != strip).Any(s => Extent(s) is var other && other.R < x+2 && other.Y < t && other.T > y) ? x : page.Left)-page.At;
                    foreach (var piece in strip.Pieces) piece.Shift = strip.Shift;
                    if (pages.Count > 1 && strip == page.Strips[0]) strip.Top = page.Top;
                }
            var strips = own.SelectMany(p => p.Strips).ToList();
            bool same = own.Length > 1 && own.All(p => p.Strips.Count < 2) && strips.Count > 1;
            if (same) LayRows(strips,most,sheet.Fresh.High);
            foreach (var strip in strips)
            {
                if (!same) LayRows([strip],most,sheet.Fresh.High);
                else if (strip != strips[0]) strip.Beside = strips[0];
                sheet.Strips.Add(strip);
            }
        }
        return sheet;

        static (double X,double Y,double R,double T) Extent(CellStrip strip) => strip.Pieces.Select(p => p.Room is { } room ? (room.Left,room.Top,room.Right,room.Bottom) : p.Box).Concat(strip.Figures.Select(f => f.Box))
            .Concat(strip.Surfaces.Select(s => s.Box)).Aggregate(ContentTrace.Nothing,ContentTrace.Union);

        // Where the first row of a page begins.
        static double Begin(CellPage page) => page.Strips.SelectMany(s => s.Pieces.Select(p => (p.Room ?? p.Cut) is { } room ? room.Top : High(p).Top).Concat(s.Rules.Select(r => r.Across ? r.At : r.From)).Concat(s.Surfaces.Select(f => f.Box.Y))
            .Concat(s.Figures.Select(f => f.Box.Y))).DefaultIfEmpty(double.MaxValue).Min();
    }

    // Rows that a page has again from the first one, as long tables repeat their titles. They are needed only once.
    /// <param name="end">Where they end on a page beside it.</param>
    static void Titles(CellSheet sheet,List<CellStrip> first,CellPage page,IEnumerable<List<List<CellPiece>>> heads,double? end)
    {
        var strip = page.Strips[0];
        if (end is double there && strip.Pieces.FindAll(p => p.Box.T < there+1) is { Count:>0 } again && again.TrueForAll(p => first.Exists(s => s.Pieces.Exists(o => Twin(o,p)))))
        {
            Leave(again,there);
            return;
        }
        var rows = Levels(strip);
        foreach (var other in first)
        {
            var known = Levels(other);
            for (int at = 0; at < Math.Min(known.Count,12); at++)
            {
                int same = 0;
                while (same < rows.Count && at+same < known.Count && Equal(known[at+same],rows[same])) same++;
                // What is the same everywhere is no title.
                if (same is 0 or > 12 || same >= .6*rows.Count || at+same < known.Count && Equal(known[at+same],known[at+same-1])) continue;
                var texts = rows.Take(same).SelectMany(r => r).ToArray();
                if (texts.Select(t => t.Said).Distinct().Count() < .6*texts.Length && !(at+same < known.Count && Framed(other,known[at],known[at+same-1]) is > 2 and var lines && Framed(strip,rows[0],rows[same-1]) == lines)) continue;
                // A row of numbers that is there twice is no title, unless it looks like one.
                if (texts.Count(t => t.Said.Any(char.IsLetter)) < 2 && !(texts.Length > 1 && at+same < known.Count && Stands(known[at+same-1]) != Stands(known[at+same]))) continue;
                if (texts.Any(t => t.Said.Any(char.IsDigit) && !t.Said.Any(char.IsLetter)) && !(at+same < known.Count && Stands(known[at+same-1]) != Stands(known[at+same]))) continue;
                Leave(texts,End(same));
                foreach (var row in known.GetRange(at,same))
                    foreach (var piece in row)
                        if (!sheet.Titles.Contains(piece)) sheet.Titles.Add(piece);
                return;
            }
        }
        // A table can begin farther down.
        foreach (var known in heads)
        {
            int same = 0;
            while (same < rows.Count && same < known.Count && Equal(known[same],rows[same])) same++;
            if (same is 0 or > 12 || same >= .6*rows.Count || same == known.Count && page.Again == null && known.Count > 1 && Equal(known[0],known[^1])) continue;
            var texts = rows.Take(same).SelectMany(r => r).ToArray();
            if (texts.Select(t => t.Said).Distinct().Count() < .6*texts.Length || texts.Count(t => t.Said.Any(char.IsLetter)) < .5*texts.Length) continue;
            Leave(texts,End(same));
            page.Again = known.GetRange(0,same);
            return;
        }

        // A line between them and what follows is where they end.
        double End(int same)
        {
            double last = rows[same-1].Max(p => p.Box.T), next = same < rows.Count ? rows[same].Min(p => p.Box.Y) : last+rows[same-1][0].Size;
            return strip.Rules.Where(r => r.Across && r.At > last-1 && r.At < next+1).Select(r => r.At).DefaultIfEmpty(Math.Min(next,(last+next)/2+2)).Max();
        }

        void Leave(ICollection<CellPiece> texts,double cut)
        {
            strip.Pieces.RemoveAll(texts.Contains);
            strip.Rules.RemoveAll(r => r.Across ? r.At < cut+1 : r.To < cut+1);
            strip.Surfaces.RemoveAll(s => s.Box.T < cut+1);
            strip.Figures.RemoveAll(f => (f.Box.Y+f.Box.T)/2 < cut && first.Exists(s => s.Figures.Exists(o => Math.Abs(o.Box.X-f.Box.X) < 2 && Resembles(o,f))));
            page.Top = cut;
        }

        static (bool,uint) Stands(List<CellPiece> row) => (row[0].First.Look.Bold,row[0].First.Look.Color);
        // How many lines stand between the texts of these rows.
        static int Framed(CellStrip strip,List<CellPiece> first,List<CellPiece> last) => strip.Rules.Count(r => !r.Across && r.From < first.Max(p => p.Box.Y)+1 && r.To > last.Min(p => p.Box.T)-1);
    }

    // Columns that a page has again from the one at the left edge of the sheet.
    static void Aside(CellSheet sheet,CellStrip first,CellPage page)
    {
        var strip = page.Strips[0];
        var twins = strip.Pieces.FindAll(p => first.Pieces.Exists(o => Twin(o,p)));
        double limit = strip.Pieces.Where(p => !twins.Contains(p)).Select(p => p.Box.X).DefaultIfEmpty(double.MaxValue).Min();
        twins.RemoveAll(p => p.Box.R > limit+1);
        if (twins.Count == strip.Pieces.Count || twins.Count(t => t.Said.Any(char.IsLetter)) < 3) return;
        double end = twins.Max(p => p.Box.R), next = limit;
        // The page at the left has them all.
        if (first.Pieces.Exists(p => p.Box.R < end+1 && !twins.Exists(t => Twin(p,t)) && p.Box.X < end-1)) return;
        double cut = strip.Rules.Where(r => !r.Across && r.At > end-1 && r.At < next+1).Select(r => r.At).DefaultIfEmpty(Math.Min(next,(end+next)/2+2)).Max();
        foreach (var piece in first.Pieces)
            if (twins.Exists(t => Twin(piece,t)) && !sheet.Sides.Contains(piece)) sheet.Sides.Add(piece);
        strip.Pieces.RemoveAll(twins.Contains);
        strip.Rules.RemoveAll(r => r.Across ? r.To < cut+1 : r.At < cut-1);
        strip.Surfaces.RemoveAll(s => s.Box.R < cut+1);
        strip.Figures.RemoveAll(f => (f.Box.X+f.Box.R)/2 < cut && first.Figures.Exists(o => Math.Abs(o.Box.Y-f.Box.Y) < 2 && Resembles(o,f)));
        page.Left = cut;
    }

    // Whether two pictures show the same.
    static bool Resembles(FlowFigure a,FlowFigure b) => a.Marks.Count == b.Marks.Count && Math.Abs(a.Box.R-a.Box.X-b.Box.R+b.Box.X)+Math.Abs(a.Box.T-a.Box.Y-b.Box.T+b.Box.Y) < 2 && a.Marks.Zip(b.Marks).All(p => Motif(p.First) == Motif(p.Second));

    // A text that is too long for its page goes on over the next one, and each of them has all of it.
    static void Overflow(CellPage before,CellPage page)
    {
        foreach (var strip in page.Strips)
            strip.Pieces.RemoveAll(p => p.First.Flat && p.First.Source.Lines[0].From < p.Box.X-1 && p.Box.X < page.Left+3 &&
                before.Strips.Exists(s => s.Pieces.Exists(o => Math.Abs(o.First.First-p.First.First) < .5 && Alike(o,p) && o.Box.X < o.Box.R)));
    }
}
