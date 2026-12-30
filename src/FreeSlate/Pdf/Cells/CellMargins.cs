namespace FreeSlate.Pdf;

/// <summary>A line of a header or a footer, and the numbers in it that tell which page it is or how many there are.</summary>
sealed record CellLine(FlowText Text,List<(int Start,int End,FlowNumber Kind)> Numbers)
{
    internal double Baseline => Text.First;
}

/// <summary>Finds what stands above and below the cells of printed sheets, and how large they were printed.</summary>
sealed partial class FlowDocument
{
    readonly Dictionary<FlowSheet,FlowText[]> running = [];
    // What stands at the foot of the next page once more, and is too long for a footer.
    readonly HashSet<FlowText> repeating = new(ReferenceEqualityComparer.Instance);

    // 14.8.2.2. Programs that print sheets say that what stands above and below them is no part of them.
    HashSet<FlowText> FindPrinted()
    {
        var result = new HashSet<FlowText>(ReferenceEqualityComparer.Instance);
        foreach (var sheet in Sheets)
        {
            if (Home(sheet) == null) continue;
            // What is drawn belongs to the cells or to a chart, and the texts beside it as well. Only a picture at the edge of the page can be one of a header.
            var drawn = new Dictionary<ContentTrace.Part,(double X,double Y,double R,double T)>();
            var headed = new HashSet<ContentTrace.Part>();
            foreach (var mark in Marks(sheet))
                if (Outside(mark.Mark) is { } part)
                    if (AtEdge(sheet,mark)) headed.Add(part);
                    else drawn[part] = ContentTrace.Union(drawn.GetValueOrDefault(part,ContentTrace.Nothing),mark.Box);
            var inner = new List<FlowText>();
            var outer = new List<FlowText>();
            foreach (var text in sheet.Texts)
                (text.Flat && text.Source.Lines[0].Letters.Find(l => !l.Blank) is { } letter && Outside(letter.Mark) is { } part &&
                    (!drawn.TryGetValue(part,out var box) || headed.Contains(part) && (text.Box.T < box.Y+1 || text.Box.Y > box.T-1)) ? outer : inner).Add(text);
            double top = inner.Select(t => t.Box.Y).DefaultIfEmpty(sheet.Height).Min(), bottom = inner.Select(t => t.Box.T).DefaultIfEmpty(0).Max();
            foreach (var text in outer)
                if (text.Box.T < top+1 || text.Box.Y > bottom-1 || text.Box.T < .15*sheet.Height || text.Box.Y > .85*sheet.Height)
                {
                    text.Known.Running = true;
                    result.Add(text);
                }
        }
        return result;
    }

    // The part of the page that the document says to be none of its text.
    static ContentTrace.Part? Outside(ContentTrace.Mark mark)
    {
        for (var part = mark.Within; part != null; part = part.Outer)
            if (part.Tag == "Artifact") return part;
        return null;
    }

    static bool AtEdge(FlowSheet sheet,FlowMark mark) => mark.Mark is ContentTrace.ImageMark && (mark.Box.T < .15*sheet.Height || mark.Box.Y > .85*sheet.Height);

    // A logo above or below all cells belongs to the header or the footer if other pages have it there as well, if a text of the header stands beside it, or if the
    // document says that it is no part of the sheet.
    void FindEmblems()
    {
        FindRepeated();
        foreach (var sheet in Sheets)
        {
            var cells = sheet.Texts.FindAll(t => !t.Known.Running);
            double first = cells.Select(t => t.Box.Y).Append(.3*sheet.Height).Min(), last = cells.Select(t => t.Box.T).Append(.7*sheet.Height).Max();
            var held = new HashSet<FlowMark>();
            foreach (var group in Groups(sheet,[.. sheet.Pictures.Concat(sheet.Shapes).Where(m => !m.Used).Distinct()],2))
            {
                var box = group.Select(m => m.Box).Aggregate(ContentTrace.Union);
                double middle = (box.Y+box.T)/2;
                if (middle > first && middle < last || (box.R-box.X)*(box.T-box.Y) > .2*sheet.Width*sheet.Height) continue;
                if (group.TrueForAll(repeated.ContainsKey) || sheet.Texts.Exists(t => t.Known.Running && t.Box.Y < box.T && t.Box.T > box.Y) ||
                    Home(sheet) != null && group.TrueForAll(m => AtEdge(sheet,m) && Outside(m.Mark) != null)) held.UnionWith(group);
            }
            foreach (var mark in Marks(sheet))
                if (!held.Contains(mark)) repeated.Remove(mark);
            foreach (var mark in held) repeated.TryAdd(mark,Sign(mark));
        }
    }

    /// <summary>The pictures above the cells of a page or below them, which are none of a sheet.</summary>
    internal List<FlowFigure> Emblems(FlowSheet sheet,bool above) => [.. (above ? margins[sheet].Above : margins[sheet].Below).Items.SelectMany(i => i.Figures).Where(f => f.Marks.Count != 0)];

    // A table can have the same titles on each page. What looks like a header is a row of it if the lines of the table go around it, if it is as close to the next row
    // as these are to each other, or if there is a text above most of its columns.
    static void FreeRows(FlowSheet sheet)
    {
        var rows = new List<List<FlowText>>();
        foreach (var text in sheet.Texts.Where(t => t.Flat).OrderBy(t => t.First))
            if (rows.Count != 0 && text.First-rows[^1][0].First < .3*text.Look.Size) rows[^1].Add(text);
            else rows.Add([text]);
        foreach (bool top in new[] { true,false })
        {
            // From the first row of the table outwards.
            var order = top ? rows : [.. rows.AsEnumerable().Reverse()];
            for (int i = order.FindIndex(r => r.Exists(t => !t.Known.Running))-1; i >= 0 && Belongs(order[i],order.GetRange(i+1,Math.Min(6,order.Count-i-1)),i == 0 ? double.MaxValue : top ? order[i].Min(t => t.First)-order[i-1].Max(t => t.Last) : order[i-1].Min(t => t.First)-order[i].Max(t => t.Last)); i--)
                foreach (var text in order[i]) text.Known.Running = false;

            // What is closer to the next line of the header than to the table belongs to that, and so does what goes on over several columns.
            bool Belongs(List<FlowText> row,List<List<FlowText>> table,double outer)
            {
                if (table[0].Count < 2) return false;
                double way = top ? table[0].Min(t => t.First)-row.Max(t => t.Last) : row.Min(t => t.First)-table[0].Max(t => t.Last);
                double[] walls = [.. sheet.Rules.Where(r => !r.Across && r.From < Math.Max(row.Max(t => t.Last),table[0].Max(t => t.Last))-2 && r.To > Math.Min(row.Min(t => t.First),table[0].Min(t => t.First))+2 && Reaches(r)).Select(r => r.At)];
                if (row.TrueForAll(t => Array.Exists(walls,w => w < t.Box.X+1) && Array.Exists(walls,w => w > t.Box.R-1))) return true;
                double[] steps = [.. table.Skip(1).Select((r,k) => Math.Abs(r[0].First-table[k][0].First)).Order()];
                if (steps.Length != 0 && way > 0 && way < 1.1*steps[steps.Length/2] && way < 1.1*outer && !row.Exists(t => table[0].Count(o => o.Box.X < t.Box.R && o.Box.R > t.Box.X) > 1)) return true;
                return row.Count > 2 && way < 45 && row.Count(t => table.Exists(r => r.Exists(o => Math.Abs(o.Box.X-t.Box.X) < 1 || Math.Abs(o.Box.R-t.Box.R) < 1 || Math.Abs(o.Box.X+o.Box.R-t.Box.X-t.Box.R) < 2))) > .7*row.Count;

                bool Reaches(FlowRule rule) => (top ? rule.From < row.Min(t => t.First) : rule.To > row.Max(t => t.Last)-.5*row[0].Look.Size) && (top ? rule.To > table[0].Min(t => t.First)-.5*table[0][0].Look.Size : rule.From < table[0].Max(t => t.Last));
            }
        }
    }

    // What is too long for a header of a sheet stays in its cells. There it can become a title of all pages. What stands at their foot is only there once, on the last one.
    void FreeLong(int index)
    {
        foreach (bool above in new[] { true,false })
        {
            var texts = Texts(Sheets[index]);
            if (!texts.Exists(t => !t.Flat) && texts.Sum(t => t.Text.Length+4) <= 230) continue;
            if (!above && index+1 < Sheets.Count && Texts(Sheets[index+1]).Select(t => t.Known.Key).Order().SequenceEqual(texts.Select(t => t.Known.Key).Order())) repeating.UnionWith(texts);
            else
                foreach (var text in texts) text.Known.Running = false;

            List<FlowText> Texts(FlowSheet sheet) => sheet.Texts.FindAll(t => t.Known.Running && (t.Box.Y+t.Box.T)/2 < sheet.Height/2 == above);
        }
    }

    /// <summary>The lines above the cells of a page or below them, from the top and from the left.</summary>
    internal List<CellLine> Running(FlowSheet sheet,bool above)
    {
        var result = new List<CellLine>();
        foreach (var text in running.GetValueOrDefault(sheet) ?? [])
        {
            if ((text.Box.Y+text.Box.T)/2 < sheet.Height/2 != above || repeating.Contains(text)) continue;
            var numbers = new Queue<(string Said,FlowNumber Kind)>(text.Numbers.Select(n => (text.Text[n.Start..n.End],n.Kind)));
            foreach (var line in text.Rows == 1 ? [text] : Cut(text,[.. Enumerable.Range(1,text.Rows-1)]))
            {
                var own = new List<(int,int,FlowNumber)>();
                int at = 0;
                while (numbers.TryPeek(out var next) && line.Text.IndexOf(next.Said,at,StringComparison.Ordinal) is >= 0 and var from)
                {
                    own.Add((from,at = from+next.Said.Length,next.Kind));
                    numbers.Dequeue();
                }
                result.Add(new(line,own));
            }
        }
        result.Sort(static (a,b) => Math.Abs(a.Baseline-b.Baseline) > 1 ? a.Baseline.CompareTo(b.Baseline) : a.Text.Box.X.CompareTo(b.Text.Box.X));
        return result;
    }

    // Which pages show the headers and footers of a sheet: its first one, one with an even number, and any other.
    void Attach(CellSheet sheet)
    {
        FlowSheet[] pages = [.. sheet.Pages.Select(p => p.Sheet)];
        var section = new FlowSection();
        Attach(section,[.. pages]);
        (sheet.First,sheet.Even,sheet.Usual,sheet.Number) = (Page(section.First),Page(section.Even),Page(section.Usual) ?? pages[0],section.Number);

        FlowSheet? Page(Margins? margin) => margin == null ? null : Array.Find(pages,p => ReferenceEquals(margins[p],margin));
    }

    // A program that makes a sheet smaller until it fits a page, does so by whole percents: letters of 11 points are 7.44 points large at 67 percent.
    double Shrunk(List<CellPage> pages)
    {
        if (!pages.Exists(p => Printed(p.Sheet))) return 1;
        var sizes = new Dictionary<double,int>();
        var fonts = new Dictionary<(string Font,double Size),int>();
        foreach (var piece in pages.SelectMany(p => p.Strips).SelectMany(s => s.Pieces))
            foreach (var line in piece.Texts.SelectMany(t => t.Text.Source.Lines))
            {
                double size = Math.Round(line.Size,2);
                sizes[size] = sizes.GetValueOrDefault(size)+1;
                var key = (piece.First.Look.Font,size);
                fonts[key] = fonts.GetValueOrDefault(key)+1;
            }
        if (sizes.Count == 0) return 1;
        var ((family,most),_) = fonts.MaxBy(f => f.Value);
        double usual = family switch { "Calibri" or "Aptos Narrow" => 11, "Arial" or "Verdana" or "MS Sans Serif" or "Geneva" => 10, _ => 0 }, all = sizes.Values.Sum(n => 1+Math.Log(n)), best = 0;
        int chosen = 100;
        for (int percent = 100; percent >= 10; percent--)
        {
            double fits = 0;
            foreach (var (size,count) in sizes)
            {
                // Whole pixels of a printer with 600 dots on each inch, before and after it, or none.
                double had = Math.Round(size/percent*200,MidpointRounding.AwayFromZero)/2, exact = had*600/72, pixels = size*600/72;
                double way = Math.Min(Math.Abs(Math.Round(Math.Round(exact,MidpointRounding.AwayFromZero)*percent/100,MidpointRounding.AwayFromZero)-pixels),Math.Abs(exact*percent/100-pixels));
                if (had >= 4 && way < (percent == 100 ? .4 : 1.05)) fits += (1+Math.Log(count))*((had == Math.Round(had) ? had is 7 or 8 or 9 or 10 or 11 or 12 or 14 or 16 or 18 or 20 or 24 ? 1 : .97 : .85)-(way < .15 ? 0 : percent == 95 ? .03 : .15+.1*way*way));
            }
            // On A4 a sheet for the American format is printed at 95 percent.
            fits = fits/all+(usual != 0 && Math.Abs(most/percent*100-usual) < .1*100/percent ? .08 : 0)+(percent == 100 ? Math.Abs(most-Math.Round(most)) < .05 ? .33 : .25 : percent == 95 ? .15 : percent*.0005);
            if (fits > best+1e-9) (best,chosen) = (fits,percent);
        }
        return chosen == 100 || best < .95 ? 1 : chosen/100d;
    }
}
