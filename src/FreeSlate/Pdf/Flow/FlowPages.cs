namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    // The upper and the lower edge of the text on pages of one size. A paragraph that goes on on the next page tells them best: there the page was full.
    void Limit(List<FlowSection> sections,double height)
    {
        var items = sections.SelectMany(s => s.Items).ToArray();
        if (items.Length == 0) return;
        var tops = new List<double>();
        var full = new List<(double At,double Weight)>();
        foreach (var section in sections)
            for (int i = 1; i < section.Items.Count; i++)
                if (section.Items[i-1] is FlowPassage above && section.Items[i] is FlowPassage below && above.Sheet != below.Sheet && Continues(above,below,section.Columns[above.Column]))
                {
                    tops.Add(Upper(below));
                    if (!floors.ContainsKey(above.Sheet)) Full(above,below);
                }
                else if (section.Items[i-1] is FlowTable table && section.Items[i] is FlowTable next && Heads(table,next) is { } heads)
                {
                    double edge = Lower(table)+table.Lines[^1]/2, row = next.Heights[heads], need = Least(next,heads);
                    tops.Add(next.Box.Y-next.Lines[0]/2);
                    if (floors.ContainsKey(table.LastSheet)) continue;
                    // The next row would not have found room, or not even its first lines.
                    if (Cut(table,next,heads))
                    {
                        full.Add((edge+need-.2,.3));
                        foreach (var cell in next.Cells)
                            if (cell.Row == heads && cell.Items.Count != 0 && cell.Items[0] is FlowPassage rest && Above(table,table.Heights.Count-1,cell) is { } before &&
                                before.Items.Count != 0 && before.Items[^1] is FlowPassage start && Continues(start,rest,Inner(table,before))) Full(start,rest);
                    }
                    else full.Add(need > .8*row ? (edge+row-.2,1) : (edge+need-.2,.3));
                }
        double top = Begin(items);
        if (tops.Count > 1 && tops.Select(t => (At:t,Count:tops.Count(o => Math.Abs(o-t) < 1))).MaxBy(c => c.Count) is { Count:>1 } most) top = most.At;
        // The edge with which the fewest pages disagree. Several pages in a row that go farther down can have an edge of their own, but not most of them.
        var notes = Endnotes.SelectMany(n => n.Items).Where(i => Math.Abs(i.Sheet.Height-height) < 1 && Math.Abs(i.Sheet.Width-sections[0].Width) < 1);
        var lows = items.Concat(notes).GroupBy(i => i.Sheet).OrderBy(g => g.Key.Number).Select(g => g.Max(End)).ToArray();
        double deepest = Deepest(height,lows.Max()), wanted = Math.Min(height-top,height-10), bottom = wanted, least = double.MaxValue;
        foreach (double at in full.Select(f => f.At).Concat(lows.Select(l => l+.4)).Append(wanted))
        {
            if (at > deepest && at != wanted) continue;
            int beyond = lows.Count(l => l > at);
            double against = full.Sum(f => f.At < at ? f.Weight : 0)+(2*beyond > lows.Length ? beyond : Enumerable.Range(0,lows.Length).Count(p => lows[p] > at && (p == 0 || lows[p-1] <= at)));
            if (against > least+1e-9 || against > least-1e-9 && Math.Abs(at-wanted) >= Math.Abs(bottom-wanted)) continue;
            (bottom,least) = (at,against);
        }
        // A little more room than the lowest line needs, if nothing speaks against it.
        double lowest = lows.Where(l => l <= bottom).DefaultIfEmpty(0).Max();
        bottom = Math.Max(bottom,Math.Min(Math.Min(lowest+6,deepest),full.Where(f => f.At > bottom).Select(f => f.At).DefaultIfEmpty(double.MaxValue).Min()));
        foreach (var section in sections) (section.Top,section.Bottom,section.Lowest) = (top,bottom,lows.Max());

        // One more line would not have found room. If two follow, there can have been room for one of them, as they stay together.
        void Full(FlowPassage above,FlowPassage below)
        {
            bool two = below.First.Rows == 2 && below.LastSheet == below.Sheet;
            full.Add((End(above)+Step(above)-.2,two ? .1 : 1));
            if (two) full.Add((End(above)+2*Step(above)-.2,1));
        }

        static double Step(FlowPassage passage) => passage.Last is { Flat:true, Rows:>1 } last ? (last.Source.Lines[0].Level-last.Source.Lines[^1].Level)/(last.Rows-1) : 1.15*passage.Look.Size;

        // What a distance of lines has more than the letters need can be missing below the last one, unless it is an exact one.
        double End(FlowItem item) => item is FlowPassage passage && !Letters.Known(passage.Look.Font) ? Math.Max(Lower(item),passage.Last.Last+.2*Step(passage)) : Lower(item);
    }

    // Text seldom goes on to the very edge of the paper.
    static double Deepest(double height,double low) => Math.Max(height-10,Math.Min(height,low+.5));

    // Pages between two breaks can have edges of their own: a title, an annex, a table that needs more room than the text.
    void Part()
    {
        for (int i = 0; i < Sections.Count; i++)
        {
            var section = Sections[i];
            var (top,bottom) = (section.Top,section.Bottom);
            var runs = new List<(int From,double Top,double Bottom)>();
            for (int from = 0, k = 1; k <= section.Items.Count; k++)
            {
                if (k < section.Items.Count && !Broken(section,k)) continue;
                var pages = section.Items[from..k].GroupBy(t => t.Sheet).Select(g => (Top:g.Min(Upper),Low:g.Max(Lower))).ToArray();
                bool above = !(from == 0 && section.Continues) && 2*pages.Count(p => p.Top < top-1.5) >= pages.Length, below = 2*pages.Count(p => p.Low > bottom+.5) >= pages.Length;
                var (own,end) = (above ? Math.Max(0,pages.Min(p => p.Top)) : top,below ? Math.Min(pages.Max(p => p.Low)+6,Deepest(section.Height,pages.Max(p => p.Low))) : bottom);
                if (runs.Count != 0 && runs[^1] is var last && Math.Abs(last.Top-own) < 1.5 && Math.Abs(last.Bottom-end) < 9) runs[^1] = (last.From,Math.Min(last.Top,own),Math.Max(last.Bottom,end));
                else runs.Add((from,own,end));
                from = k;
            }
            (section.Top,section.Bottom) = (runs[0].Top,runs[0].Bottom);
            for (int r = runs.Count-1; r > 0; r--)
            {
                var (from,own,end) = runs[r];
                var part = new FlowSection { Width = section.Width, Height = section.Height, Columns = [.. section.Columns], Parted = section.Parted, Top = own, Bottom = end, Lowest = section.Lowest };
                part.Items.AddRange(section.Items[from..]);
                section.Items.RemoveRange(from,section.Items.Count-from);
                Sections.Insert(i+1,part);
            }
            i += runs.Count-1;
        }

        // Whether the page before this item ends although it would have had room for it.
        bool Broken(FlowSection section,int at)
        {
            var (above,below) = (section.Items[at-1],section.Items[at]);
            if (above.Sheet == below.Sheet || above.Column+1 != section.Columns.Count) return false;
            if (above is FlowTable one && below is FlowTable two && one.Columns.Length == two.Columns.Length) return false;
            if (above is FlowPassage passage && below is FlowPassage next && Continues(passage,next,section.Columns[above.Column])) return false;
            return section.Items.Where(t => t.Sheet == above.Sheet).Max(Lower)+Needed(below) < section.Bottom;
        }
    }
}
