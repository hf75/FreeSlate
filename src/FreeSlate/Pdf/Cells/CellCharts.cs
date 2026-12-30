using System.Globalization;

namespace FreeSlate.Pdf;

/// <summary>Finds what is drawn over the cells of a sheet: pictures, drawings and charts, with the words in them.</summary>
sealed partial class FlowDocument
{
    List<FlowFigure> Floating(FlowSheet sheet,List<Thing> things)
    {
        var result = new List<FlowFigure>();
        Named(sheet,things,result);
        Charts(sheet,things);
        foreach (var thing in things.ToArray())
            if (thing.Item is FlowFigure figure)
            {
                things.Remove(thing);
                result.Add(figure);
            }
        Axes(sheet,things,result);
        Hatched(sheet);
        var marks = sheet.Pictures.Concat(sheet.Shapes).Where(m => !m.Used).Distinct().ToList();
        if (!Printed(sheet)) marks.AddRange(Ticked(sheet,things).Except(marks));
        Uncover(sheet,marks);
        if (marks.Count == 0) return result;
        foreach (var group in Groups(sheet,marks,3))
        {
            var box = group.Select(m => m.Box).Aggregate(ContentTrace.Union);
            // Lines that run through a drawing are a part of it, and so are those as long as they are beside them.
            if (group.Exists(m => m.Mark is not ContentTrace.ImageMark && m.Box is var (x,y,r,t) && (r-x)*(t-y) > 400))
            {
                var through = sheet.Rules.FindAll(l => !l.Used && !l.Mark.Used && Through(l,box));
                if (through.Count > 1)
                {
                    through.AddRange(sheet.Rules.Where(l => !l.Used && !l.Mark.Used && !through.Contains(l) && through.Exists(o => o.Across == l.Across && Math.Abs(o.From-l.From) < .6 && Math.Abs(o.To-l.To) < .6)).ToArray());
                    group.AddRange(through.Select(l => l.Mark).Except(group));
                    box = group.Select(m => m.Box).Aggregate(ContentTrace.Union);
                }
            }
            var inner = things.FindAll(t => t.Text != null && Inside(t.Box,box) && Above(t));
            // What lies behind the text of a page has no place in a sheet.
            if (inner.Count > 5 && (box.R-box.X)*(box.T-box.Y) > .4*sheet.Width*sheet.Height || inner.Exists(t => t.Rows > 4))
            {
                foreach (var mark in group) mark.Used = true;
                continue;
            }
            result.Add(Whole(sheet,things,group,inner));

            // What was there before is covered by a drawing, if one can look through it, and no part of it.
            bool Above(Thing thing)
            {
                int order = thing.Text!.Source.Lines[0].Letters[0].Mark.Look?.Order ?? int.MaxValue;
                return !group.Exists(m => m.Mark.Look!.Order > order && Inside(thing.Box,m.Box)) && group.Exists(m => m.Mark.Look!.Order < order);
            }
        }
        return result;

        static bool Through(FlowRule rule,(double X,double Y,double R,double T) box) => rule.Across
            ? rule.At > box.Y+2 && rule.At < box.T-2 && Math.Min(rule.To,box.R)-Math.Max(rule.From,box.X) > 6 : rule.At > box.X+2 && rule.At < box.R-2 && Math.Min(rule.To,box.T)-Math.Max(rule.From,box.Y) > 6;
    }

    // The lines of small squares with nothing in them, or a sign at most. People tick them, so they are no cells.
    static FlowMark[] Ticked(FlowSheet sheet,List<Thing> things)
    {
        var lines = new HashSet<FlowRule>();
        foreach (var frame in Frames(sheet,_ => true))
        {
            double wide = frame.Right-frame.Left, high = frame.Bottom-frame.Top;
            if (frame.Cells.Count != 1 || wide is < 4 or > 22 || high < .75*wide || high > 1.33*wide) continue;
            var box = (frame.Left,frame.Top,frame.Right,frame.Bottom);
            if (things.Exists(t => t.Text != null && ContentTrace.Common(t.Box,box) is var (x,y,r,t1) && r > x+1 && t1 > y+1 && (t.Text.Text.Trim() is not [var sign] || char.IsLetterOrDigit(sign) && sign is not ('x' or 'X')))) continue;
            lines.UnionWith(sheet.Rules.Where(l => !l.Used && !l.Mark.Used && l.Box is var (x,y,r,t) && x > frame.Left-1.5 && y > frame.Top-1.5 && r < frame.Right+1.5 && t < frame.Bottom+1.5));
        }
        // One path can draw many of them, but also other lines.
        return lines.Count == 0 ? [] : [.. lines.Select(l => l.Mark).Distinct().Where(m => sheet.Rules.TrueForAll(l => l.Mark != m || lines.Contains(l)))];
    }

    static FlowFigure Whole(FlowSheet sheet,List<Thing> things,List<FlowMark> marks,List<Thing> texts)
    {
        var figure = Figure(sheet,[.. marks.OrderBy(m => m.Mark.Look!.Order)],FlowPlace.Front);
        foreach (var mark in marks) mark.Used = true;
        foreach (var rule in sheet.Rules)
            if (marks.Contains(rule.Mark)) rule.Used = true;
        foreach (var thing in texts)
        {
            figure.Texts.Add(thing.Text!);
            figure.Box = ContentTrace.Union(figure.Box,thing.Box);
            things.Remove(thing);
        }
        return figure;
    }

    // 14.8.4.8.5. What the document itself calls a figure. What is drawn together with text and has nothing to say is one as well, as Excel writes the parts of a
    // chart that go on over another page.
    void Named(FlowSheet sheet,List<Thing> things,List<FlowFigure> into)
    {
        if (sheet.Reading.Tags == null) return;
        var groups = new Dictionary<object,(List<FlowMark> Marks,List<Thing> Texts)>();
        foreach (var mark in Marks(sheet))
            if (Around(mark.Mark) is { } own) Group(own).Marks.Add(mark);
        if (groups.Count == 0) return;
        foreach (var thing in things)
            if (thing.Text?.Source.Lines[0].Letters.Find(l => !l.Blank) is { } letter && Around(letter.Mark) is { } own && groups.ContainsKey(own)) Group(own).Texts.Add(thing);
        foreach (var (own,(marks,texts)) in groups)
        {
            if (own is ContentTrace.Part && (texts.Count == 0 || marks.Count < 2) || texts.Sum(t => t.Text!.Text.Length) > 2000 || texts.Exists(t => t.Rows > 6)) continue;
            var box = marks.Select(m => m.Box).Aggregate(ContentTrace.Union);
            if (own is ContentTrace.Part && (box.R-box.X < 20 || box.T-box.Y < 20 || !texts.Exists(t => Inside(t.Box,box)))) continue;
            into.Add(Whole(sheet,things,marks,texts));
        }

        object? Around(ContentTrace.Mark mark)
        {
            if (sheet.Reading.Around(mark,"Figure") is { } figure) return figure;
            for (var part = mark.Within; part != null; part = part.Outer)
                if (part.Tag == "Artifact") return part;
            return null;
        }

        (List<FlowMark> Marks,List<Thing> Texts) Group(object own) => groups.TryGetValue(own,out var known) ? known : groups[own] = ([],[]);
    }

    // What is drawn on a page, with the place of each line for itself.
    static List<(FlowMark Mark,(double X,double Y,double R,double T) Box)> Places(FlowSheet sheet) =>
        [.. sheet.Rules.Where(r => !r.Mark.Used).Select(r => (r.Mark,r.Box)),.. sheet.Pictures.Concat(sheet.Shapes).Concat(sheet.Surfaces.SelectMany(s => s.Marks)).Where(m => !m.Used).Distinct().Select(m => (m,m.Box))];

    // The axis of a chart has numbers at the same distance from each other, and a line begins in the middle of each. The lines of a table run between its numbers.
    void Axes(FlowSheet sheet,List<Thing> things,List<FlowFigure> into)
    {
        foreach (bool upright in new[] { true,false })
        {
            var labels = things.FindAll(t => t.Text is { Flat:true, Rows:1, Text.Length:<16 } text && text.Text.Any(char.IsAsciiDigit));
            if (labels.Count < 3) continue;
            var marks = Places(sheet);
            // Thin ones that cross the axis.
            var lines = marks.FindAll(m => m.Mark.Mark is ContentTrace.PathMark && (upright ? m.Box.T-m.Box.Y < 1.8 && m.Box.R-m.Box.X > 1.5 : m.Box.R-m.Box.X < 1.8 && m.Box.T-m.Box.Y > 1.5));
            if (lines.Count < 3) continue;
            foreach (var axis in Runs(labels,upright))
            {
                if (axis.Exists(l => !things.Contains(l))) continue;
                double edge = upright ? axis.Max(l => l.Box.R) : axis.Min(l => l.Box.Y), size = axis[0].Size;
                var ticks = axis.ConvertAll(l => lines.FindAll(m => Math.Abs(Middle(m.Box,!upright)-At(l,upright)) < 1.3 &&
                    (upright ? m.Box.X > edge-2 && m.Box.X < edge+2.5*size || m.Box.R < axis.Min(a => a.Box.X)+2 && m.Box.R > axis.Min(a => a.Box.X)-2.5*size : m.Box.T < edge+2 && m.Box.T > edge-2.5*size)));
                if (ticks.Count(t => t.Count != 0) is var hit && (hit < 3 || hit < .6*axis.Count)) continue;
                if (Region(sheet,marks.ConvertAll(m => m.Box),axis,[.. ticks.SelectMany(t => t).Select(t => t.Box)],upright) is not { } region) continue;
                Chart(sheet,things,region,into);
                marks = Places(sheet);
            }
        }

        static double Middle((double X,double Y,double R,double T) box,bool across) => across ? (box.X+box.R)/2 : (box.Y+box.T)/2;
    }

    // Where a line belongs to a label: in the middle of its digits.
    static double At(Thing label,bool upright) => upright ? label.Box.Y+.36*label.Size : (label.Box.X+label.Box.R)/2;

    // Three numbers or more in a line at equal distances, each as much more than the one before.
    static IEnumerable<List<Thing>> Runs(List<Thing> labels,bool upright)
    {
        double[][] keys = upright ? [[.. labels.Select(l => l.Box.R)],[.. labels.Select(l => l.Box.X)],[.. labels.Select(l => l.Middle)]] : [[.. labels.Select(l => l.Text!.First)]];
        foreach (var key in keys)
        {
            int[] order = [.. Enumerable.Range(0,labels.Count).OrderBy(i => key[i])];
            for (int from = 0, to; from < order.Length; from = to)
            {
                for (to = from+1; to < order.Length && key[order[to]]-key[order[to-1]] < .4;) to++;
                if (to-from < 3) continue;
                Thing[] line = [.. order[from..to].Select(i => labels[i]).OrderBy(l => At(l,upright))];
                for (int i = 0; i+2 < line.Length; i++)
                {
                    double step = At(line[i+1],upright)-At(line[i],upright);
                    int last = i+1;
                    while (last+1 < line.Length && Math.Abs(At(line[last+1],upright)-At(line[last],upright)-step) < 1) last++;
                    if (last < i+2 || step < 5) continue;
                    var run = line[i..(last+1)].ToList();
                    if (Even(run,',') || Even(run,'.')) yield return run;
                    i = last-1;
                }
            }
        }

        static bool Even(List<Thing> run,char point)
        {
            var values = new double[run.Count];
            for (int i = 0; i < values.Length; i++)
            {
                string said = string.Concat(run[i].Text!.Text.Select(c => c == point ? "." : char.IsAsciiDigit(c) ? c.ToString() : c is '-' or '\u2212' ? "-" : ""));
                if (!double.TryParse(said,NumberStyles.Float,CultureInfo.InvariantCulture,out values[i])) return false;
            }
            double step = values[1]-values[0];
            return step != 0 && Enumerable.Range(1,values.Length-1).All(i => Math.Abs(values[i]-values[i-1]-step) < .02*Math.Abs(step));
        }
    }

    // How far the chart of an axis goes.
    static (double X,double Y,double R,double T)? Region(FlowSheet sheet,List<(double X,double Y,double R,double T)> marks,List<Thing> axis,List<(double X,double Y,double R,double T)> ticks,bool upright)
    {
        var box = axis.Select(l => l.Box).Concat(ticks).Aggregate(ContentTrace.Union);
        double low = At(axis[0],upright), high = At(axis[^1],upright), length = upright ? ticks.Max(t => t.R-t.X) : ticks.Max(t => t.T-t.Y);
        if (length < 40)
        {
            // Only small lines: what else is drawn between the ends of the axis, and touches it or what does.
            double from = upright ? ticks.Min(t => t.X) : ticks.Max(t => t.T), to = upright ? ticks.Max(t => t.R) : ticks.Min(t => t.Y);
            foreach (var mark in upright ? marks.OrderBy(m => m.X) : marks.OrderByDescending(m => m.T))
            {
                var (x,y,r,t) = mark;
                if (upright ? y < low-6 || t > high+6 || x < from-3 || x > to+60 || r-x < 3 : x < low-6 || r > high+6 || t > from+3 || t < to-60 || t-y < 3) continue;
                box = ContentTrace.Union(box,mark);
                to = upright ? Math.Max(to,r) : Math.Min(to,y);
            }
            if (Math.Abs(to-from) < 40) return null;
        }
        return box.R-box.X < .97*sheet.Width || box.T-box.Y < .8*sheet.Height ? box : null;
    }

    void Chart(FlowSheet sheet,List<Thing> things,(double X,double Y,double R,double T) region,List<FlowFigure> into)
    {
        var (x,y,r,t) = region;
        double wide = r-x, high = t-y;
        // The box around it, if it has one.
        var frames = sheet.Surfaces.Where(s => !s.Used).Select(s => s.Box).Concat(Frames(sheet,_ => true).Where(f => f.Cells.Count == 1).Select(f => (X:f.Left,Y:f.Top,R:f.Right,T:f.Bottom)))
            .Concat(Marks(sheet).Where(m => m.Mark is ContentTrace.PathMark { Stroke:true }).Select(m => m.Box))
            .Where(b => b.X < x+3 && b.Y < y+3 && b.R > r-3 && b.T > t-3 && (b.R-b.X)*(b.T-b.Y) < Math.Min(6*wide*high,.7*sheet.Width*sheet.Height)).OrderBy(b => (b.R-b.X)*(b.T-b.Y));
        foreach (var frame in frames)
        {
            var held = things.FindAll(o => Holds(frame,o.Box));
            if (held.Count > 80 || held.Exists(o => o.Rows > 4 || o.Text == null)) continue;
            Take(frame,held);
            return;
        }
        // The names below it, and the title above it.
        var own = things.FindAll(o => Holds(region,o.Box));
        var below = things.FindAll(o => o.Text != null && !own.Contains(o) && o.Middle > x-10 && o.Middle < r+10 && o.Box.Y > t-2-o.Size && o.Box.Y < t+1.7*o.Size+3 && o.Rows < 4 && o.Text.Text.Length < 40);
        own.AddRange(below);
        if (things.Find(o => o.Text is { Rows:1 } && !own.Contains(o) && Math.Abs(o.Middle-(x+r)/2) < .1*wide && o.Box.T < y+2 && o.Box.T > y-2.5*o.Size && o.Box.R-o.Box.X < wide) is { Text:not null } title &&
            !things.Exists(o => o != title && !own.Contains(o) && Math.Abs(o.Box.Y-title.Box.Y) < 3 && o.Box.R > x && o.Box.X < r)) own.Add(title);
        Take(region,own);

        static bool Holds((double X,double Y,double R,double T) box,(double X,double Y,double R,double T) one) => one.X > box.X-3 && one.Y > box.Y-3 && one.R < box.R+3 && one.T < box.T+3;

        void Take((double X,double Y,double R,double T) box,List<Thing> texts)
        {
            var marks = Marks(sheet).Where(m => Holds(box,m.Box)).ToList();
            if (marks.Count != 0) into.Add(Whole(sheet,things,marks,texts));
        }
    }
}
