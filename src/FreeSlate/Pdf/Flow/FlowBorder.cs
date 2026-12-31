namespace FreeSlate.Pdf;

/// <summary>Lines of the same kind along all four edges of a page.</summary>
/// <param name="Box">Their outer edges.</param>
/// <param name="Count">How many of them run beside each other.</param>
/// <param name="Width">How far it is from the outer edge of the first one to the inner edge of the last one.</param>
sealed record FlowBorder((double X,double Y,double R,double T) Box,FlowEdge Edge,int Count,double Width)
{
    /// <summary>Whether there is a black shadow of the same width on the right of it and below it.</summary>
    internal bool Shadow { get; init; }

    internal bool Alike(FlowBorder other) => Edge.Color == other.Edge.Color && Edge.Stroke == other.Edge.Stroke && Count == other.Count && Math.Abs(Edge.Width-other.Edge.Width) < .3 &&
        Math.Abs(Box.X-other.Box.X)+Math.Abs(Box.Y-other.Box.Y)+Math.Abs(Box.R-other.Box.R)+Math.Abs(Box.T-other.Box.T) < 4;
}

sealed partial class FlowDocument
{
    readonly Dictionary<FlowSheet,FlowBorder> borders = [];

    readonly record struct Strip((double X,double Y,double R,double T) Box,bool Across,uint Color,FlowStroke Stroke)
    {
        internal double At => Across ? (Box.Y+Box.T)/2 : (Box.X+Box.R)/2;
        internal double Wide => Across ? Box.T-Box.Y : Box.R-Box.X;
    }

    // The border of a page. Its lines are taken from the page.
    static FlowBorder? Border(FlowSheet sheet)
    {
        double wide = sheet.Width, high = sheet.Height;
        var all = sheet.Rules.Where(r => !r.Mark.Used).Select(r => new Strip(r.Box,r.Across,r.Color,r.Stroke))
            .Concat(sheet.Surfaces.Where(s => !s.Used && s.Box is var (x,y,r,t) && Math.Min(r-x,t-y) < 12).Select(s => new Strip(s.Box,s.Box.R-s.Box.X > s.Box.T-s.Box.Y,s.Color,FlowStroke.Solid))).ToArray();
        if (all.Length < 4) return null;
        // What lies along each edge, from the outside to the inside: first at the left and right, then at the top and bottom.
        var sides = new List<Strip>[4];
        for (int side = 0; side < 4; side++)
        {
            var (across,far) = (side > 1,side%2 == 1);
            double length = across ? wide : high, deep = across ? high : wide;
            var lines = Joined(all.Where(s => s.Across == across && (far ? s.At > .85*deep : s.At < .15*deep))).FindAll(s => (across ? s.Box.R-s.Box.X : s.Box.T-s.Box.Y) > .66*length);
            if (lines.Count == 0) return null;
            lines = [.. lines.OrderBy(s => far ? -s.At : s.At)];
            double outer = lines[0].At;
            sides[side] = lines.FindAll(s => Math.Abs(s.At-outer) < 3*lines[0].Wide+4 && s.Color != 0xffffff);
        }
        var first = sides[0].FirstOrDefault();
        int count = sides[0].Count;
        bool shadow = count != 0 && sides[1].Count > 1 && sides[3].Count > 1 && Shaded(sides[1]) && Shaded(sides[3]);
        if (shadow) foreach (int side in new[] { 1,3 }) sides[side].RemoveAt(0);
        if (count is 0 or > 3 || sides.Any(s => s.Count != count || s.Exists(l => l.Color != first.Color || l.Stroke != first.Stroke || Math.Abs(l.Wide-first.Wide) > .4))) return null;
        (double X,double Y,double R,double T) box = (sides[0][0].Box.X,sides[2][0].Box.Y,sides[1][0].Box.R,sides[3][0].Box.T);
        double deepest = Math.Abs(sides[0][^1].At-sides[0][0].At)+first.Wide, over = shadow ? deepest+1.5 : 0;
        // They meet at the corners, and nothing else ends at them, as the lines of a table would.
        if (sides[0].Concat(sides[1]).Any(l => Math.Abs(l.Box.Y-box.Y) > deepest+3 || Math.Abs(l.Box.T-box.T) > deepest+3) || sides[2].Concat(sides[3]).Any(l => Math.Abs(l.Box.X-box.X) > deepest+3 || Math.Abs(l.Box.R-box.R) > deepest+3)) return null;
        if (Array.Exists(all,s => !Along(s.Box) && (s.Across ? s.Box.X < box.X+deepest+1.5 || s.Box.R > box.R-deepest-1.5 : s.Box.Y < box.Y+deepest+1.5 || s.Box.T > box.T-deepest-1.5))) return null;
        foreach (var mark in Marks(sheet).ToArray())
            if (Along(mark.Box) || mark.Box.X <= box.X+1 && mark.Box.Y <= box.Y+1 && mark.Box.R >= box.R-1 && mark.Box.T >= box.T-1 && mark.Mark is ContentTrace.PathMark { Fill:false }) mark.Used = true;
        return new(box,new(first.Wide,first.Color,first.Stroke),count,deepest) { Shadow = shadow };

        bool Shaded(List<Strip> lines) => lines[0] is { Color:0, Stroke:FlowStroke.Solid } outer && (lines.Count == count+1 && Math.Abs(outer.Wide-lines[1].Wide*count) < .6);

        // Whether something lies between the outer and the inner edge.
        bool Along((double X,double Y,double R,double T) b) => b.X > box.X-1.5 && b.R < box.R+over+1.5 && b.Y > box.Y-1.5 && b.T < box.T+over+1.5 &&
            (b.R < box.X+deepest+1.5 || b.X > box.R-deepest-1.5 || b.T < box.Y+deepest+1.5 || b.Y > box.T-deepest-1.5);

        static List<Strip> Joined(IEnumerable<Strip> strips)
        {
            var result = new List<Strip>();
            foreach (var strip in strips.OrderBy(s => s.Across ? s.Box.X : s.Box.Y))
            {
                int at = result.FindIndex(o => o.Color == strip.Color && Math.Abs(o.At-strip.At) < .4 && Math.Abs(o.Wide-strip.Wide) < .4 && (strip.Across ? strip.Box.X-o.Box.R : strip.Box.Y-o.Box.T) < 5);
                if (at < 0) result.Add(strip);
                else result[at] = result[at] with { Box = ContentTrace.Union(result[at].Box,strip.Box) };
            }
            return result;
        }
    }
}
