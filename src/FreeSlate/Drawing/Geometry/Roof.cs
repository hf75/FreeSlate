namespace FreeSlate.Drawing.Geometry;

/// <summary>
/// The hipped roof over a figure (a straight skeleton): all edges of its outlines move inwards at one speed, and the corners between
/// them along the hips and valleys where their sides meet, however sharp, until opposite edges close in the middle of their stroke.
/// PowerPoint's bevels are such roofs, their slopes bent to the preset's profile (measured at notches, where strokes meet and on
/// letters, catalog: effect.shape3d).
/// </summary>
sealed class Roof
{
    /// <summary>An edge of an outline: the direction the figure lies in, the one the edge runs in, and how far along the first it lies.</summary>
    internal sealed record Edge((double X, double Y) Inward, (double X, double Y) Along, double Start);

    /// <summary>A corner of the moving outline between two edges. It runs along a straight line.</summary>
    public sealed class Corner
    {
        readonly (double X, double Y) origin, speed;

        internal Corner(Edge left, Edge right, (double X, double Y) at, double now)
        {
            (Left, Right, Since) = (left, right, now);
            var (l, r) = (left.Inward, right.Inward);
            var turn = l.X * r.Y - l.Y * r.X;
            if (Math.Abs(turn) > 1e-6)
            {
                speed = ((r.Y - l.Y) / turn, (l.X - r.X) / turn);
                origin = ((left.Start * r.Y - right.Start * l.Y) / turn, (l.X * right.Start - r.X * left.Start) / turn);
                return;
            }
            // Between two edges of one line it goes with them; where two opposite ones have met it runs back between them at once.
            speed = l.X * r.X + l.Y * r.Y > 0 ? l : (-left.Along.X * 1e7, -left.Along.Y * 1e7);
            origin = (at.X - speed.X * now, at.Y - speed.Y * now);
        }

        /// <summary>The corner without a sharp one's haste, for outlines that cross themselves: four pixels per pixel of inset at most.</summary>
        internal Corner(Corner corner)
        {
            (Left, Right, origin, speed) = (corner.Left, corner.Right, corner.origin, corner.speed);
            var pace = Math.Sqrt(speed.X * speed.X + speed.Y * speed.Y);
            if (pace > 4)
                speed = (speed.X * 4 / pace, speed.Y * 4 / pace);
        }

        /// <summary>Where the corner lies when the edges have moved by <paramref name="inset"/>.</summary>
        public (double X, double Y) At(double inset) => (origin.X + speed.X * inset, origin.Y + speed.Y * inset);

        internal Edge Left { get; }
        internal Edge Right { get; }
        internal Corner Previous { get; set; } = null!;
        internal Corner Next { get; set; } = null!;

        /// <summary>Since when the edge on the right has run from this corner to the next.</summary>
        internal double Since { get; set; }

        /// <summary>When that edge will have shrunk to nothing.</summary>
        internal double Closes { get; set; }

        /// <summary>When the corner, a notch in the figure, will run into the edge on the right of <see cref="Meets"/>.</summary>
        internal double Splits { get; set; } = double.PositiveInfinity;
        internal Corner? Meets { get; set; }
        internal bool Gone { get; set; }

        /// <summary>Whether the figure has a notch here: its right edge leaves to the outside of the left one.</summary>
        internal bool Notch => Left.Inward.X * Right.Along.X + Left.Inward.Y * Right.Along.Y < -1e-9;

        /// <summary>How far the corner lies along a direction, now and per pixel of inset.</summary>
        internal (double Origin, double Speed) On((double X, double Y) direction) =>
            (origin.X * direction.X + origin.Y * direction.Y, speed.X * direction.X + speed.Y * direction.Y);
    }

    /// <summary>A part of the side that rises from an edge: between two insets, from the corner on its left to the one on its right.</summary>
    public readonly record struct Side(double From, double To, Corner Left, Corner Right)
    {
        /// <summary>The direction the side rises in.</summary>
        public (double X, double Y) Inward => Left.Right.Inward;
    }

    readonly List<Corner> corners = [];
    double now;

    /// <summary>The sides up to the width of the roof.</summary>
    public List<Side> Sides { get; } = [];

    /// <summary>What the sides leave of the figure: its outlines moved inwards by the whole width.</summary>
    public List<List<(double X, double Y)>> Rest { get; } = [];

    /// <summary>
    /// The roof over the figures of these outlines, up to <paramref name="width"/> pixels inwards. A figure lies on the right of its
    /// outline (y down) where <paramref name="turn"/> is positive, else on its left; the holes in it turn the other way.
    /// </summary>
    public Roof(List<List<(double X, double Y)>> outlines, double width, int turn)
    {
        // Every figure by itself, for outlines may cross (the ring and the bar of a glyph such as Ø). One that turns the other way
        // but lies in no other is no hole.
        var figures = outlines.Where(o => Area(o) * turn > 0).Select(o => (Outline: o, Holes: new List<List<(double X, double Y)>>())).ToList();
        foreach (var hole in outlines.Where(o => Area(o) * turn < 0))
        {
            var around = figures.Where(f => Contains(f.Outline, hole[0])).OrderBy(f => Math.Abs(Area(f.Outline))).FirstOrDefault();
            if (around.Outline == null)
                figures.Add((hole.AsEnumerable().Reverse().ToList(), []));
            else
                around.Holes.Add(hole);
        }
        foreach (var (outline, holes) in figures)
        {
            var (sides, rests) = (Sides.Count, Rest.Count);
            List<List<(double X, double Y)>> figure = [outline, .. holes];
            if (holes.Sum(h => h.Count) + outline.Count <= 4000)
                Cover(figure, width, turn, meet: true);
            // No side ever runs backwards, but where the figure's outlines cross. Then, and in figures too intricate to ask where they
            // meet, every edge goes on by itself.
            var backwards = Sides.Skip(sides).Sum(s => Math.Min(0, turn * Area([s.Left.At(s.From), s.Right.At(s.From), s.Right.At(s.To), s.Left.At(s.To)])));
            if (Sides.Count > sides && -backwards < 0.01 * Math.Abs(figure.Sum(Area)))
                continue;
            Sides.RemoveRange(sides, Sides.Count - sides);
            Rest.RemoveRange(rests, Rest.Count - rests);
            Cover(figure, width, turn, meet: false);
        }
    }

    /// <summary>The area an outline covers, negative where it turns to the left (y down).</summary>
    public static double Area(List<(double X, double Y)> outline)
    {
        var area = 0.0;
        for (var i = 0; i < outline.Count; i++)
        {
            var (a, b) = (outline[i], outline[(i + 1) % outline.Count]);
            area += a.X * b.Y - b.X * a.Y;
        }
        return area / 2;
    }

    /// <summary>Whether a point lies in an outline.</summary>
    public static bool Contains(List<(double X, double Y)> outline, (double X, double Y) point)
    {
        var inside = false;
        for (var i = 0; i < outline.Count; i++)
        {
            var (a, b) = (outline[i], outline[(i + 1) % outline.Count]);
            if (a.Y > point.Y != b.Y > point.Y && point.X < a.X + (point.Y - a.Y) * (b.X - a.X) / (b.Y - a.Y))
                inside = !inside;
        }
        return inside;
    }

    /// <summary>Lets the edges of a figure's outlines move inwards, with <paramref name="meet"/> as far as they come before they meet others.</summary>
    void Cover(List<List<(double X, double Y)>> outlines, double width, int turn, bool meet)
    {
        now = 0;
        foreach (var outline in outlines)
            Add(outline, turn, meet);
        foreach (var corner in meet ? corners : [])
        {
            Time(corner);
            Seek(corner);
        }
        for (var left = meet ? 20 * corners.Count : 0; left > 0; left--)
        {
            // Of what happens at one time edges close first, which leaves nothing of them for a notch to meet.
            if (corners.Count == 0 || corners.MinBy(c => c.Closes)! is var closing && corners.MinBy(c => c.Splits)! is var notch
                && Math.Min(closing.Closes, notch.Splits) is var at && at >= width)
                break;
            now = Math.Max(now, at);
            var changed = closing.Closes <= notch.Splits + 1e-9 ? Close(closing) : Split(notch, notch.Meets!);
            corners.RemoveAll(c => c.Gone);
            foreach (var corner in changed)
            {
                if (!corner.Gone)
                    Time(corner);
            }
            foreach (var corner in corners)
            {
                if (corner.Since == now && changed.Contains(corner) || corner.Meets is { } met && (met.Gone || changed.Contains(met)))
                    Seek(corner);
                else
                    foreach (var other in changed)
                        Try(corner, other);
            }
        }
        now = Math.Max(now, width);
        while (corners.Count > 0)
        {
            var rest = new List<(double X, double Y)>();
            for (var corner = corners[0]; !corner.Gone; corner = corner.Next)
            {
                End(corner);
                rest.Add(corner.At(now));
                corner.Gone = true;
            }
            corners.RemoveAll(c => c.Gone);
            Rest.Add(rest);
        }
    }

    /// <summary>
    /// The sides between two insets in runs of neighbours: each piece goes on where the one before it ends, and the first of a
    /// closed run where the last one does.
    /// </summary>
    public IEnumerable<(List<Side> Run, bool Closed)> Between(double from, double to)
    {
        var parts = new Dictionary<(Corner, double, double), Side>();
        var ends = new HashSet<(Corner, double, double)>();
        foreach (var side in Sides)
        {
            var part = side with { From = Math.Max(side.From, from), To = Math.Min(side.To, to) };
            if (part.To - part.From < Least)
                continue;
            parts[(part.Left, part.From, part.To)] = part;
            ends.Add((part.Right, part.From, part.To));
        }
        // The open runs first, from their first sides; what is left is closed.
        foreach (var start in parts.Keys.OrderBy(ends.Contains).ToList())
        {
            var run = new List<Side>();
            for (var key = start; parts.Remove(key, out var part); key = (part.Right, part.From, part.To))
                run.Add(part);
            if (run.Count > 0)
                yield return (run, ends.Contains(start));
        }
    }

    /// <summary>Sides that last for less are left out: they are what opposite edges do while they meet.</summary>
    const double Least = 1e-4;

    /// <summary>Pixels too few to tell two corners apart.</summary>
    const double Nothing = 1e-3;

    void Add(List<(double X, double Y)> outline, int turn, bool meet)
    {
        // Without doubled points and without lines that go out and back the same way.
        var points = outline.ToList();
        for (var i = 0; i < points.Count && points.Count > 2;)
        {
            var (a, b, c) = (points[(i + points.Count - 1) % points.Count], points[i], points[(i + 1) % points.Count]);
            var (before, after) = (Way(a, b), Way(b, c));
            if (before.Length > 1e-6 && after.Length > 1e-6 && before.X * after.X + before.Y * after.Y > -1 + 1e-12)
            {
                i++;
                continue;
            }
            points.RemoveAt(i);
            i = Math.Max(0, i - 1);
        }
        if (points.Count < 3)
            return;
        var edges = points.Select((p, i) =>
        {
            var (x, y, _) = Way(p, points[(i + 1) % points.Count]);
            var inward = (X: -turn * y, Y: turn * x);
            return new Edge(inward, (x, y), p.X * inward.X + p.Y * inward.Y);
        }).ToList();
        var own = points.Select((p, i) => new Corner(edges[(i + edges.Count - 1) % edges.Count], edges[i], p, 0)).ToList();
        if (!meet)
            own = own.ConvertAll(c => new Corner(c));
        for (var i = 0; i < own.Count; i++)
            Join(own[i], own[(i + 1) % own.Count]);
        corners.AddRange(own);

        static (double X, double Y, double Length) Way((double X, double Y) a, (double X, double Y) b)
        {
            var (x, y) = (b.X - a.X, b.Y - a.Y);
            var length = Math.Sqrt(x * x + y * y);
            return length > 0 ? (x / length, y / length, length) : (0, 0, 0);
        }
    }

    static void Join(Corner left, Corner right) => (left.Next, right.Previous) = (right, left);

    /// <summary>When the edge on the right of a corner will have shrunk to nothing.</summary>
    void Time(Corner corner)
    {
        var (start, end) = (corner.On(corner.Right.Along), corner.Next.On(corner.Right.Along));
        var (length, grows) = (end.Origin - start.Origin, end.Speed - start.Speed);
        // Where a notch has met a corner the edge between them is nothing from the start, and may stay so.
        corner.Closes = length + grows * now < Nothing ? now : grows < -1e-12 ? Math.Max(now, -length / grows) : double.PositiveInfinity;
    }

    /// <summary>Which edge a notch runs into first.</summary>
    void Seek(Corner corner)
    {
        (corner.Splits, corner.Meets) = (double.PositiveInfinity, null);
        foreach (var other in corners)
            Try(corner, other);
    }

    /// <summary>Whether a notch runs into the edge on the right of another corner before all others found.</summary>
    void Try(Corner corner, Corner other)
    {
        if (!corner.Notch || other.Gone || other.Right == corner.Left || other.Right == corner.Right)
            return;
        var (origin, speed) = corner.On(other.Right.Inward);
        if (speed >= 1 - 1e-9)
            return;
        var at = (origin - other.Right.Start) / (1 - speed);
        if (at < now - 1e-7 || at >= corner.Splits)
            return;
        at = Math.Max(at, now);
        double Along(Corner c)
        {
            var (from, moves) = c.On(other.Right.Along);
            return from + moves * at;
        }
        if (Along(corner) is var place && place > Along(other) - 1e-6 && place < Along(other.Next) + 1e-6)
            (corner.Splits, corner.Meets) = (at, other);
    }

    /// <summary>The side over the edge on the right of a corner ends between its present corners.</summary>
    void End(Corner corner)
    {
        if (now - corner.Since > Least)
            Sides.Add(new Side(corner.Since, now, corner, corner.Next));
    }

    /// <summary>The edge on the right of a corner is gone: its neighbours meet in a new corner. The corners whose edge changed.</summary>
    Corner[] Close(Corner corner)
    {
        var (before, next) = (corner.Previous, corner.Next);
        End(before);
        End(corner);
        End(next);
        corner.Gone = next.Gone = true;
        if (before == next)
            return [];
        var (a, b) = (corner.At(now), next.At(now));
        var merged = new Corner(corner.Left, next.Right, ((a.X + b.X) / 2, (a.Y + b.Y) / 2), now);
        Join(before, merged);
        Join(merged, next.Next);
        return Started(before, merged);
    }

    /// <summary>A notch has met the edge on the right of another corner: the figure falls into two there, or two outlines become one.</summary>
    Corner[] Split(Corner notch, Corner met)
    {
        var (before, after, end, at) = (notch.Previous, notch.Next, met.Next, notch.At(now));
        End(before);
        End(notch);
        End(met);
        notch.Gone = true;
        var left = new Corner(notch.Left, met.Right, at, now);
        var right = new Corner(met.Right, notch.Right, at, now);
        Join(before, left);
        Join(left, end);
        Join(met, right);
        Join(right, after);
        return Started(before, left, met, right);
    }

    /// <summary>New edges run from these corners from now on. Nothing is left in outlines of two corners or of a single place.</summary>
    Corner[] Started(params Corner[] changed)
    {
        foreach (var corner in changed)
        {
            corner.Since = now;
            if (!corners.Contains(corner))
                corners.Add(corner);
        }
        foreach (var corner in changed.Where(c => !c.Gone))
        {
            var (x, y) = corner.At(now);
            bool Here(Corner c) => c.At(now) is var p && Math.Abs(p.X - x) < Nothing && Math.Abs(p.Y - y) < Nothing;
            var other = corner.Next;
            while (other != corner && Here(other))
                other = other.Next;
            if (other != corner && corner.Next.Next != corner)
                continue;
            for (; !other.Gone; other = other.Next)
            {
                End(other);
                other.Gone = true;
            }
        }
        return changed;
    }
}
