using System.Text;

namespace FreeSlate.Pdf;

/// <summary>An area with straight sides that bulges everywhere outwards, its corners counterclockwise where up is the
/// second coordinate.</summary>
sealed class ConvexArea
{
    internal readonly (double X,double Y)[] Corners;

    ConvexArea((double X,double Y)[] corners) => Corners = corners;

    /// <summary>The smallest one around some points. None if they lie on a line.</summary>
    internal static ConvexArea? Around(IEnumerable<(double X,double Y)> points)
    {
        var sorted = points.Distinct().OrderBy(p => p.X).ThenBy(p => p.Y).ToArray();
        if (sorted.Length < 3 || sorted.Any(p => !double.IsFinite(p.X+p.Y))) return null;
        var hull = new List<(double X,double Y)>();
        for (int side = 0; side < 2; side++)
        {
            int floor = hull.Count+1;
            foreach (var p in sorted)
            {
                while (hull.Count > floor && Turn(hull[^2],hull[^1],p) <= 0) hull.RemoveAt(hull.Count-1);
                hull.Add(p);
            }
            hull.RemoveAt(hull.Count-1);
            Array.Reverse(sorted);
        }
        var area = new ConvexArea(hull.ToArray());
        return hull.Count >= 3 && area.Size > 0 ? area : null;
    }

    static double Turn((double X,double Y) a,(double X,double Y) b,(double X,double Y) c) => (b.X-a.X)*(c.Y-a.Y)-(b.Y-a.Y)*(c.X-a.X);

    internal double Size => Measure(Corners);

    static double Measure(IReadOnlyList<(double X,double Y)> corners)
    {
        double sum = 0;
        for (int i = 0; i < corners.Count; i++)
        {
            var (a,b) = (corners[i],corners[(i+1)%corners.Count]);
            sum += (a.X-corners[0].X)*(b.Y-corners[0].Y)-(b.X-corners[0].X)*(a.Y-corners[0].Y);
        }
        return Math.Abs(sum)/2;
    }

    internal ConvexArea? Mapped(Html.Matrix m) => Around(Corners.Select(m.Map));

    internal (double X,double Y,double R,double T) Box
    {
        get
        {
            var box = ContentTrace.Nothing;
            foreach (var (x,y) in Corners) box = ContentTrace.Around(box,x,y);
            return box;
        }
    }

    /// <summary>A side as the point it begins at and the direction that leads out of the area.</summary>
    internal (double X,double Y,double OutX,double OutY) Side(int i)
    {
        var (a,b) = (Corners[i],Corners[(i+1)%Corners.Length]);
        double x = b.Y-a.Y, y = a.X-b.X, length = Math.Sqrt(x*x+y*y);
        return (a.X,a.Y,x/length,y/length);
    }

    /// <summary>How far a point lies outside. Inside it is less than zero: the way to the next side.</summary>
    internal double Outside((double X,double Y) p)
    {
        double far = double.MinValue;
        for (int i = 0; i < Corners.Length; i++)
        {
            var (x,y,outX,outY) = Side(i);
            far = Math.Max(far,(p.X-x)*outX+(p.Y-y)*outY);
        }
        return far;
    }

    IReadOnlyList<(double X,double Y)> Inside(ConvexArea other)
    {
        IReadOnlyList<(double X,double Y)> left = Corners;
        for (int i = 0; i < other.Corners.Length && left.Count >= 3; i++)
        {
            var (x,y,outX,outY) = other.Side(i);
            left = Behind(left,p => (p.X-x)*outX+(p.Y-y)*outY);
        }
        return left;
    }

    /// <summary>How much the area has in common with another one.</summary>
    internal double Shared(ConvexArea other) => Inside(other) is { Count:>=3 } left ? Measure(left) : 0;

    /// <summary>What the area has in common with another one.</summary>
    internal ConvexArea? Common(ConvexArea other) => Inside(other) is { Count:>=3 } left ? Around(left) : null;

    /// <summary>What the area has besides another one, in several parts if need be.</summary>
    internal List<ConvexArea> Beside(ConvexArea other)
    {
        var result = new List<ConvexArea>();
        IReadOnlyList<(double X,double Y)> left = Corners;
        for (int i = 0; i < other.Corners.Length && left.Count >= 3; i++)
        {
            var (x,y,outX,outY) = other.Side(i);
            if (Behind(left,p => -((p.X-x)*outX+(p.Y-y)*outY)) is { Count:>=3 } part && Around(part) is { } own) result.Add(own);
            left = Behind(left,p => (p.X-x)*outX+(p.Y-y)*outY);
        }
        return result;
    }

    /// <summary>Whether it is a box whose sides go across and down.</summary>
    internal bool Upright => Corners.Length == 4 && Enumerable.Range(0,4).All(i => Corners[i] is var a && Corners[(i+1)%4] is var b && (Math.Abs(a.X-b.X) < 1e-3 || Math.Abs(a.Y-b.Y) < 1e-3));

    /// <summary>The area without a margin along its sides. None if nothing is left.</summary>
    internal ConvexArea? Without(double margin)
    {
        IReadOnlyList<(double X,double Y)> left = Corners;
        for (int i = 0; i < Corners.Length && left.Count >= 3; i++)
        {
            var (x,y,outX,outY) = Side(i);
            left = Behind(left,p => (p.X-x)*outX+(p.Y-y)*outY+margin);
        }
        return left.Count < 3 ? null : Around(left);
    }

    /// <summary>The area with a margin along its sides.</summary>
    internal ConvexArea With(double margin)
    {
        var corners = new (double X,double Y)[Corners.Length];
        for (int i = 0; i < corners.Length; i++)
        {
            // Where the two sides that meet here do so once they have been moved.
            var (a,b) = (Side((i+corners.Length-1)%corners.Length),Side(i));
            double turn = a.OutX*b.OutY-a.OutY*b.OutX;
            var (x,y) = Corners[i];
            corners[i] = Math.Abs(turn) < 1e-9 ? (x+b.OutX*margin,y+b.OutY*margin) : (x+margin*(b.OutY-a.OutY)/turn,y+margin*(a.OutX-b.OutX)/turn);
        }
        return new(corners);
    }

    static List<(double X,double Y)> Behind(IReadOnlyList<(double X,double Y)> corners,Func<(double X,double Y),double> outside)
    {
        var kept = new List<(double X,double Y)>();
        for (int k = 0; k < corners.Count; k++)
        {
            var (a,b) = (corners[k],corners[(k+1)%corners.Count]);
            double from = outside(a), to = outside(b);
            if (from <= 0) kept.Add(a);
            if (!(from < 0 && to > 0 || from > 0 && to < 0)) continue;
            double t = from/(from-to);
            kept.Add((a.X+(b.X-a.X)*t,a.Y+(b.Y-a.Y)*t));
        }
        return kept;
    }
}

/// <summary>A straight line or a curve with two control points.</summary>
readonly record struct PathPiece((double X,double Y) A,(double X,double Y) B,(double X,double Y) C,(double X,double Y) D,bool Curve)
{
    internal static PathPiece Line((double X,double Y) a,(double X,double Y) b) => new(a,a,b,b,false);

    static (double X,double Y) Between((double X,double Y) a,(double X,double Y) b,double t) => (a.X+(b.X-a.X)*t,a.Y+(b.Y-a.Y)*t);

    internal (double X,double Y) At(double t)
    {
        if (!Curve) return t == 1 ? D : Between(A,D,t);
        var (ab,bc,cd) = (Between(A,B,t),Between(B,C,t),Between(C,D,t));
        return t == 1 ? D : Between(Between(ab,bc,t),Between(bc,cd,t),t);
    }

    /// <summary>The direction at a place, of length one, or nothing for a piece that is only a point.</summary>
    internal (double X,double Y) Heading(double t)
    {
        foreach (var (from,to) in Curve ? new[] { Slope(t),(A,C),(B,D),(A,D) } : [(A,D)])
        {
            double x = to.X-from.X, y = to.Y-from.Y, length = Math.Sqrt(x*x+y*y);
            if (length > 1e-12) return (x/length,y/length);
        }
        return (0,0);
    }

    ((double X,double Y) From,(double X,double Y) To) Slope(double t)
    {
        var (ab,bc,cd) = (Between(A,B,t),Between(B,C,t),Between(C,D,t));
        return (Between(ab,bc,t),Between(bc,cd,t));
    }

    /// <summary>The part between two places.</summary>
    internal PathPiece Part(double from,double to)
    {
        if (from <= 0 && to >= 1) return this;
        if (!Curve) return Line(At(from),At(to));
        var piece = this;
        if (to < 1)
        {
            var (ab,bc,cd) = (Between(A,B,to),Between(B,C,to),Between(C,D,to));
            var (abc,bcd) = (Between(ab,bc,to),Between(bc,cd,to));
            piece = new(A,ab,abc,Between(abc,bcd,to),true);
        }
        if (from <= 0) return piece;
        double t = from/to;
        {
            var (ab,bc,cd) = (Between(piece.A,piece.B,t),Between(piece.B,piece.C,t),Between(piece.C,piece.D,t));
            var (abc,bcd) = (Between(ab,bc,t),Between(bc,cd,t));
            return new(Between(abc,bcd,t),bcd,cd,piece.D,true);
        }
    }

    internal double Length
    {
        get
        {
            if (!Curve) return Math.Sqrt((D.X-A.X)*(D.X-A.X)+(D.Y-A.Y)*(D.Y-A.Y));
            double sum = 0;
            var before = A;
            for (int i = 1; i <= 64; i++)
            {
                var next = At(i/64d);
                sum += Math.Sqrt((next.X-before.X)*(next.X-before.X)+(next.Y-before.Y)*(next.Y-before.Y));
                before = next;
            }
            return sum;
        }
    }

    /// <summary>The places at which the piece passes through a line.</summary>
    /// <param name="side">How far a point lies from the line, on one side of it below zero.</param>
    internal List<double> Crossings(Func<(double X,double Y),double> side)
    {
        var result = new List<double>();
        double a = side(A), b = side(B), c = side(C), d = side(D);
        if (!Curve)
        {
            if (a < 0 && d > 0 || a > 0 && d < 0) result.Add(a/(a-d));
            return result;
        }
        // The distance is a polynomial of the third degree. Between its turning points it can pass zero only once.
        double Value(double t) => (1-t)*(1-t)*(1-t)*a+3*t*(1-t)*(1-t)*b+3*t*t*(1-t)*c+t*t*t*d;
        var turns = new List<double> { 0 };
        double square = d-3*c+3*b-a, half = c-2*b+a, last = b-a, root = half*half-square*last;
        if (Math.Abs(square) < 1e-12*(Math.Abs(half)+Math.Abs(last))) turns.Add(-last/(2*half));
        else if (root >= 0) turns.AddRange([(-half-Math.Sqrt(root))/square,(-half+Math.Sqrt(root))/square]);
        turns.RemoveAll(t => !(t >= 0 && t < 1));
        turns.Add(1);
        turns.Sort();
        for (int i = 1; i < turns.Count; i++)
        {
            double low = turns[i-1], high = turns[i], before = Value(low), after = Value(high);
            if (!(before < 0 && after > 0 || before > 0 && after < 0)) continue;
            for (int k = 0; k < 60; k++)
            {
                double middle = (low+high)/2;
                if (Value(middle) < 0 == before < 0) low = middle;
                else high = middle;
            }
            result.Add((low+high)/2);
        }
        return result;
    }
}

/// <summary>One of the figures of a path (8.5.2).</summary>
sealed record PathFigure(List<PathPiece> Pieces,bool Closed)
{
    internal (double X,double Y,double R,double T) Box
    {
        get
        {
            var box = ContentTrace.Nothing;
            foreach (var p in Pieces)
            {
                box = ContentTrace.Around(ContentTrace.Around(box,p.A.X,p.A.Y),p.D.X,p.D.Y);
                if (p.Curve) box = ContentTrace.Around(ContentTrace.Around(box,p.B.X,p.B.Y),p.C.X,p.C.Y);
            }
            return box;
        }
    }

    internal static bool Meet((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) => a.X < b.R && b.X < a.R && a.Y < b.T && b.Y < a.T;
}

/// <summary>Takes areas out of paths. What is left of a filled path are figures again whose sides follow the area, what is left of
/// a line are the lines outside.</summary>
static class PathCutting
{
    /// <summary>The surfaces a path fills, or parts of them, as far as they are easy to tell. None if it fills anything else.</summary>
    internal static List<ConvexArea>? Surfaces(StringBuilder path,Html.Matrix ctm,bool evenOdd)
    {
        // Who draws a drawing covers nothing on purpose.
        if (path.Length is 0 or > 1000) return null;
        var figures = new List<(ConvexArea Area,bool Turned)>();
        var ends = new List<(double X,double Y)>();
        var all = new List<(double X,double Y)>();
        bool fine = true;
        foreach (var piece in Metafiles.PathData.Read(path.ToString(),ctm))
        {
            if (piece.Kind == 'M') Finish();
            if (piece.Kind == 'Z') continue;
            all.Add(piece.First);
            if (piece.Kind == 'C') all.AddRange([piece.Second,piece.End]);
            ends.Add(piece.Kind == 'C' ? piece.End : piece.First);
        }
        Finish();
        if (!fine || figures.Count is 0 or > 24) return null;
        // 8.5.3.3. Where figures lie over each other they can make a hole.
        if (figures.Count > 1 && (evenOdd || figures.Exists(f => f.Turned != figures[0].Turned)))
            for (int i = 0; i < figures.Count; i++)
                for (int k = 0; k < i; k++)
                    if (PathFigure.Meet(figures[i].Area.Box,figures[k].Area.Box)) return null;
        return figures.ConvertAll(f => f.Area);

        // A figure without any dent is filled at least between the points on its outline.
        void Finish()
        {
            if (ends.Count > 2 && ConvexArea.Around(all) is { } hull)
            {
                double size = Turned(all);
                fine &= Math.Abs(Math.Abs(size)-hull.Size) <= 1e-6*hull.Size+1e-9;
                if (fine && ConvexArea.Around(ends) is { } area) figures.Add((area,size < 0));
            }
            ends.Clear();
            all.Clear();
        }

        static double Turned(List<(double X,double Y)> points)
        {
            double sum = 0;
            for (int i = 0; i < points.Count; i++)
            {
                var (a,b) = (points[i],points[(i+1)%points.Count]);
                sum += (a.X-points[0].X)*(b.Y-points[0].Y)-(b.X-points[0].X)*(a.Y-points[0].Y);
            }
            return sum/2;
        }
    }

    /// <summary>The figures of the operators that make a path.</summary>
    internal static List<PathFigure> Figures(IEnumerable<ContentOperation> operations)
    {
        var figures = new List<PathFigure>();
        List<PathPiece>? pieces = null;
        (double X,double Y) start = (0,0), pen = (0,0);
        void Finish(bool closed)
        {
            if (pieces == null) return;
            if (pieces.Count == 0)
            {
                // A point that is closed is drawn by round ends. A move alone is nothing.
                if (closed) figures.Add(new([PathPiece.Line(start,start)],true));
            }
            else figures.Add(new(pieces,closed));
            pieces = null;
        }
        foreach (var op in operations)
        {
            double N(int i) => i < op.Operands.Length && op.Operands[i] is double n ? n : 0;
            switch (op.Name)
            {
                case "m":
                    Finish(false);
                    pen = start = (N(0),N(1));
                    pieces = [];
                    break;
                case "l": To(PathPiece.Line(pen,(N(0),N(1)))); break;
                case "c": To(new(pen,(N(0),N(1)),(N(2),N(3)),(N(4),N(5)),true)); break;
                case "v": To(new(pen,pen,(N(0),N(1)),(N(2),N(3)),true)); break;
                case "y": To(new(pen,(N(0),N(1)),(N(2),N(3)),(N(2),N(3)),true)); break;
                case "h":
                    Finish(true);
                    pen = start;
                    break;
                case "re":
                    Finish(false);
                    var (x,y,r,t) = (N(0),N(1),N(0)+N(2),N(1)+N(3));
                    figures.Add(new([PathPiece.Line((x,y),(r,y)),PathPiece.Line((r,y),(r,t)),PathPiece.Line((r,t),(x,t)),PathPiece.Line((x,t),(x,y))],true));
                    pen = start = (x,y);
                    break;
            }
        }
        Finish(false);
        return figures;

        void To(PathPiece piece)
        {
            if (pieces == null)
            {
                pieces = [];
                start = pen;
            }
            pieces.Add(piece);
            pen = piece.D;
        }
    }

    /// <summary>What a fill leaves of figures outside of an area. Every other point keeps its winding number, so both rules for
    /// the inside still give the same.</summary>
    internal static List<PathFigure> Outside(List<PathFigure> figures,ConvexArea area)
    {
        var result = new List<PathFigure>();
        var bounds = area.Box;
        foreach (var figure in figures)
        {
            if (!PathFigure.Meet(figure.Box,bounds))
            {
                result.Add(figure);
                continue;
            }
            var ring = Ring(figure);
            // What lies outside, and whether something is missing before it.
            var kept = new List<(PathPiece Piece,bool Gap)>();
            bool gap = false, whole = true;
            foreach (var piece in ring)
                foreach (var (from,to,inside) in Parts(piece,area))
                {
                    if (!inside) kept.Add((piece.Part(from,to),gap));
                    gap = inside;
                    whole &= !inside;
                }
            if (whole)
            {
                result.Add(figure);
                Loops(Winding(ring,Middle(area)));
                continue;
            }
            if (kept.Count == 0) continue;
            if (gap) kept[0] = (kept[0].Piece,true);
            // Instead of through the area the way leads along its edge, at first always clockwise. The other way makes the
            // figure go around the area once more.
            var ways = kept.Select((k,i) => k.Gap ? Along(kept[(i+kept.Count-1)%kept.Count].Piece.D,k.Piece.A,area,false) : []).ToArray();
            int turns = Winding(Joined(),Middle(area));
            for (int i = 0; i < ways.Length && turns < 0; i++)
                if (kept[i].Gap && Along(kept[(i+kept.Count-1)%kept.Count].Piece.D,kept[i].Piece.A,area,true) is { Count:>0 } other && ways[i].Count != 0)
                {
                    ways[i] = other;
                    turns = Winding(Joined(),Middle(area));
                }
            result.Add(new(Joined(),true));
            Loops(turns);

            List<PathPiece> Joined() => kept.SelectMany((k,i) => ways[i].Append(k.Piece)).ToList();

            // The area becomes a hole, as often as the figure goes around it.
            void Loops(int around)
            {
                var corners = around > 0 ? area.Corners.Reverse().ToArray() : area.Corners;
                for (int i = 0; i < Math.Min(Math.Abs(around),64); i++)
                    result.Add(new(corners.Select((c,n) => PathPiece.Line(c,corners[(n+1)%corners.Length])).ToList(),true));
            }
        }
        return result;
    }

    // 8.5.3.3. What is not closed is filled as if it was.
    static List<PathPiece> Ring(PathFigure figure) => figure.Pieces is var pieces && pieces[^1].D != pieces[0].A ? [..pieces,PathPiece.Line(pieces[^1].D,pieces[0].A)] : pieces;

    // The way from one point on the edge of an area to another one.
    static List<PathPiece> Along((double X,double Y) from,(double X,double Y) to,ConvexArea area,bool counterclockwise)
    {
        var corners = area.Corners;
        var points = new List<(double X,double Y)> { from };
        if (from != to)
        {
            double begin = Place(from), end = Place(to);
            if (counterclockwise)
            {
                if (end < begin) end += corners.Length;
                for (int i = (int)Math.Floor(begin)+1; i < end; i++) points.Add(corners[i%corners.Length]);
            }
            else
            {
                if (end >= begin) end -= corners.Length;
                for (int i = (int)Math.Ceiling(begin)-1; i > end; i--) points.Add(corners[(i+corners.Length)%corners.Length]);
            }
            points.Add(to);
        }
        return points.Zip(points.Skip(1)).Where(p => p.First != p.Second).Select(p => PathPiece.Line(p.First,p.Second)).ToList();

        // The number of the side, and which part of it lies before the point.
        double Place((double X,double Y) p)
        {
            double best = double.MaxValue, place = 0;
            for (int i = 0; i < corners.Length; i++)
            {
                var (a,b) = (corners[i],corners[(i+1)%corners.Length]);
                double x = b.X-a.X, y = b.Y-a.Y, t = Math.Clamp(((p.X-a.X)*x+(p.Y-a.Y)*y)/(x*x+y*y),0,1);
                double away = Math.Pow(a.X+x*t-p.X,2)+Math.Pow(a.Y+y*t-p.Y,2);
                if (away < best) (best,place) = (away,i+t);
            }
            return place;
        }
    }

    // The parts of a piece between the lines on which the sides of an area lie, and whether they are in the area.
    static List<(double From,double To,bool Inside)> Parts(PathPiece piece,ConvexArea area)
    {
        var places = new List<double> { 0,1 };
        for (int i = 0; i < area.Corners.Length; i++)
        {
            var (x,y,outX,outY) = area.Side(i);
            places.AddRange(piece.Crossings(p => (p.X-x)*outX+(p.Y-y)*outY));
        }
        places.Sort();
        // What only runs along a side is outside.
        double edge = -1e-9*(1+area.Corners.Max(c => Math.Max(Math.Abs(c.X),Math.Abs(c.Y))));
        var parts = new List<(double From,double To,bool Inside)>();
        for (int i = 1; i < places.Count; i++)
        {
            if (!(places[i] > places[i-1])) continue;
            bool inside = area.Outside(piece.At((places[i-1]+places[i])/2)) < edge;
            if (parts.Count != 0 && parts[^1].Inside == inside) parts[^1] = (parts[^1].From,places[i],inside);
            else parts.Add((places[i-1],places[i],inside));
        }
        return parts;
    }

    static (double X,double Y) Middle(ConvexArea area) => (area.Corners.Average(c => c.X),area.Corners.Average(c => c.Y));

    /// <summary>The part of a line that lies inside of an area.</summary>
    internal static (double From,double To)? Through((double X,double Y) a,(double X,double Y) b,ConvexArea area)
    {
        double from = 0, to = 1;
        for (int i = 0; i < area.Corners.Length; i++)
        {
            var (x,y,outX,outY) = area.Side(i);
            double start = (a.X-x)*outX+(a.Y-y)*outY, end = (b.X-x)*outX+(b.Y-y)*outY;
            if (start >= 0 && end >= 0) return null;
            if (start > 0) from = Math.Max(from,start/(start-end));
            else if (end > 0) to = Math.Min(to,start/(start-end));
        }
        return to > from || a == b ? (from,to) : null;
    }

    // How often closed pieces go around a point, counterclockwise.
    static int Winding(List<PathPiece> ring,(double X,double Y) at)
    {
        double sum = 0;
        foreach (var piece in ring)
        {
            int steps = piece.Curve ? 32 : 1;
            var before = piece.A;
            for (int i = 1; i <= steps; i++)
            {
                var next = piece.At(i/(double)steps);
                double ax = before.X-at.X, ay = before.Y-at.Y, bx = next.X-at.X, by = next.Y-at.Y;
                sum += Math.Atan2(ax*by-ay*bx,ax*bx+ay*by);
                before = next;
            }
        }
        return (int)Math.Round(sum/(2*Math.PI));
    }

    /// <summary>The lines that are left where both of their borders lie inside of an area, with the way along the figure at
    /// which each of them begins.</summary>
    /// <param name="half">Half the width of the pen.</param>
    /// <param name="dashed">Whether it matters where a line begins.</param>
    /// <param name="changed">Whether anything has been taken away.</param>
    internal static List<(PathFigure Figure,double Start)> Lines(PathFigure figure,double half,ConvexArea area,bool dashed,out bool changed)
    {
        var result = new List<(PathFigure,double)>();
        changed = false;
        double way = 0, begin = 0;
        List<PathPiece>? open = null;
        var pieces = figure.Pieces;
        if (figure.Closed && pieces[^1].D != pieces[0].A) pieces = [..pieces,PathPiece.Line(pieces[^1].D,pieces[0].A)];
        foreach (var piece in pieces)
        {
            double from = 0;
            foreach (var (start,end) in Covered(piece,half,area))
            {
                changed = true;
                if (start > from) Add(piece.Part(from,start),way+piece.Part(0,from).Length);
                Close();
                from = end;
            }
            if (from < 1) Add(from == 0 ? piece : piece.Part(from,1),way+(from == 0 ? 0 : piece.Part(0,from).Length));
            way += piece.Length;
        }
        Close();
        if (!changed) return [(figure,0)];
        // The last line of a closed figure goes on with the first one.
        if (figure.Closed && !dashed && result.Count > 1 && result[0] is var (first,at) && at == 0 && result[^1] is var (last,place) && last.Pieces[^1].D == first.Pieces[0].A)
        {
            result.RemoveAt(result.Count-1);
            result[0] = (new([..last.Pieces,..first.Pieces],false),place);
        }
        return result;

        void Add(PathPiece part,double at)
        {
            if (open == null) (open,begin) = ([],at);
            open.Add(part);
        }

        void Close()
        {
            if (open != null) result.Add((new(open,false),begin));
            open = null;
        }
    }

    // Where the line is covered with its whole width.
    static List<(double From,double To)> Covered(PathPiece piece,double half,ConvexArea area)
    {
        var result = new List<(double,double)>();
        if (piece.A == piece.D && !piece.Curve)
        {
            var (x,y) = piece.A;
            if (new[] { (x-half,y),(x+half,y),(x,y-half),(x,y+half) }.All(p => area.Outside(p) <= 0)) result.Add((0,1));
            return result;
        }
        if (!piece.Curve)
        {
            var (hx,hy) = piece.Heading(0);
            (double X,double Y) Aside((double X,double Y) p,double by) => (p.X-hy*by,p.Y+hx*by);
            if (Through(Aside(piece.A,half),Aside(piece.D,half),area) is var (a,b) && Through(Aside(piece.A,-half),Aside(piece.D,-half),area) is var (c,d) &&
                Math.Max(a,c) < Math.Min(b,d)) result.Add((Math.Max(a,c),Math.Min(b,d)));
            return result;
        }
        // Along a curve the borders have no simple form, so it is looked at in small steps.
        double Depth(double t)
        {
            var (x,y) = piece.At(t);
            var (hx,hy) = piece.Heading(t);
            return Math.Max(area.Outside((x-hy*half,y+hx*half)),area.Outside((x+hy*half,y-hx*half)));
        }
        const int steps = 48;
        double begin = -1, before = Depth(0);
        if (before <= 0) begin = 0;
        for (int i = 1; i <= steps; i++)
        {
            double t = i/(double)steps, after = Depth(t);
            if (after <= 0 != before <= 0)
            {
                double low = (i-1)/(double)steps, high = t;
                for (int k = 0; k < 40; k++)
                {
                    double middle = (low+high)/2;
                    if (Depth(middle) <= 0 == before <= 0) low = middle;
                    else high = middle;
                }
                if (after <= 0) begin = high;
                else result.Add((begin,low));
            }
            before = after;
        }
        if (before <= 0) result.Add((begin,1));
        return result;
    }

    /// <summary>Whether a line with its width reaches into an area.</summary>
    internal static bool Reaches(PathFigure figure,double half,ConvexArea area)
    {
        var box = figure.Box;
        if (!PathFigure.Meet((box.X-half,box.Y-half,box.R+half,box.T+half),area.Box)) return false;
        foreach (var piece in figure.Closed && figure.Pieces[^1].D != figure.Pieces[0].A ? figure.Pieces.Append(PathPiece.Line(figure.Pieces[^1].D,figure.Pieces[0].A)) : figure.Pieces)
        {
            int steps = piece.Curve ? 32 : 1;
            for (int i = 0; i < steps; i++)
            {
                var part = piece.Part(i/(double)steps,(i+1)/(double)steps);
                var (hx,hy) = part.Heading(.5);
                if (hx == 0 && hy == 0) hx = 1;
                double w = Math.Max(half,1e-6), along = part.A == part.D ? w : 0;
                var strip = ConvexArea.Around([(part.A.X-hy*w-hx*along,part.A.Y+hx*w-hy*along),(part.A.X+hy*w-hx*along,part.A.Y-hx*w-hy*along),
                    (part.D.X-hy*w+hx*along,part.D.Y+hx*w+hy*along),(part.D.X+hy*w+hx*along,part.D.Y-hx*w+hy*along)]);
                if (strip?.Shared(area) > 0) return true;
            }
        }
        return false;
    }

    /// <summary>Whether figures that are filled together cover a part of an area, or have an edge there.</summary>
    internal static bool Covers(List<PathFigure> figures,ConvexArea area,bool evenOdd)
    {
        var bounds = area.Box;
        int turns = 0;
        foreach (var figure in figures)
        {
            if (!PathFigure.Meet(figure.Box,bounds)) continue;
            var ring = Ring(figure);
            if (ring.Any(p => Parts(p,area).Exists(part => part.Inside))) return true;
            turns += Winding(ring,Middle(area));
        }
        return evenOdd ? turns%2 != 0 : turns != 0;
    }

    /// <summary>Whether figures that are filled together show anything in an area. Edges do not count that lie on one another
    /// and lead in opposite directions, as they do where two areas that were taken out overlap.</summary>
    internal static bool Paints(List<PathFigure> figures,ConvexArea area,bool evenOdd)
    {
        var rings = figures.Where(f => PathFigure.Meet(f.Box,area.Box)).Select(Ring).ToList();
        bool Painted((double X,double Y) at) => rings.Sum(r => Winding(r,at)) is var turns && (evenOdd ? turns%2 != 0 : turns != 0);
        if (Painted(Middle(area))) return true;
        double aside = Math.Sqrt(area.Size)*.01;
        foreach (var piece in rings.SelectMany(r => r))
            foreach (var (from,to,inside) in Parts(piece,area))
                foreach (double t in inside ? new[] { .2,.5,.8 } : [])
                {
                    double at = from+(to-from)*t;
                    var (x,y) = piece.At(at);
                    var (hx,hy) = piece.Heading(at);
                    foreach (int side in new[] { -1,1 })
                        if ((x-side*aside*hy,y+side*aside*hx) is var beside && area.Outside(beside) < 0 && Painted(beside)) return true;
                }
        return false;
    }

    internal static void Append(StringBuilder program,IEnumerable<PathFigure> figures)
    {
        foreach (var figure in figures)
        {
            var pieces = figure.Pieces;
            Point(pieces[0].A,"m");
            for (int i = 0; i < pieces.Count; i++)
            {
                var piece = pieces[i];
                if (piece.Curve)
                {
                    program.Append(PageOverlay.Numbers(piece.B.X,piece.B.Y,piece.C.X,piece.C.Y,piece.D.X,piece.D.Y)).Append(" c\n");
                    continue;
                }
                // The way back to the beginning is what closing the figure draws.
                if (!figure.Closed || i+1 < pieces.Count || piece.D != pieces[0].A || pieces.Count == 1) Point(piece.D,"l");
            }
            if (figure.Closed) program.Append("h\n");
        }

        void Point((double X,double Y) p,string name) => program.Append(PageOverlay.Numbers(p.X,p.Y)).Append(' ').Append(name).Append('\n');
    }
}
