using System.Globalization;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // A row consists of half-open intervals on the subpixel lattice. Keep
    // geometry independent of colour so a clip or knockout is reusable even
    // when the process values cannot be represented on an RGB canvas.
    sealed record Coverage(int Top, int[][] Lines)
    {
        public int[] At(int row) => (uint)(row-Top) < Lines.Length ? Lines[row-Top] : [];
    }

    sealed class CoverageBuilder(Interpreter owner, int width, int height, int samples)
    {
        readonly record struct Point(double X, double Y)
        {
            public static Point operator +(Point a, Point b) => new(a.X+b.X,a.Y+b.Y);
            public static Point operator -(Point a, Point b) => new(a.X-b.X,a.Y-b.Y);
            public static Point operator *(Point a, double v) => new(a.X*v,a.Y*v);
            public double Length => double.Hypot(X,Y);
            public Point Perp => new(-Y,X);
            public double Cross(Point b) => X*b.Y-Y*b.X;
            public Point Map(Matrix m) => new(m.A*X+m.C*Y+m.E,m.B*X+m.D*Y+m.F);
        }

        readonly record struct Edge(double X, double Y, double Delta, int First, int Last, int Sign);
        readonly List<Edge> edges = [];
        int min = int.MaxValue, max;
        bool evenOdd;
        Matrix transform;
        double scale;

        static int Centre(double v, int maximum) => (int)Math.Clamp(Math.Ceiling(v-.5),0,maximum);

        void EdgeTo(Point a, Point b)
        {
            if (a.Y == b.Y) return;
            int sign = a.Y < b.Y ? 1 : -1;
            if (sign < 0) (a,b) = (b,a);
            int first = Centre(a.Y,height), last = Centre(b.Y,height);
            if (first == last) return;
            if (edges.Count >= 1_000_000) throw new InvalidDataException("PDF component outline limit.");
            double slope = (b.X-a.X)/(b.Y-a.Y);
            if (!double.IsFinite(slope+a.X+a.Y)) throw new InvalidDataException("PDF component edge out of range.");
            edges.Add(new(a.X,a.Y,slope,first,last,sign));
            min = Math.Min(min,first);
            max = Math.Max(max,last);
            owner.CompositeBytes(40);
        }

        public Coverage Finish()
        {
            if (min >= max) return new(0,[]);
            int[][] rows = new int[max-min][];
            owner.CompositeBytes(rows.Length*8L);
            owner.CompositeCost((long)edges.Count*rows.Length);
            var events = new List<(double X,int Sign)>();
            var spans = new List<int>();
            for (int row = min; row < max; row++)
            {
                events.Clear();
                spans.Clear();
                foreach (var e in edges)
                {
                    if (row < e.First || row >= e.Last) continue;
                    events.Add((e.X+(row+.5-e.Y)*e.Delta,e.Sign));
                }
                events.Sort();
                int winding = 0, left = 0;
                foreach (var (x,sign) in events)
                {
                    bool inside = winding != 0;
                    winding = evenOdd ? 1-winding : winding+sign;
                    int at = Centre(x,width);
                    if (!inside) left = at;
                    else if (winding == 0 && at > left)
                    {
                        if (spans.Count != 0 && spans[^1] == left) spans[^1] = at;
                        else { spans.Add(left); spans.Add(at); }
                    }
                }
                owner.CompositeBytes(24L+spans.Count*4L);
                rows[row-min] = spans.ToArray();
            }
            return new(min,rows);
        }

        public void Add(VectorGeometry shape, Matrix viewport, VectorPen? stroke = null)
        {
            evenOdd |= shape.EvenOdd && stroke == null;
            transform = Matrix.Scale(samples,samples).Then(viewport).Then(shape.Transform);
            scale = Math.Max(1e-12,Math.Abs(transform.A)+Math.Abs(transform.B)+Math.Abs(transform.C)+Math.Abs(transform.D));
            var data = shape.PathData(viewport);
            var line = new List<Point>();
            int i = 0;
            void Skip()
            {
                while (i < data.Length && data[i] is ' ' or ',' or '\t' or '\r' or '\n') i++;
            }
            double Number()
            {
                Skip();
                int start = i;
                if (i < data.Length && data[i] is '-' or '+') i++;
                while (i < data.Length && (char.IsAsciiDigit(data[i]) || data[i] == '.')) i++;
                if (i < data.Length && data[i] is 'e' or 'E')
                {
                    i++;
                    if (i < data.Length && data[i] is '-' or '+') i++;
                    while (i < data.Length && char.IsAsciiDigit(data[i])) i++;
                }
                if (!double.TryParse(data.AsSpan(start,i-start),NumberStyles.Float,CultureInfo.InvariantCulture,out double v) ||
                    !double.IsFinite(v)) throw new InvalidDataException("Invalid PDF component outline.");
                return v;
            }

            Point current = default, origin = default;
            Point Pair(bool relative) => new Point(Number(),Number()) + (relative ? current : default);
            void Send(bool closed)
            {
                if (line.Count > 1)
                {
                    if (stroke != null)
                    {
                        var saved = (transform,scale);
                        Stroke(line,closed,stroke);
                        (transform,scale) = saved;
                    }
                    else
                    {
                        Point a = line[^1].Map(transform);
                        foreach (var p in line)
                        {
                            Point b = p.Map(transform);
                            EdgeTo(a,b);
                            a = b;
                        }
                    }
                }
                line.Clear();
            }
            void Curve(Point a, Point b, Point c, Point d, int depth)
            {
                owner.CompositeCost(1);
                var chord = (d-a)*(1d/3);
                if (Math.Max((b-a-chord).Length,(d-c-chord).Length)*scale < .125)
                {
                    line.Add(d);
                    return;
                }
                if (depth >= 24 || line.Count >= 1_000_000)
                    throw new InvalidDataException("PDF component curve subdivision limit.");
                var ab = (a+b)*.5;
                var bc = (b+c)*.5;
                var cd = (c+d)*.5;
                var e = (ab+bc)*.5;
                var f = (bc+cd)*.5;
                var mid = (e+f)*.5;
                Curve(a,ab,e,mid,depth+1);
                Curve(mid,f,cd,d,depth+1);
            }

            char command = '\0';
            Skip();
            while (i < data.Length)
            {
                if (char.IsAsciiLetter(data[i])) command = data[i++];
                bool relative = char.IsLower(command);
                if (line.Count == 0) line.Add(current);
                if (line.Count >= 1_000_000) throw new InvalidDataException("PDF component contour limit.");
                switch (char.ToUpperInvariant(command))
                {
                    case 'M':
                        Send(false);
                        current = origin = Pair(relative);
                        line.Add(current);
                        command = relative ? 'l' : 'L';
                        break;
                    case 'L': line.Add(current = Pair(relative)); break;
                    case 'H': line.Add(current = current with { X = Number()+(relative ? current.X : 0) }); break;
                    case 'V': line.Add(current = current with { Y = Number()+(relative ? current.Y : 0) }); break;
                    case 'C':
                    {
                        Point b = Pair(relative), c = Pair(relative), d = Pair(relative);
                        Curve(current,b,c,d,0);
                        current = d;
                        break;
                    }
                    case 'Q':
                    {
                        Point b = Pair(relative), d = Pair(relative);
                        Curve(current,(current+b*2)*(1d/3),(d+b*2)*(1d/3),d,0);
                        current = d;
                        break;
                    }
                    case 'Z':
                        Send(true);
                        current = origin;
                        command = '\0';
                        break;
                    default: throw new InvalidDataException("Unknown PDF component path segment.");
                }
                Skip();
            }
            Send(false);
        }

        // Union all stroke pieces with the same winding. Dash lengths, joins
        // and caps are constructed in user space, then transformed together.
        void Polygon(ReadOnlySpan<Point> vertices)
        {
            double area = 0;
            Point a = vertices[^1];
            foreach (var b in vertices)
            {
                area += a.Cross(b);
                a = b;
            }
            if (area == 0) return;
            a = a.Map(transform);
            foreach (var p in vertices)
            {
                var b = p.Map(transform);
                if (area > 0) EdgeTo(a,b);
                else EdgeTo(b,a);
                a = b;
            }
        }

        void Disk(Point centre, double r)
        {
            int steps = (int)Math.Clamp(Math.Ceiling(Math.PI*Math.Sqrt(Math.Max(0,4*r*scale))),12,2048);
            owner.CompositeCost(steps);
            var vertices = new Point[steps];
            for (int j = 0; j < steps; j++)
            {
                var (sin,cos) = Math.SinCos(2*Math.PI*j/steps);
                vertices[j] = centre + new Point(cos,sin)*r;
            }
            Polygon(vertices);
        }

        void Stroke(List<Point> path, bool closed, VectorPen pen)
        {
            if (closed && path[0] != path[^1]) path.Add(path[0]);
            double r = pen.Width*.5;
            // 8.4.3.2 and 8.4.3.6. Even a cosmetic pen consumes its dash
            // array in user units. Only its envelope is a device pixel.
            bool cosmetic = r <= 0;
            Matrix user = transform;
            if (cosmetic)
            {
                transform = Matrix.Identity;
                scale = 1;
                r = samples*.5;
            }

            void Join(Point p, Point u, Point v)
            {
                if (pen.Join == 1) { Disk(p,r); return; }
                double turn = u.Cross(v);
                if (Math.Abs(turn) < 1e-12) return;
                double sign = turn > 0 ? -r : r;
                Point a = p+u.Perp*sign, b = p+v.Perp*sign;
                if (pen.Join == 0)
                {
                    Point intersection = a+u*((b-a).Cross(v)/turn);
                    if ((intersection-p).Length <= r*pen.Miter)
                    {
                        Polygon([p,a,intersection,b]);
                        return;
                    }
                }
                Polygon([p,a,b]);
            }

            void Cap(Point p, Point outward)
            {
                if (pen.Cap == 1) Disk(p,r);
                else if (pen.Cap == 2)
                {
                    Point normal = outward.Perp*r, end = p+outward*r;
                    Polygon([p-normal,end-normal,end+normal,p+normal]);
                }
            }

            void Paint(List<Point> run, bool loop)
            {
                if (cosmetic)
                    for (int i = 0; i < run.Count; i++) run[i] = run[i].Map(user);
                Point first = default, last = default;
                for (int i = 1; i < run.Count; i++)
                {
                    Point a = run[i-1], b = run[i], delta = b-a;
                    if (delta.Length == 0) continue;
                    Point u = delta*(1/delta.Length), n = u.Perp*r;
                    Polygon([a-n,b-n,b+n,a+n]);
                    if (first == default) first = u;
                    else Join(a,last,u);
                    last = u;
                }
                if (first == default)
                {
                    if (pen.Cap == 1 && run.Count != 0) Disk(run[0],r);
                }
                else if (loop) Join(run[0],last,first);
                else { Cap(run[0],first*(-1)); Cap(run[^1],last); }
            }

            if (pen.Dash.Length == 0 || path.TrueForAll(p => p == path[0]))
            {
                Paint(path,closed);
                return;
            }
            var dash = pen.Dash;
            int k = 0, budget = 1_000_000;
            double offset = pen.Offset;
            void Advance()
            {
                if (--budget < 0) throw new InvalidDataException("PDF component dash limit.");
                k = (k+1)%dash.Length;
            }
            while (offset > 0 && offset >= dash[k]) { offset -= dash[k]; Advance(); }
            double left = dash[k]-offset;
            List<Point>? run = null, initial = null;
            void End()
            {
                if (run == null) return;
                if (closed && initial == null && run[0] == path[0]) initial = run;
                else Paint(run,false);
                run = null;
            }
            for (int i = 1; i < path.Count; i++)
            {
                Point a = path[i-1], delta = path[i]-a;
                double length = delta.Length;
                if (length == 0) continue;
                double pos = 0;
                while (pos < length)
                {
                    owner.CompositeCost(1);
                    double amount = Math.Min(left,length-pos);
                    if ((k&1)==0)
                    {
                        run ??= [a + delta*(pos/length)];
                        run.Add(pos+amount >= length ? path[i] : a+delta*((pos+amount)/length));
                    }
                    else if (amount > 0) End();
                    left -= amount;
                    pos += amount;
                    if (left <= 0) { Advance(); left = dash[k]; }
                }
            }
            if (run != null && initial != null && run[^1] == initial[0])
            {
                run.AddRange(initial);
                initial = null;
            }
            if (run != null) Paint(run,closed && run[0] == run[^1]);
            if (initial != null) Paint(initial,false);
        }
    }
}
