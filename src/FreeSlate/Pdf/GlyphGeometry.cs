using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Check glyph programs in their own coordinate system. The font matrix
    // and a device-space clip would otherwise hide an undersized d1 box.
    sealed class GlyphGeometry(PdfFile file, double[] fontBox)
    {
        readonly record struct Point(double X, double Y);
        readonly record struct Bounds(double X, double Y, double R, double T)
        {
            public static Bounds Empty => new(double.PositiveInfinity, double.PositiveInfinity,
                double.NegativeInfinity, double.NegativeInfinity);
            public Bounds Add(Point p) => new(Math.Min(X,p.X), Math.Min(Y,p.Y), Math.Max(R,p.X), Math.Max(T,p.Y));
            public Bounds Intersect(Bounds b) => new(Math.Max(X,b.X), Math.Max(Y,b.Y), Math.Min(R,b.R), Math.Min(T,b.T));
            public bool Inside(Bounds b) => X >= b.X - 1e-6 && Y >= b.Y - 1e-6 && R <= b.R + 1e-6 && T <= b.T + 1e-6;
        }
        struct Pen
        {
            public Matrix Matrix;
            public int Flags;
            public double Width;
            public bool Dashed;
            public Bounds? Clip;
        }
        Pen state = new() { Matrix = Matrix.Identity };
        readonly Stack<Pen> stack = new();
        readonly List<double> splits = new(4);
        Point point, start;
        Bounds path = Bounds.Empty, strip = Bounds.Empty;
        Bounds? glyphBox;
        bool clipping;
        int segments;

        public void Parameters(Dict values)
        {
            if (file.Resolve(values.Get("LW")) is double w) { state.Width = w; state.Flags |= 1; }
            if (file.Resolve(values.Get("LC")) != null) state.Flags |= 2;
            if (file.Resolve(values.Get("LJ")) != null) state.Flags |= 4;
            if (file.Array(values.Get("D")) is [var pattern, _])
            {
                state.Flags |= 8;
                state.Dashed = file.Array(pattern).Length > 0;
            }
        }

        Point Map(Point p)
        {
            var m = state.Matrix;
            return new(m.A*p.X + m.C*p.Y + m.E, m.B*p.X + m.D*p.Y + m.F);
        }

        void Line(Point p)
        {
            path = path.Add(Map(point)).Add(Map(p));
            double x = p.X-point.X, y = p.Y-point.Y;
            if (state.Width > 0 && (x != 0 || y != 0))
            {
                // Both edges of the solid strip lie on the stroke for any
                // cap or join. Do not presume a miter beyond those edges.
                double r = state.Width / (2*Math.Sqrt(x*x+y*y));
                strip = strip.Add(Map(new(point.X-y*r, point.Y+x*r))).Add(Map(new(point.X+y*r,point.Y-x*r)))
                    .Add(Map(new(p.X-y*r,p.Y+x*r))).Add(Map(new(p.X+y*r,p.Y-x*r)));
            }
            point = p;
            segments++;
        }

        void Curve(Point p, Point q, Point end)
        {
            var a = Map(point);
            var b = Map(p);
            var c = Map(q);
            var d = Map(end);
            splits.Clear();
            VectorStrokeAdjustment.Extrema(a.X,b.X,c.X,d.X,splits);
            VectorStrokeAdjustment.Extrema(a.Y,b.Y,c.Y,d.Y,splits);
            path = path.Add(a).Add(d);
            foreach (double t in splits)
            {
                double u = 1-t;
                path = path.Add(new(u*u*u*a.X + 3*u*u*t*b.X + 3*u*t*t*c.X + t*t*t*d.X,
                    u*u*u*a.Y + 3*u*u*t*b.Y + 3*u*t*t*c.Y + t*t*t*d.Y));
            }
            point = end;
            segments += 2;
        }

        void Check(Bounds marks, Action<string,string,string> error)
        {
            if (state.Clip is { } clip) marks = marks.Intersect(clip);
            if (marks.X > marks.R || marks.Y > marks.T) return;
            if (glyphBox is { } b && !marks.Inside(b))
                error("9.6.5", "glyph.bounds", "The glyph extends beyond its declared d1 rectangle.");
            if (fontBox is [var x, var y, var r, var t] && (x != 0 || y != 0 || r != 0 || t != 0) &&
                !marks.Inside(new(Math.Min(x,r),Math.Min(y,t),Math.Max(x,r),Math.Max(y,t))))
                error("9.6.5", "glyph.fontBox", "The glyph extends beyond the nonzero FontBBox.");
        }

        public void Image(Dict image, Action<string,string,string> error)
        {
            // A mask may paint only a small fraction of its unit square.
            if (file.Resolve(image.Get("ImageMask")) is true || image.Get("Mask") != null ||
                image.Get("SMask") != null || image.Get("SMaskInData") != null) return;
            Check(Bounds.Empty.Add(Map(new(0,0))).Add(Map(new(0,1))).Add(Map(new(1,0))).Add(Map(new(1,1))),error);
        }

        public void Operator(string op, List<object?> args, Action<string,string,string> error)
        {
            double D(int i) => (double)args[i]!;
            Point P(int i) => new(D(i),D(i+1));
            switch (op)
            {
                case "d1":
                    glyphBox = new(D(2),D(3),D(4),D(5));
                    if (D(2)>D(4) || D(3)>D(5))
                        error("9.6.5","glyph.bounds","A d1 box orders its lower-left and upper-right coordinates.");
                    break;
                case "q": stack.Push(state); break;
                case "Q": if (stack.TryPop(out var outer)) state = outer; break;
                case "cm": state.Matrix = state.Matrix.Then(new(D(0),D(1),D(2),D(3),D(4),D(5))); break;
                case "w": state.Flags |= 1; state.Width = Math.Max(0,D(0)); break;
                case "J": state.Flags |= 2; break;
                case "j": state.Flags |= 4; break;
                case "d": state.Flags |= 8; state.Dashed = args[0] is object?[] { Length: > 0 }; break;
                case "m": point = start = P(0); break;
                case "l": Line(P(0)); break;
                case "h": Line(start); break;
                case "re":
                    point = start = P(0);
                    Line(new(D(0)+D(2),D(1)));
                    Line(new(D(0)+D(2),D(1)+D(3)));
                    Line(new(D(0),D(1)+D(3)));
                    Line(start);
                    break;
                case "c": Curve(P(0),P(2),P(4)); break;
                case "v": Curve(point,P(0),P(2)); break;
                case "y": Curve(P(0),P(2),P(2)); break;
                case "W" or "W*": clipping = true; break;
                case "f" or "F" or "f*" or "s" or "S" or "B" or "b" or "B*" or "b*" or "n":
                    if (op is "s" or "b" or "b*") Line(start);
                    if (op is "s" or "S" or "b" or "B" or "B*" or "b*")
                    {
                        if (state.Flags != 15 && (op == "S" || file.Version == "2.0"))
                            error("9.6.5","glyph.stroke","A glyph stroke must set width, cap, join and dash explicitly.");
                        if (!state.Dashed)
                        {
                            Check(path,error);
                            Check(strip,error);
                        }
                    }
                    if (op is not ("n" or "s" or "S") && segments > 1 && path.R>path.X && path.T>path.Y)
                        Check(path,error);
                    if (clipping) state.Clip = state.Clip?.Intersect(path) ?? path;
                    path = strip = Bounds.Empty;
                    segments = 0;
                    clipping = false;
                    break;
            }
        }
    }
}
