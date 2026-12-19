namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    sealed partial class ShadingCanvas
    {
        readonly record struct Edge(Point A, Point B, Point C, Point D)
        {
            public Edge Reversed => new(D,C,B,A);
        }

        // All patches in an edge-connected component share one subdivision.
        // Match actual control points as well as implicit continuation flags.
        sealed class PatchPlan(Point[] net, double[][] colors, int number)
        {
            public readonly Point[] Net = net;
            public readonly double[][] Colors = colors;
            public readonly int Number = number;
            public bool MayFold { get; private set; }
            public int Steps { get; private set; } = 1;
            PatchPlan? parent;
            int count = 1;

            public PatchPlan Root => parent == null ? this : parent = parent.Root;

            public void Connect(Dictionary<Edge,PatchPlan> edges)
            {
                void Register(Edge edge)
                {
                    if (!edges.TryGetValue(edge,out var previous) && !edges.TryGetValue(edge.Reversed,out previous))
                    {
                        edges[edge] = this;
                        return;
                    }
                    var a = Root;
                    var b = previous.Root;
                    if (a == b) return;
                    if (a.count < b.count) (a,b) = (b,a);
                    b.parent = a;
                    a.count += b.count;
                    a.Steps = Math.Max(a.Steps,b.Steps);
                }
                Register(new(Net[0],Net[1],Net[2],Net[3]));
                Register(new(Net[12],Net[13],Net[14],Net[15]));
                Register(new(Net[0],Net[4],Net[8],Net[12]));
                Register(new(Net[3],Net[7],Net[11],Net[15]));
            }

            // In a Bernstein basis the derivatives are convex combinations
            // of scaled finite differences. For a triangle spanning a square
            // of side h, the two barycentric parameter variances are <= h²/4.
            // Taylor's formula therefore bounds the Euclidean chord error by
            // h² (max|Suu| + 2 max|Suv| + max|Svv|) / 8 in raster pixels.
            public void Measure()
            {
                static double Length(Point p) => Math.Sqrt(p.X*p.X+p.Y*p.Y);
                double uu = 0, uv = 0, vv = 0;
                Span<Point> du = stackalloc Point[12];
                Span<Point> dv = stackalloc Point[12];
                int n = 0, m = 0;
                for (int j = 0; j < 4; j++)
                for (int i = 0; i < 4; i++)
                {
                    int k = j*4+i;
                    if (i < 3) du[n++] = Net[k+1]-Net[k];
                    if (j < 3) dv[m++] = Net[k+4]-Net[k];
                    if (i < 2) uu = Math.Max(uu,6*Length(Net[k+2]-Net[k+1]*2+Net[k]));
                    if (j < 2) vv = Math.Max(vv,6*Length(Net[k+8]-Net[k+4]*2+Net[k]));
                    if (i < 3 && j < 3) uv = Math.Max(uv,9*Length(Net[k+5]-Net[k+1]-Net[k+4]+Net[k]));
                }
                double required = 2*(uu+2*uv+vv); // 1/16 pixel
                if (!(required <= 2048*2048)) throw new InvalidDataException("PDF patch curvature limit.");
                while (Steps*Steps < required) Steps *= 2;

                // If all cross products have one sign, no two parameter
                // points can reverse their order along the other dimension.
                bool positive = false, negative = false;
                foreach (var a in du)
                foreach (var b in dv)
                {
                    double det = a.X*b.Y - a.Y*b.X;
                    positive |= det > 0;
                    negative |= det < 0;
                }
                MayFold = positive && negative;
            }

            public static Point[] ControlNet(Point[] p)
            {
                // In Tables 84 and 85 the first four values run along v at
                // u=0. Store each row in increasing u so the priority order
                // for a folded surface remains explicit.
                var net = new Point[16];
                ReadOnlySpan<int> layout = [0,4,8,12,13,14,15,11,7,3,2,1,5,9,10,6];
                for (int i = 0; i < p.Length; i++) net[layout[i]] = p[i];
                if (p.Length == 16) return net;
                for (int j = 1; j <= 2; j++)
                for (int i = 1; i <= 2; i++)
                {
                    double u = i/3.0, v = j/3.0;
                    var horizontal = net[4*j]*(1-u) + net[4*j+3]*u;
                    var vertical = net[i]*(1-v) + net[12+i]*v;
                    var corners = (net[0]*(1-u) + net[3]*u)*(1-v) + (net[12]*(1-u) + net[15]*u)*v;
                    net[4*j+i] = horizontal + vertical - corners;
                }
                return net;
            }
        }

        // Allocate ranks only for potentially folded patches, in blocks
        // touched by those patches. Later patches supersede earlier ones.
        ulong[]?[]? foldRanks;
        bool Wins(PatchPlan patch, int x, int y, double u, double v)
        {
            if (!patch.MayFold) return true;
            int cols = (width+31)/32;
            foldRanks ??= new ulong[cols*((height+31)/32)][];
            var block = foldRanks[(y>>5)*cols+(x>>5)] ??= new ulong[1024];
            int i = (y&31)*32+(x&31);
            const int scale = (1<<24)-1;
            ulong rank = (ulong)patch.Number << 48 | (ulong)Math.Round(v*scale) << 24 | (ulong)Math.Round(u*scale);
            if (block[i] > rank) return false;
            block[i] = rank;
            return true;
        }

        static Point Cubic(Point a, Point b, Point c, Point d, double t)
        {
            // Sum opposite terms to produce identical vertices on an edge
            // traversed in either direction at dyadic parameter values.
            double s = 1-t;
            return (a*(s*s*s)+d*(t*t*t)) + (b*(3*s*s*t)+c*(3*t*t*s));
        }

        static Point Tangent(Point a, Point b, Point c, Point d, double t)
        {
            double s = 1-t;
            return (b-a)*(3*s*s)+(c-b)*(6*s*t)+(d-c)*(3*t*t);
        }

        // Refine inverse coordinates on the local branch before evaluating
        // a discontinuous function or a steep colour change. A singular
        // Jacobian retains the bounded triangle approximation.
        static void Refine(PatchPlan patch, double x, double y, ref double u, ref double v)
        {
            var n = patch.Net;
            double radius = 1.0/patch.Root.Steps;
            for (int pass = 0; pass < 3; pass++)
            {
                var a = Cubic(n[0],n[1],n[2],n[3],u);
                var b = Cubic(n[4],n[5],n[6],n[7],u);
                var c = Cubic(n[8],n[9],n[10],n[11],u);
                var d = Cubic(n[12],n[13],n[14],n[15],u);
                var r = new Point(x,y) - Cubic(a,b,c,d,v);
                if (r.X*r.X + r.Y*r.Y < 1e-18) return;
                var dv = Tangent(a,b,c,d,v);
                var du = Cubic(Tangent(n[0],n[1],n[2],n[3],u), Tangent(n[4],n[5],n[6],n[7],u),
                    Tangent(n[8],n[9],n[10],n[11],u), Tangent(n[12],n[13],n[14],n[15],u), v);
                double det = du.X*dv.Y-du.Y*dv.X;
                if (Math.Abs(det) < 1e-14) return;
                double changeU = (r.X*dv.Y-r.Y*dv.X)/det, changeV = (du.X*r.Y-du.Y*r.X)/det;
                if (!(Math.Max(Math.Abs(changeU),Math.Abs(changeV)) <= radius)) return;
                u = Math.Clamp(u+changeU,0,1);
                v = Math.Clamp(v+changeV,0,1);
            }
        }

        void Patch(PatchPlan patch)
        {
            int steps = patch.Root.Steps;
            var net = patch.Net;
            var above = new Vertex[steps+1];
            var below = new Vertex[steps+1];
            Span<Point> curve = stackalloc Point[4];
            for (int i = 0; i <= steps; i++)
            {
                double v = i/(double)steps;
                for (int k = 0; k < 4; k++)
                    curve[k] = Cubic(net[k],net[k+4],net[k+8],net[k+12],v);
                for (int j = 0; j <= steps; j++)
                {
                    double u = j/(double)steps;
                    below[j] = new(Cubic(curve[0],curve[1],curve[2],curve[3],u), [], u, v);
                }
                if (i != 0) Strip(above,below,patch);
                (above,below) = (below,above);
            }
        }
    }
}
