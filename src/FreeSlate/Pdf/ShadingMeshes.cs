namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    sealed partial class ShadingCanvas
    {
        readonly record struct Point(double X, double Y)
        {
            public static Point operator +(Point a, Point b) => new(a.X + b.X, a.Y + b.Y);
            public static Point operator -(Point a, Point b) => new(a.X - b.X, a.Y - b.Y);
            public static Point operator *(Point p, double k) => new(p.X * k, p.Y * k);
        }

        readonly record struct Vertex(Point P, double[] Values, double U = 0, double V = 0);

        // ISO 32000-1, 8.7.4.5.5–8. Free-form and lattice vertices are byte
        // aligned. A patch packs the control points first, then corner colors.
        public void MeshFill(PdfFile file, Dict shading, int type, double[] decode, object?[]? palette)
        {
            int coord = (int)file.Num(shading.Get("BitsPerCoordinate"));
            int component = (int)file.Num(shading.Get("BitsPerComponent"));
            int flag = (int)file.Num(shading.Get("BitsPerFlag"));
            int storedChannels = palette == null ? sample.Length : 1;
            if (coord is not (1 or 2 or 4 or 8 or 12 or 16 or 24 or 32)
                || component is not (1 or 2 or 4 or 8 or 12 or 16)
                || type != 5 && flag is not (2 or 4 or 8) || decode.Length != 4 + 2 * storedChannels)
                throw new InvalidDataException("Invalid PDF mesh parameters.");
            var data = file.Decode(shading);
            long bit = 0, end = data.LongLength * 8;
            double Field(int at, int bits) =>
                decode[at] + ReadField(data, ref bit, bits) / (double)((1L << bits) - 1) * (decode[at+1] - decode[at]);
            int Flag() => (int)(ReadField(data, ref bit, flag) & 3);
            Point Position()
            {
                double x = Field(0, coord), y = Field(2, coord);
                return new(toPixel.A * x + toPixel.C * y + toPixel.E, toPixel.B * x + toPixel.D * y + toPixel.F);
            }
            double[] Values()
            {
                if ((owner.shadingComponents -= sample.Length) < 0)
                    throw new NotSupportedException("PDF mesh component limit.");
                if (palette != null) return owner.PaletteSample(palette, Field(4, component))
                    ?? throw new InvalidDataException("Missing shading palette entry.");
                var values = new double[sample.Length];
                for (int i = 0; i < values.Length; i++) values[i] = Field(4 + i * 2, component);
                return values;
            }
            Vertex ReadVertex()
            {
                var vertex = new Vertex(Position(), Values());
                bit = (bit + 7) & ~7L;
                return vertex;
            }

            if (type == 4)
            {
                Vertex a = default, b = default, c = default;
                while (bit < end)
                {
                    int edge = Flag();
                    if (edge == 0)
                    {
                        a = ReadVertex();
                        Flag();
                        b = ReadVertex();
                        Flag();
                        c = ReadVertex();
                    }
                    else
                    {
                        if (edge == 3 || a.Values == null) throw new InvalidDataException("Invalid triangle edge flag.");
                        if (edge == 1) a = b;
                        b = c;
                        c = ReadVertex();
                    }
                    Triangle(a, b, c);
                }
            }
            else if (type == 5)
            {
                int columns = (int)file.Num(shading.Get("VerticesPerRow"));
                if (columns is < 2 or > 65536) throw new InvalidDataException("Invalid PDF mesh row size.");
                if ((long)columns * sample.Length > 4_000_000)
                    throw new NotSupportedException("PDF mesh row component limit.");
                var above = new Vertex[columns];
                var below = new Vertex[columns];
                for (int i = 0; i < columns; i++) above[i] = ReadVertex();
                while (bit < end)
                {
                    for (int i = 0; i < columns; i++) below[i] = ReadVertex();
                    Strip(above, below);
                    (above, below) = (below, above);
                }
            }
            else
            {
                bool align = PatchAlignment(data,type,coord,component,flag,storedChannels,ref owner.shadingWork)
                    ?? throw new InvalidDataException("Invalid or truncated PDF mesh patch.");
                var plans = new List<PatchPlan>();
                var edges = new Dictionary<Edge,PatchPlan>();
                Point[] previous = [];
                double[][] oldColors = [];
                while (end - bit > 7)
                {
                    int edge = Flag();
                    var points = new Point[type == 6 ? 12 : 16];
                    var colors = new double[4][];
                    if (edge != 0)
                    {
                        if (previous.Length == 0) throw new InvalidDataException("Missing preceding mesh patch.");
                        for (int i = 0; i < 4; i++) points[i] = previous[(3 * edge + i) % 12];
                        colors[0] = oldColors[edge];
                        colors[1] = oldColors[(edge + 1) % 4];
                    }
                    for (int i = edge == 0 ? 0 : 4; i < points.Length; i++) points[i] = Position();
                    for (int i = edge == 0 ? 0 : 2; i < colors.Length; i++) colors[i] = Values();
                    if (align) bit = (bit + 7) & ~7L;
                    if ((long)(plans.Count + 1) * sample.Length > 2_000_000)
                        throw new NotSupportedException("PDF patch component limit.");
                    if (plans.Count >= 65_535 || (owner.shadingWork -= 200) < 0)
                        throw new InvalidDataException("PDF patch count limit.");
                    var net = PatchPlan.ControlNet(points);
                    if (net.Any(p => !double.IsFinite(p.X) || !double.IsFinite(p.Y)))
                        throw new InvalidDataException("Non-finite PDF patch coordinate.");
                    if (!net.All(p => p.X < 0) && !net.All(p => p.Y < 0) &&
                        !net.All(p => p.X > width) && !net.All(p => p.Y > height))
                    {
                        var plan = new PatchPlan(net,colors,plans.Count+1);
                        plan.Measure();
                        plan.Connect(edges);
                        plans.Add(plan);
                    }
                    previous = points;
                    oldColors = colors;
                }
                foreach (var plan in plans) Patch(plan);
            }
        }

        void Strip(Vertex[] above, Vertex[] below, PatchPlan? patch = null)
        {
            for (int i = 1; i < above.Length; i++)
            {
                Triangle(above[i-1], above[i], below[i-1], patch);
                Triangle(above[i], below[i-1], below[i], patch);
            }
        }

        // Interpolate components (or the single function argument) before
        // applying transfer functions and the shading's color-space conversion.
        void Triangle(Vertex a, Vertex b, Vertex c, PatchPlan? patch = null)
        {
            if ((owner.shadingWork -= 16) < 0) throw new InvalidDataException("PDF mesh work limit.");
            var ab = b.P - a.P;
            var ac = c.P - a.P;
            double det = ab.X * ac.Y - ab.Y * ac.X;
            if (!double.IsFinite(det) || Math.Abs(det) < 1e-12) return;
            static int Min(double a, double b, double c, int limit) =>
                (int)Math.Clamp(Math.Floor(Math.Min(a, Math.Min(b,c))), 0, limit);
            static int Max(double a, double b, double c, int limit) =>
                (int)Math.Clamp(Math.Ceiling(Math.Max(a, Math.Max(b,c))), 0, limit);
            int x0 = Min(a.P.X, b.P.X, c.P.X, width), x1 = Max(a.P.X, b.P.X, c.P.X, width);
            int y0 = Min(a.P.Y, b.P.Y, c.P.Y, height), y1 = Max(a.P.Y, b.P.Y, c.P.Y, height);
            if ((owner.shadingWork -= (long)(x1 - x0) * (y1 - y0)) < 0) throw new InvalidDataException("PDF mesh work limit.");
            for (int y = y0; y < y1; y++)
            for (int x = x0; x < x1; x++)
            {
                double px = x + .5 - a.P.X, py = y + .5 - a.P.Y;
                double u = (px * ac.Y - py * ac.X) / det;
                double v = (ab.X * py - ab.Y * px) / det;
                double w = 1 - u - v;
                if (u < -1e-9 || v < -1e-9 || w < -1e-9) continue;
                if (patch == null)
                {
                    for (int i = 0; i < sample.Length; i++)
                        sample[i] = a.Values[i] * w + b.Values[i] * u + c.Values[i] * v;
                }
                else
                {
                    double pu = Math.Clamp(a.U*w+b.U*u+c.U*v,0,1);
                    double pv = Math.Clamp(a.V*w+b.V*u+c.V*v,0,1);
                    if (patch.Root.Steps > 1) Refine(patch,x+.5,y+.5,ref pu,ref pv);
                    if (!Wins(patch,x,y,pu,pv)) continue;
                    var corners = patch.Colors;
                    for (int i = 0; i < sample.Length; i++)
                        sample[i] = (1-pv)*((1-pu)*corners[0][i]+pu*corners[3][i])
                            + pv*((1-pu)*corners[1][i]+pu*corners[2][i]);
                }
                Put(x, y, paint(sample));
            }
        }
    }
}
