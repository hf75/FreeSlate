using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>ISO 32000-1 10.6.4 and 32000-2 10.7.4. Rasterise each clip and
/// marking operation separately. A device pixel can be hit by two disjoint
/// subpixel paths. A geometric intersection before sampling would lose it.</summary>
internal sealed class PdfScanConverter(int width, int height, CancellationToken cancellationToken)
{
    // Bound the expansion of a small input into runs, including off-page
    // crossings needed to establish winding at the left of the visible area.
    int remaining = 32_000_000;
    int cells = 250_000;

    void Charge(int units)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (units > remaining) throw new InvalidDataException("PDF scan conversion work limit.");
        remaining -= units;
    }

    public void Paint(SKCanvas canvas, SKPath path, SKPaint paint)
    {
        int start = canvas.Save();
        try
        {
            Clip(canvas, path);
            if (!canvas.IsClipEmpty) canvas.DrawPaint(paint);
        }
        finally { canvas.RestoreToCount(start); }
    }

    // Sample images by the inverse transform of the device pixel centre.
    // Neighbouring colours, when requested, are interpolated in source space.
    public void Image(SKCanvas canvas, SKImage image, SKSamplingOptions sampling, SKPaint paint)
    {
        using var rectangle = new SKPath();
        rectangle.AddRect(SKRect.Create(1,1));
        Clip(canvas, rectangle, true);
        if (canvas.IsClipEmpty) return;
        if (sampling.Filter == SKFilterMode.Nearest) { Nearest(canvas,image,paint); return; }
        using var shader = image.ToShader(SKShaderTileMode.Clamp, SKShaderTileMode.Clamp, sampling,
            SKMatrix.CreateScale(1f/image.Width, 1f/image.Height));
        if (shader == null) throw new InvalidDataException("Cannot sample a plate image.");
        paint.Shader = shader;
        canvas.DrawPaint(paint);
    }

    // Skia's nearest filter breaks a tie in favour of the preceding
    // texel. PDF addresses the half-open cell containing the mapped
    // centre, which matters on a scaled or reflected half-pixel origin.
    long samples = 400_000_000;
    void Nearest(SKCanvas canvas, SKImage image, SKPaint paint)
    {
        var r = canvas.DeviceClipBounds;
        var m = canvas.TotalMatrix;
        double a = m.ScaleX, b = m.SkewY, c = m.SkewX, d = m.ScaleY;
        double det = a*d-b*c;
        if (det == 0 || r.IsEmpty) return;
        long source = (long)image.Width*image.Height;
        samples -= source + (long)r.Width*r.Height;
        if (source > 40_000_000 || samples < 0) throw new InvalidDataException("PDF image scan limit.");
        using var raw = new SKBitmap(image.Width,image.Height,SKColorType.Rgba8888,SKAlphaType.Premul);
        if (raw.IsNull || !image.ReadPixels(raw.Info,raw.GetPixels(),raw.RowBytes,0,0))
            throw new InvalidDataException("Cannot sample a plate image.");
        var pixels = System.Runtime.InteropServices.MemoryMarshal.Cast<byte,uint>(raw.GetPixelSpan());
        canvas.ResetMatrix();
        for (int line = r.Top; line < r.Bottom; line += 64)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var stripe = new SKBitmap(r.Width,Math.Min(64,r.Bottom-line),SKColorType.Rgba8888,SKAlphaType.Premul);
            if (stripe.IsNull) throw new InvalidDataException("Cannot allocate an image strip.");
            var output = System.Runtime.InteropServices.MemoryMarshal.Cast<byte,uint>(stripe.GetPixelSpan());
            for (int j = 0; j < stripe.Height; j++)
            {
                double y = line+j+.5-m.TransY;
                for (int i = 0; i < r.Width; i++)
                {
                    double x = r.Left+i+.5-m.TransX;
                    int sx = (int)Math.Clamp((d*x-c*y)*image.Width/det,0,image.Width-1);
                    int sy = (int)Math.Clamp((a*y-b*x)*image.Height/det,0,image.Height-1);
                    output[j*r.Width+i] = pixels[sy*image.Width+sx];
                }
            }
            using var sampled = SKImage.FromBitmap(stripe);
            canvas.DrawImage(sampled,r.Left,line,paint);
        }
        canvas.SetMatrix(m);
    }

    public void Clip(SKCanvas canvas, SKPath path, bool centers = false)
    {
        Charge(1);
        if (canvas.IsClipEmpty) return;
        var matrix = canvas.TotalMatrix;
        using var mapped = new SKPath(path);
        mapped.Transform(matrix);
        var bounds = mapped.Bounds;
        if (!float.IsFinite(bounds.Left) || !float.IsFinite(bounds.Top) ||
            !float.IsFinite(bounds.Right) || !float.IsFinite(bounds.Bottom))
            throw new InvalidDataException("Non-finite PDF scan coordinates.");
        var limit = canvas.DeviceClipBounds;
        var region = new SKRectI(Math.Max(0,limit.Left), Math.Max(0,limit.Top),
            Math.Min(width,limit.Right), Math.Min(height,limit.Bottom));
        canvas.ResetMatrix();
        try
        {
            if (mapped.IsEmpty || region.IsEmpty) canvas.ClipRect(SKRect.Empty);
            else if (mapped.IsRect)
            {
                double x = First(bounds.Left, centers), y = First(bounds.Top, centers);
                double right = End(bounds.Right, centers), bottom = End(bounds.Bottom, centers);
                if (!centers && bounds.Left == bounds.Right) right = x+1;
                if (!centers && bounds.Top == bounds.Bottom) bottom = y+1;
                var area = new SKRect((float)Math.Max(x,region.Left), (float)Math.Max(y,region.Top),
                    (float)Math.Min(right,region.Right), (float)Math.Min(bottom,region.Bottom));
                canvas.ClipRect(area.Width <= 0 || area.Height <= 0 ? SKRect.Empty : area, antialias:false);
            }
            else
            {
                var sweep = new Sweep(this, region, centers);
                using var mask = new SKPath();
                sweep.Convert(mapped, mask);
                canvas.ClipPath(mask, antialias:false);
            }
        }
        finally { canvas.SetMatrix(matrix); }
    }

    static double First(double x, bool centers) => centers ? Math.Ceiling(x-.5) : Math.Floor(x);
    static double End(double x, bool centers) => Math.Ceiling(centers ? x-.5 : x);

    sealed class Row
    {
        public readonly List<(int Start, int End)> Intervals = [];
        public readonly List<(double X, int Step)> Crossings = [];
    }

    readonly record struct Point(double X, double Y)
    {
        public static implicit operator Point(SKPoint p) => new(p.X,p.Y);
        public Point Mid(Point p) => new((X+p.X)*.5, (Y+p.Y)*.5);
    }

    sealed class Sweep(PdfScanConverter owner, SKRectI limit, bool centers)
    {
        readonly Dictionary<int,Row> rows = [];
        int allowance = 1_000_000;
        Point first, current;
        double left, right, top, bottom;
        bool started, drawn;

        void Charge(int units)
        {
            if (units > allowance) throw new InvalidDataException("PDF path scan limit.");
            allowance -= units;
            owner.Charge(units);
        }

        Row At(int y)
        {
            if (!rows.TryGetValue(y, out var row)) rows[y] = row = new();
            return row;
        }

        void Interval(Row row, double low, double high)
        {
            if (!(high > low)) return;
            double x0 = Math.Max(limit.Left,First(low,centers));
            double x1 = Math.Min(limit.Right,End(high,centers));
            if (x1 > x0) row.Intervals.Add(((int)x0,(int)x1));
        }

        void Line(Point p)
        {
            Charge(1);
            Point a = current, b = p;
            current = p;
            drawn = true;
            left = Math.Min(left, p.X); right = Math.Max(right, p.X);
            top = Math.Min(top, p.Y); bottom = Math.Max(bottom, p.Y);
            if (a.Y == b.Y)
            {
                if (!centers && a.Y >= limit.Top && a.Y < limit.Bottom && a.Y != Math.Floor(a.Y))
                    Interval(At((int)a.Y),Math.Min(a.X,b.X),Math.Max(a.X,b.X));
                return;
            }
            int direction = 1;
            if (a.Y > b.Y) { (a,b) = (b,a); direction = -1; }
            if (b.Y <= limit.Top || a.Y >= limit.Bottom) return;
            int y0 = (int)Math.Max(limit.Top,Math.Floor(a.Y));
            int y1 = (int)Math.Min(limit.Bottom,Math.Ceiling(b.Y));
            Charge(y1-y0);
            double AtY(double y)
            {
                if (y <= a.Y) return a.X;
                if (y >= b.Y) return b.X;
                // Evaluate from the nearer endpoint to preserve short edges.
                double x = y-a.Y <= b.Y-y
                    ? a.X + (b.X-a.X)*((y-a.Y)/(b.Y-a.Y))
                    : b.X + (a.X-b.X)*((b.Y-y)/(b.Y-a.Y));
                return x;
            }
            double x0 = AtY(y0);
            for (int y = y0; y < y1; y++)
            {
                var row = At(y);
                double x1 = AtY(y+1);
                // The projected edge covers every traversed pixel. An
                // integral, axis-aligned outer ceiling adds no extra row.
                if (!centers)
                {
                    if (x0 != x1) Interval(row,Math.Min(x0,x1),Math.Max(x0,x1));
                    else if (x0 != Math.Floor(x0) && x0 >= limit.Left && x0 < limit.Right)
                        row.Intervals.Add(((int)x0,(int)x0+1));
                }
                if (y+.5 >= a.Y && y+.5 < b.Y) row.Crossings.Add((AtY(y+.5),direction));
                x0 = x1;
            }
        }

        void Close()
        {
            if (!started || !drawn) return;
            if (current != first) Line(first);
            // Axis-aligned paths of zero extent still have a one-pixel footprint.
            if (!centers && (left == right || top == bottom))
            {
                int start = (int)Math.Clamp(Math.Floor(top),limit.Top,limit.Bottom);
                int end = (int)Math.Clamp(top == bottom ? Math.Floor(top)+1 : Math.Ceiling(bottom),limit.Top,limit.Bottom);
                Charge(end-start);
                for (int y = start; y < end; y++)
                    Interval(At(y),left,left == right ? Math.Floor(right)+1 : right);
            }
            started = drawn = false;
        }

        // Curves without an explicit PDF flatness have not been flattened
        // by the retained renderer. Bound the chord error in device space.
        static bool Flat(Point p, Point a, Point b)
        {
            double dx = b.X-a.X, dy = b.Y-a.Y;
            double n = dx*dx+dy*dy;
            double t = n > 0 ? Math.Clamp(((p.X-a.X)*dx+(p.Y-a.Y)*dy)/n,0,1) : 0;
            double x = p.X - (a.X+t*dx), y = p.Y - (a.Y+t*dy);
            return x*x+y*y <= 1d/(256*256);
        }

        void Quad(Point a, Point b, Point c, int depth = 0)
        {
            if (Flat(b,a,c)) { Line(c); return; }
            if (depth >= 20) throw new InvalidDataException("PDF quadratic scan limit.");
            var q = a.Mid(b); var r = b.Mid(c); var m = q.Mid(r);
            Quad(a,q,m,depth+1);
            Quad(m,r,c,depth+1);
        }

        void Cubic(Point a, Point b, Point c, Point d, int depth = 0)
        {
            if (Flat(b,a,d) && Flat(c,a,d)) { Line(d); return; }
            if (depth >= 20) throw new InvalidDataException("PDF cubic scan limit.");
            var p = a.Mid(b); var q = b.Mid(c); var r = c.Mid(d);
            var u = p.Mid(q); var v = q.Mid(r); var m = u.Mid(v);
            Cubic(a,p,u,m,depth+1);
            Cubic(m,v,r,d,depth+1);
        }

        public void Convert(SKPath path, SKPath mask)
        {
            using var iterator = path.CreateRawIterator();
            var points = new SKPoint[4];
            SKPathVerb verb;
            while ((verb = iterator.Next(points)) != SKPathVerb.Done)
            {
                switch (verb)
                {
                    case SKPathVerb.Move:
                        Charge(1);
                        Close();
                        started = true;
                        first = current = points[0];
                        left = right = first.X; top = bottom = first.Y;
                        break;
                    case SKPathVerb.Line: Line(points[1]); break;
                    case SKPathVerb.Quad: Quad(current,points[1],points[2]); break;
                    case SKPathVerb.Conic:
                        var arc = SKPath.ConvertConicToQuads(points[0],points[1],points[2],iterator.ConicWeight(),5);
                        for (int i = 1; i+1 < arc.Length; i += 2) Quad(current,arc[i],arc[i+1]);
                        break;
                    case SKPathVerb.Cubic: Cubic(current,points[1],points[2],points[3]); break;
                    case SKPathVerb.Close: Close(); break;
                }
            }
            Close();
            bool evenOdd = path.FillType == SKPathFillType.EvenOdd;
            foreach (var (y,row) in rows)
            {
                owner.Charge(1);
                // Between edge pixels a centre-line winding test suffices.
                // Union all runs before painting, so opacity is applied once.
                row.Crossings.Sort();
                int winding = 0;
                double last = 0;
                foreach (var (x,step) in row.Crossings)
                {
                    if (evenOdd ? (winding & 1) != 0 : winding != 0) Interval(row,last,x);
                    last = x;
                    winding += step;
                }
                if (row.Intervals.Count == 0) continue;
                row.Intervals.Sort();
                var (start,end) = row.Intervals[0];
                for (int i = 1; i < row.Intervals.Count; i++)
                {
                    var (a,b) = row.Intervals[i];
                    if (a > end)
                    {
                        mask.AddRect(new(start,y,end,y+1));
                        start = a;
                    }
                    end = Math.Max(end,b);
                }
                mask.AddRect(new(start,y,end,y+1));
            }
        }
    }

    // Repeat actual device-space cells. Repeating an already rasterised
    // picture would give all cells the same phase on a fractional grid.
    public IEnumerable<Html.Matrix> Copies(VectorTile tile, VectorTileGrid grid, Html.Matrix viewport, SKRectI clip)
    {
        foreach (var m in VectorTileGrid.Placements(tile,grid,viewport,
            (clip.Left,clip.Top,clip.Width,clip.Height),cells))
        {
            if (--cells < 0) throw new InvalidDataException("PDF scanned pattern limit.");
            Charge(1);
            yield return m;
        }
    }
}
