using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    bool InvisibleShade(object? space, bool remap = true, int depth = 0)
    {
        if (depth > 8) throw new InvalidDataException("Shading colour space recursion.");
        string name = SpaceName(space);
        if (remap && DeviceChannels(name) is > 0 and var n && PaintSpace(n) is { } mapped)
            return InvisibleShade(mapped,false,depth+1);
        if (file.Array(space) is not [_,var arg,..]) return false;
        if (name == "Separation") return file.Name(arg) == "None";
        if (name == "DeviceN") return file.Array(arg) is { Length: > 0 } inks && inks.All(x => file.Name(x) == "None");
        if (name is "Indexed" or "I" or "Pattern") return InvisibleShade(arg,remap,depth+1);
        if (name == "ICCBased" && file.Dictionary(arg) is { } profile && Profile(profile) == null)
            return InvisibleShade(IccAlternate(profile,Components(space)),remap,depth+1);
        return false;
    }

    // ISO 32000-1, 8.7.4. The shading is one graphics object, even when its
    // pattern supplies a background. Apply the mask, blend and opacity once.
    void Shade(State s, Dict shading, bool pattern = false)
    {
        if (Trace != null)
        {
            Trace.Add(new ContentTrace.ShadingMark(Trace.At, s.Ctm, shading, s.ClipBox) { Look = Trace.Looks ? Look(s) : null, Cut = s.Cuts });
            return;
        }
        int type = (int)file.Num(shading.Get("ShadingType"));
        if (file.Validating) CheckShading(shading, type);
        if (type is < 1 or > 7)
        {
            file.Warnings.Add($"Unsupported shading type {type}");
            return;
        }
        if (Math.Abs(s.Ctm.A * s.Ctm.D - s.Ctm.B * s.Ctm.C) < 1e-12) return;
        var space = file.Resolve(shading.Get("ColorSpace"));
        // An auxiliary process plane uses the high byte for black, not
        // opacity. Discard invisible inks before packing an opaque sample.
        if (InvisibleShade(space)) return;
        bool unmarked = UnmarkedChannel(s,space);
        if (unmarked) s = s with { FillOverprint = false };
        int channels = Components(space);
        if (channels is < 1 or > PdfFile.MaxColorComponents) throw new InvalidDataException("Invalid shading color space.");
        var box = file.Rectangle(shading.Get("BBox"));
        var (x, y, w, h) = Bounds(s.Ctm);
        if (box is [var a, var b, var c, var d])
            (x, y, w, h) = (a, b, c - a, d - b);
        if (w == 0 || h == 0) return;
        var shape = new VectorGeometry(Rect(x, y, w, h), s.Ctm);
        var marks = new List<VectorMark>();
        if (pattern && file.Numbers(shading.Get("Background")) is { Length: > 0 } background)
        {
            ClipSamples(space,background);
            if (checkInk!=null) CheckPlatePaint(space,background);
            uint fallback = Color(space,background);
            if (blending?.Native is { } parent)
                processPaints[shape] = (new NativePaint(ProcessSample(parent,space,background,fallback,s),
                    RetainedPlates(parent,space,s.FillOverprint)),default);
            marks.Add(new VectorPath(shape,PrintColor(s,space,background,fallback,s.FillOverprint)));
        }

        var function = file.Resolve(shading.Get("Function")) is { } fn ? PrepareFunction(fn) : null;
        if (type <= 3 && function == null) throw new InvalidDataException("Missing shading function.");
        // 8.7.4.4. A mesh with Indexed samples carries one field per vertex,
        // but interpolation operates on the decoded base-space components.
        // The optional Background above is still expressed as a palette index.
        object?[]? palette = null;
        if (type >= 4 && function == null && SpaceName(space) is "Indexed" or "I")
        {
            palette = file.Array(space);
            if (palette.Length != 4) throw new InvalidDataException("Invalid shading palette.");
            space = palette[1];
            channels = Components(space);
            if (channels is < 1 or > PdfFile.MaxColorComponents) throw new InvalidDataException("Invalid shading palette component count.");
        }
        // Interpolate in the source space, run an optional function, then
        // constrain to the legal component intervals *before* converting.
        // Clipping the final RGB would change a nonlinear tint transform.
        var componentRange = file.ImageRanges(space,channels);
        uint Paint(double[] values)
        {
            if (alphaOnly) return 0xff000000;
            if (channels > 4 && (shadingComponents -= channels) < 0)
                throw new NotSupportedException("PDF shading component limit.");
            var v = function == null ? values : function(values);
            if (v.Length != channels) throw new InvalidDataException("Wrong number of shading components.");
            for (int i = 0; i < channels; i++)
                if (componentRange[2*i] <= componentRange[2*i+1])
                    v[i] = Math.Clamp(v[i],componentRange[2*i],componentRange[2*i+1]);
            if (checkInk!=null) CheckPlatePaint(space,v);
            uint fallback = Color(space,v);
            return blending?.Native is { } target ? Packed(ProcessSample(target,space,v,fallback,s)) :
                PrintColor(s,space,v,fallback,s.FillOverprint);
        }

        var domain = file.Numbers(shading.Get("Domain"));
        var coords = file.Numbers(shading.Get("Coords"));
        var ext = file.Array(shading.Get("Extend"));
        bool start = file.Resolve(ext.ElementAtOrDefault(0)) is true, end = file.Resolve(ext.ElementAtOrDefault(1)) is true;
        if (type is 2 or 3)
        {
            if (coords.Length != type * 2) throw new InvalidDataException("Invalid gradient coordinates.");
            if (domain.Length != 2) domain = [0, 1];
            if (type == 2 && coords[0] == coords[2] && coords[1] == coords[3] ||
                type == 3 && coords[2] == 0 && coords[5] == 0)
            {
                if (marks.Count != 0) EmitComposite(s, new VectorGroup(marks, box.Length == 4 ? [shape] : null, s.FillAlpha), space, unmarked:unmarked);
                return;
            }
        }

        // Axial gradients retain a vector clip perpendicular to their axis.
        // SVG and Skia cannot both express the general two-circle extension rules.
        bool vector = type == 2 || type == 3 && start && end && coords[0] == coords[3] &&
            coords[1] == coords[4] && coords[2] == 0 && coords[5] > 0;
        bool antialias = file.Resolve(shading.Get("AntiAlias")) is true;
        if (vector && blending?.Native == null && !antialias && GradientKnots(shading.Get("Function"),space,domain,out var knots,out var jumps) &&
            GradientSamples(coords,s.Smoothness,knots,jumps,t => Paint([(1-t)*domain[0]+t*domain[1]])) is { } stops)
        {
            VectorMark gradient = new VectorPath(shape, null, Gradient: stops);
            if (type == 2 && (!start || !end))
            {
                double dx = coords[2] - coords[0], dy = coords[3] - coords[1];
                var axis = s.Ctm.Then(new(dx, dy, -dy, dx, coords[0], coords[1]));
                var (u, v, width, height) = Bounds(axis);
                double l = start ? u : Math.Max(0, u), r = end ? u + width : Math.Min(1, u + width);
                if (r > l && (dx != 0 || dy != 0))
                    marks.Add(new VectorGroup([gradient], [new(Rect(l, v, r-l, height), axis)]));
            }
            else marks.Add(gradient);
        }
        else
        {
            var area = new ShadingBounds(0, 0, page.Width, page.Height);
            if (box.Length == 4) area = area.Intersect(s.Ctm, x, y, x + w, y + h);
            var transform = s.Ctm;
            if (type == 1)
            {
                transform = transform.Then(MatrixOf(file.Numbers(shading.Get("Matrix"))));
                if (domain.Length != 4) domain = [0, 1, 0, 1];
                area = area.Intersect(transform, domain[0], domain[2], domain[1], domain[3]);
            }
            else if (type == 3)
                area = area.Radial(transform, coords, start, end);
            var decode = file.Numbers(shading.Get("Decode"));
            if (type >= 4 && decode.Length >= 4)
            {
                // A Coons patch adds two ruled surfaces and subtracts a
                // bilinear one. Its interior can leave the coordinate range
                // of all twelve boundary controls by up to one more span.
                double extraX = type == 6 ? Math.Abs(decode[1]-decode[0]) : 0;
                double extraY = type == 6 ? Math.Abs(decode[3]-decode[2]) : 0;
                area = area.Intersect(transform, Math.Min(decode[0],decode[1])-extraX,
                    Math.Min(decode[2],decode[3])-extraY, Math.Max(decode[0],decode[1])+extraX,
                    Math.Max(decode[2],decode[3])+extraY);
            }
            if (area.Right > area.Left && area.Bottom > area.Top)
            {
                var canvas = new ShadingCanvas(this, area, transform, Paint, function == null ? channels : 1, antialias);
                if (antialias && !canvas.Antialias) file.Warnings.Add("Shading antialiasing limited by sample budget");
                if (type == 1) canvas.FunctionFill(domain);
                else if (type == 2) canvas.AxialFill(coords, domain, start, end);
                else if (type == 3) canvas.RadialFill(coords, domain, start, end);
                else canvas.MeshFill(file, shading, type, decode, palette);
                marks.Add(canvas.Image() with { RetainedPlates = RetainedPlates(blending?.Native,space,s.FillOverprint) });
            }
        }
        if (marks.Count != 0)
            EmitComposite(s, new VectorGroup(marks, box.Length == 4 ? [shape] : null, s.FillAlpha), space, unmarked:unmarked);
    }

    // 10.7.3. Only subdivide the intervals that miss the requested
    // channel tolerance. This also resolves steep smooth endpoint curves
    // without exhausting the stop budget over their uniform interior.
    VectorGradient? GradientSamples(double[] coords, double? tolerance, SortedSet<double> knots,
        HashSet<double> jumps, Func<double,uint> sample)
    {
        const int intervals = 256, maxStops = 4097;
        var colors = new List<uint>(intervals+1);
        var offsets = new List<double>(intervals+1);
        double bound = Math.Max(1, (tolerance ?? 0) * 2 * 255);
        uint Get(double t)
        {
            if (--shadingWork < 0) throw new InvalidDataException("PDF shading work limit.");
            return sample(t);
        }
        bool Interval(double lo, uint left, double hi, uint right, int depth)
        {
            if (colors.Count >= maxStops) return false;
            if (depth < 16 && bound < 510)
            {
                double t = (lo+hi)*.5;
                uint mid = Get(t);
                for (int shift = 0; shift < 32; shift += 8)
                {
                    int error = 2*(int)(mid >> shift & 255) - (int)(left >> shift & 255) - (int)(right >> shift & 255);
                    if (Math.Abs(error) <= bound) continue;
                    return Interval(lo,left,t,mid,depth+1) && Interval(t,mid,hi,right,depth+1);
                }
            }
            offsets.Add(hi);
            colors.Add(right);
            return true;
        }

        double[] points = knots.ToArray();
        for (int i = 0; i < points.Length; i++)
        {
            double t = points[i];
            bool jump = jumps.Contains(t);
            // Equal offsets carry both one-sided limits. For a reversed
            // domain the sides are still taken in increasing device order.
            uint left = Get(jump && i > 0 ? t-Math.Min(1e-10,(t-points[i-1])*.25) : t);
            if (i == 0) { offsets.Add(0); colors.Add(left); }
            else if (!Interval(offsets[^1],colors[^1],t,left,0)) return null;
            if (!jump) continue;
            uint right = Get(i+1 < points.Length ? t+Math.Min(1e-10,(points[i+1]-t)*.25) : t);
            if (left == right) continue;
            if (colors.Count >= maxStops) return null;
            offsets.Add(t);
            colors.Add(right);
        }
        return new VectorGradient(coords,colors.ToArray(),true,true)
        { Offsets = colors.Count == intervals+1 ? null : offsets.ToArray() };
    }

    readonly record struct ShadingBounds(double Left, double Top, double Right, double Bottom)
    {
        // The centre and radius vary linearly, so the extreme coordinates
        // lie on the two endpoint circles. Extension towards a smaller
        // radius stops at zero, even when the centre moves beyond both
        // supplied circles. An unbounded extension keeps the page/BBox clip.
        public ShadingBounds Radial(Matrix m, double[] c, bool start, bool end)
        {
            double r0 = c[2], r1 = c[5], dr = r1 - r0;
            if (r0 < 0 || r1 < 0 || start && dr <= 0 || end && dr >= 0) return this;
            double x0 = c[0], y0 = c[1], x1 = c[3], y1 = c[4];
            if (start || end)
            {
                double t = -r0 / dr;
                double x = x0 + t * (x1 - x0), y = y0 + t * (y1 - y0);
                if (!double.IsFinite(x) || !double.IsFinite(y)) return this;
                if (start) (x0, y0, r0) = (x, y, 0);
                else (x1, y1, r1) = (x, y, 0);
            }
            return Intersect(m, Math.Min(x0-r0, x1-r1), Math.Min(y0-r0, y1-r1),
                Math.Max(x0+r0, x1+r1), Math.Max(y0+r0, y1+r1));
        }

        public ShadingBounds Intersect(Matrix m, double x0, double y0, double x1, double y1)
        {
            double ax = m.A*x0, bx = m.A*x1, cx = m.C*y0, dx = m.C*y1;
            double ay = m.B*x0, by = m.B*x1, cy = m.D*y0, dy = m.D*y1;
            return new(Math.Max(Left, m.E + Math.Min(ax,bx) + Math.Min(cx,dx)),
                Math.Max(Top, m.F + Math.Min(ay,by) + Math.Min(cy,dy)),
                Math.Min(Right, m.E + Math.Max(ax,bx) + Math.Max(cx,dx)),
                Math.Min(Bottom, m.F + Math.Max(ay,by) + Math.Max(cy,dy)));
        }
    }

    long shadingComponents = 256_000_000;
    long shadingPixels = 32_000_000, shadingWork = 160_000_000;
    public int ShadingDpi { get; init; } = 144;

    // Keep an isolated, bounded RGBA surface per complex shading. Sampling in
    // page space avoids oversized rasters for extreme CTMs or off-page meshes.
    sealed partial class ShadingCanvas
    {
        readonly Interpreter owner;
        readonly Matrix placement, toPixel;
        readonly Func<double[], uint> paint;
        readonly int width, height;
        readonly byte[] pixels;
        readonly byte[]? extra;
        readonly double[] sample;
        public bool Antialias { get; }

        public ShadingCanvas(Interpreter owner, ShadingBounds area, Matrix transform, Func<double[], uint> paint, int channels, bool antialias)
        {
            this.owner = owner;
            this.paint = paint;
            sample = new double[channels];
            double requested = owner.ShadingDpi / 72.0;
            // Keep the sample centres on the same device lattice as the
            // page even when the BBox or cone has fractional bounds.
            area = new(Math.Floor(area.Left*requested)/requested, Math.Floor(area.Top*requested)/requested,
                Math.Ceiling(area.Right*requested)/requested, Math.Ceiling(area.Bottom*requested)/requested);
            double w = area.Right - area.Left, h = area.Bottom - area.Top;
            double maxPixels = Math.Clamp(500_000 * requested * requested, 2_000_000, 16_000_000);
            double maxEdge = owner.ShadingDpi <= 144 ? 4096 : 8192;
            double scale = Math.Min(requested, Math.Min(maxEdge / Math.Max(w,h), Math.Sqrt(maxPixels / (w*h))));
            width = Math.Max(1, (int)Math.Ceiling(w * scale - 1e-9));
            height = Math.Max(1, (int)Math.Ceiling(h * scale - 1e-9));
            // 8.7.4.3. Evaluate four subpixel samples within the existing
            // allocation limits and resolve them only after all mesh patches.
            if (antialias && (long)width*height <= Math.Min(4_000_000,owner.shadingPixels/4))
            {
                Antialias = true;
                width *= 2;
                height *= 2;
            }
            if ((owner.shadingPixels -= (long)width * height) < 0) throw new InvalidDataException("PDF shading pixel limit.");
            placement = new(w, 0, 0, h, area.Left, area.Top);
            toPixel = Matrix.Scale(width / w, height / h).Then(Matrix.Translate(-area.Left, -area.Top)).Then(transform);
            pixels = new byte[width * height * 4];
            if (owner.blending?.Native != null) extra = new byte[width*height];
        }

        public VectorImage Image()
        {
            VectorImage Build(int w, int h, byte[] rgba, byte[]? aux)
            {
                var png = Metafiles.Png.Encode(w,h,rgba);
                owner.PreservePixels(png,w,h,rgba,aux);
                return new(placement,png,false,true,1);
            }
            if (!Antialias) return Build(width,height,pixels,extra);
            // Average premultiplied components to avoid darkening the edges
            // of a coloured mesh against the transparent exterior.
            var result = new byte[width*height];
            var black = extra == null ? null : new byte[width*height/4];
            int target = 0;
            for (int y = 0; y < height; y += 2)
            for (int x = 0; x < width; x += 2)
            {
                int a = (y*width+x)*4, b = a+4, c = a+4*width, d = c+4;
                int alpha = pixels[a+3]+pixels[b+3]+pixels[c+3]+pixels[d+3];
                if (alpha != 0)
                    for (int k = 0; k < 3; k++)
                        result[target+k] = (byte)((pixels[a+k]*pixels[a+3] + pixels[b+k]*pixels[b+3] +
                            pixels[c+k]*pixels[c+3] + pixels[d+k]*pixels[d+3] + alpha/2)/alpha);
                if (extra != null && alpha != 0)
                    black![target/4] = (byte)((extra[a/4]*pixels[a+3] + extra[b/4]*pixels[b+3] +
                        extra[c/4]*pixels[c+3]+extra[d/4]*pixels[d+3]+alpha/2)/alpha);
                result[target+3] = (byte)((alpha+2)/4);
                target += 4;
            }
            return Build(width/2,height/2,result,black);
        }

        void Put(int x, int y, uint color)
        {
            int p = (y * width + x) * 4;
            pixels[p] = (byte)(color >> 16);
            pixels[p+1] = (byte)(color >> 8);
            pixels[p+2] = (byte)color;
            if (extra != null) extra[p/4] = (byte)(color >> 24);
            pixels[p+3] = extra == null ? (byte)(color >> 24) : (byte)255;
        }

        public void FunctionFill(double[] domain)
        {
            var m = toPixel.Invert();
            double[] input = new double[2];
            for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                input[0] = m.A * (x + .5) + m.C * (y + .5) + m.E;
                input[1] = m.B * (x + .5) + m.D * (y + .5) + m.F;
                if (input[0] >= domain[0] && input[0] <= domain[1] && input[1] >= domain[2] && input[1] <= domain[3])
                    Put(x, y, paint(input));
            }
        }

        public void AxialFill(double[] c, double[] domain, bool start, bool end)
        {
            var m = toPixel.Invert();
            double dx = c[2]-c[0], dy = c[3]-c[1], length2 = dx*dx + dy*dy;
            if (length2 == 0) return;
            for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                double px = m.A*(x+.5) + m.C*(y+.5) + m.E - c[0];
                double py = m.B*(x+.5) + m.D*(y+.5) + m.F - c[1];
                double t = (px*dx + py*dy) / length2;
                if ((!start && t < 0) || (!end && t > 1)) continue;
                sample[0] = Parameter(domain,t);
                Put(x,y,paint(sample));
            }
        }

        static double Parameter(double[] domain, double t) => t <= 0 ? domain[0] : t >= 1 ? domain[1] :
            (1-t)*domain[0] + t*domain[1];

        public void RadialFill(double[] c, double[] domain, bool start, bool end)
        {
            var m = toPixel.Invert();
            double dx = c[3] - c[0], dy = c[4] - c[1], dr = c[5] - c[2];
            double a = dx*dx + dy*dy - dr*dr;
            bool Valid(double t) => double.IsFinite(t) && (start || t >= 0) && (end || t <= 1) &&
                Math.FusedMultiplyAdd(t,dr,c[2]) >= 0;
            uint? first = null, last = null;
            for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                double px = m.A * (x + .5) + m.C * (y + .5) + m.E - c[0];
                double py = m.B * (x + .5) + m.D * (y + .5) + m.F - c[1];
                double b = px*dx + py*dy + c[2]*dr, d = px*px + py*py - c[2]*c[2];
                // Solve a*s*s - 2*b*s + d = 0. For a nearly tangent
                // cone the smaller numerator can lose all its significant
                // digits. Recover that root from the product instead.
                double t;
                if (a == 0)
                {
                    if (b == 0 && d != 0) continue;
                    t = b == 0 ? 1 : d/(2*b);
                }
                else
                {
                    double discriminant = Math.FusedMultiplyAdd(-a,d,b*b);
                    if (discriminant < 0) continue;
                    double q = b + Math.CopySign(Math.Sqrt(discriminant),b);
                    double one = q/a, two = q == 0 ? one : d/q;
                    // In increasing s order the last valid circle wins,
                    // even with a decreasing function domain or radius.
                    t = Math.Max(one,two);
                    if (!Valid(t)) t = Math.Min(one,two);
                }
                if (!Valid(t)) continue;
                sample[0] = Parameter(domain,t);
                uint color = t <= 0 ? first ??= paint(sample) : t >= 1 ? last ??= paint(sample) : paint(sample);
                Put(x,y,color);
            }
        }
    }
}
