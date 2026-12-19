using System.Numerics;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // One row of premultiplied samples per active layer. Coverage tracks the
    // group's contribution independently of any non-isolated backdrop (11.4).
    struct ProcessPixel
    {
        public Vector4 Product;
        public float Alpha, Coverage;
        public readonly Vector4 Color => Alpha <= 0 ? Vector4.Zero : ClipComponents(Product/Alpha);

        public void Add(Vector4 color, float a, string blend = "normal", byte keep = 0, bool modern = true)
        {
            if (a <= 0) return;
            if (Alpha > 0 && (blend != "normal" || keep != 0))
            {
                var b = Color;
                if (keep != 0)
                {
                    // The blend function supplies cb on the intersection.
                    // The uncovered fraction still contributes cs (11.3.6).
                    var retained = Vector4.Lerp(color,b,Alpha);
                    if ((keep & 1) != 0) color.X = retained.X;
                    if ((keep & 2) != 0) color.Y = retained.Y;
                    if ((keep & 4) != 0) color.Z = retained.Z;
                    if ((keep & 8) != 0) color.W = retained.W;
                }
                if (blend != "normal")
                    color = Vector4.Lerp(color, ComponentBlends.Apply(b,color,blend,modern), Alpha);
            }
            Product = (1-a)*Product + a*color;
            Alpha += (1-Alpha)*a;
            Coverage += (1-Coverage)*a;
        }
    }

    sealed partial class ProcessCanvas(Interpreter owner, int width, int height, int samples)
    {
        internal delegate void Scan(int y, int left, int right, ProcessPixel[] destination);
        readonly VectorStrokeAdjustment adjustment = new();
        readonly Stack<ProcessPixel[]> free = [];
        readonly Dictionary<(VectorGeometry,Matrix,VectorPen?),Coverage> outlines = [];

        public ProcessPixel[] Row()
        {
            if (free.TryPop(out var row)) return row;
            owner.CompositeBytes(24L*width);
            return new ProcessPixel[width];
        }

        ProcessPixel[] Clear(int left, int right)
        {
            var row = Row();
            Array.Clear(row,left,right-left);
            return row;
        }

        Coverage Outline(VectorGeometry shape, Matrix viewport, VectorPen? pen = null)
        {
            var key = (shape,viewport,pen);
            if (outlines.TryGetValue(key,out var result)) return result;
            var builder = new CoverageBuilder(owner,width,height,samples);
            builder.Add(shape,viewport,pen);
            return outlines[key] = builder.Finish();
        }

        static Scan Clip(Coverage coverage, Scan paint)
        {
            return (y,left,right,destination) =>
            {
                var line = coverage.At(y);
                for (int i = 0; i < line.Length && line[i] < right; i += 2)
                {
                    int start = Math.Max(left,line[i]), end = Math.Min(right,line[i+1]);
                    if (end > start) paint(y,start,end,destination);
                }
            };
        }

        public Scan Compile(List<VectorMark> marks, Matrix viewport, ProcessSpace space, int depth = 0)
        {
            if (depth >= 192) throw new InvalidDataException("PDF component replay nesting limit.");
            owner.CompositeBytes(96L+marks.Count*80L);
            var actions = new List<Scan>(marks.Count);
            foreach (var mark in marks)
            {
                switch (mark)
                {
                    case VectorGroup group:
                        actions.Add(Group(group,viewport,space,depth+1));
                        break;
                    case VectorImage image:
                        actions.Add(Picture(image,viewport));
                        break;
                    case VectorPath path:
                        if (path.Fill != null || path.Gradient != null)
                            actions.Add(Path(path,viewport,space,false));
                        if (path.Stroke != null) actions.Add(Path(path,viewport,space,true));
                        break;
                    case VectorTile tile:
                        actions.Add(Tile(tile,viewport,space,depth+1));
                        break;
                }
            }
            return (y,left,right,dst) =>
            {
                owner.CompositeCost(actions.Count);
                foreach (var paint in actions) paint(y,left,right,dst);
            };
        }

        Scan Path(VectorPath path, Matrix viewport, ProcessSpace space, bool stroke)
        {
            uint rgba = stroke ? path.Stroke!.Color : path.Fill ?? 0xffffffff;
            bool stored = owner.processPaints.TryGetValue(path.Shape,out var native);
            var paint = stored ? stroke ? native.Stroke : native.Fill : new NativePaint(space.DisplayInput(rgba));
            float alpha = (rgba>>24)/255f;
            if (stroke && adjustment.Apply(path,viewport,out _) is { } adjusted) path = adjusted;
            var coverage = Outline(path.Shape,viewport,stroke ? path.Stroke : null);
            if (!stroke && path.Gradient is { } gradient)
            {
                var inverse = Matrix.Scale(samples,samples).Then(viewport).Then(path.Shape.Transform).Invert();
                var coords = gradient.Coordinates;
                return Clip(coverage,(y,left,right,destination) =>
                {
                    owner.CompositeCost(right-left);
                    for (int x = left; x < right; x++)
                    {
                        double u = inverse.A*(x+.5) + inverse.C*(y+.5) + inverse.E - coords[0];
                        double v = inverse.B*(x+.5) + inverse.D*(y+.5) + inverse.F - coords[1];
                        double dx = coords[2]-coords[0], dy = coords[3]-coords[1];
                        double t = coords.Length == 6 ? double.Hypot(u,v)/coords[5] : (u*dx+v*dy)/(dx*dx+dy*dy);
                        if (!double.IsFinite(t) || t < 0 && !gradient.ExtendStart || t > 1 && !gradient.ExtendEnd) continue;
                        t = Math.Clamp(t,0,1);
                        int n = gradient.Colors.Length;
                        double p = t*(n-1);
                        if (gradient.Offsets is { } stops)
                        {
                            int i = Array.BinarySearch(stops,t);
                            if (i < 0) i = ~i-1;
                            i = Math.Clamp(i,0,n-1);
                            while (i+1 < n && t >= stops[i+1]) i++;
                            p = i+1 == n ? i : i + (t-stops[i])/(stops[i+1]-stops[i]);
                        }
                        int index = Math.Clamp((int)p,0,n-1);
                        var a = gradient.Colors[index];
                        var b = gradient.Colors[Math.Min(index+1,n-1)];
                        destination[x].Add(Vector4.Lerp(space.DisplayInput(a),space.DisplayInput(b),(float)(p-index)),alpha);
                    }
                });
            }
            return Clip(coverage,(y,left,right,destination) =>
            {
                owner.CompositeCost(right-left);
                for (int x = left; x < right; x++) destination[x].Add(paint.Color,alpha,keep:paint.Keep);
            });
        }

        Scan Picture(VectorImage image, Matrix viewport)
        {
            if (!owner.processImages.TryGetValue(image.Bytes,out var source))
                throw new InvalidDataException("PDF component image samples unavailable.");
            var m = Matrix.Scale(samples,samples).Then(viewport).Then(image.Transform);
            var inverse = m.Invert();
            var shape = new VectorGeometry("M0 0h1v1h-1Z",image.Transform);
            var coverage = Outline(shape,viewport);
            int w = source.Width, h = source.Height;
            Vector4 Pixel(int u, int v, float weight, ref float alpha)
            {
                int i = Math.Clamp(v,0,h-1)*w+Math.Clamp(u,0,w-1);
                var rgba = source.Rgba;
                float a = rgba[4*i+3]*(weight/255);
                alpha += a;
                return new Vector4(rgba[4*i],rgba[4*i+1],rgba[4*i+2],source.Black?[i] ?? 255)*(a/255);
            }
            return Clip(coverage,(y,left,right,dst) =>
            {
                owner.CompositeCost(right-left);
                for (int x = left; x < right; x++)
                {
                    double u = (inverse.A*(x+.5) + inverse.C*(y+.5) + inverse.E)*w;
                    double v = (inverse.B*(x+.5) + inverse.D*(y+.5) + inverse.F)*h;
                    float a = 0;
                    Vector4 product;
                    if (!image.Interpolate) product = Pixel((int)u,(int)v,1,ref a);
                    else
                    {
                        int i = (int)Math.Floor(u-.5), j = (int)Math.Floor(v-.5);
                        float fx = (float)(u-.5-i), fy = (float)(v-.5-j);
                        product = Pixel(i,j,(1-fx)*(1-fy),ref a)+Pixel(i+1,j,fx*(1-fy),ref a)
                            +Pixel(i,j+1,(1-fx)*fy,ref a)+Pixel(i+1,j+1,fx*fy,ref a);
                    }
                    if (a > 0) dst[x].Add(product/a,Math.Min(1,a)*(float)image.Opacity,keep:image.RetainedPlates);
                }
            });
        }

        static int Byte(float sample) => (int)Math.Round(Math.Clamp(sample,0,1)*255);

        static Vector4 ApplyTransfer(VectorTransfer transfer, Vector4 c)
        {
            float r = transfer.Red[Byte(c.X)]/255f;
            float g = transfer.Green[Byte(c.Y)]/255f;
            float b = transfer.Blue[Byte(c.Z)]/255f;
            if (transfer.Matrix is not { } m) return new(r,g,b,c.W);
            float Channel(int i) => Math.Clamp(m[i]*r+m[i+1]*g+m[i+2]*b+m[i+4],0,1);
            return new(Channel(0),Channel(5),Channel(10),c.W);
        }

        Scan Group(VectorGroup group, Matrix viewport, ProcessSpace parent, int depth)
        {
            bool modern = owner.ModernBlends;
            var boundary = owner.processGroups.GetValueOrDefault(group.Children);
            var space = boundary?.Space ?? parent;
            var members = Compile(group.Children,viewport,space,depth);
            var backdrop = group.Backdrop == null ? null : Compile(group.Backdrop,viewport,space,depth);
            var mask = group.Mask == null ? null : Compile(group.Mask,viewport,NativeRgb,depth);
            var convert = boundary?.Convert;
            bool layer = backdrop != null || mask != null || group.Isolate || group.Blend != "normal" ||
                group.Opacity != 1 || group.Transfer != null || convert != null;
            // 11.7.4.3. First overprint the elementary paint in an
            // implicit non-isolated group, then blend that group's result.
            // Reuse the current row rather than replaying all earlier marks.
            bool inherit = layer && !group.Isolate && backdrop == null &&
                (owner.ProcessProfile(space) || space == NativeSpot || owner.Device is { Process:true }) &&
                convert == null && owner.NeedsBackdrop(group.Children);
            Scan draw = layer ? Composite : members;
            if (group.Clip is not { } clips) return draw;
            if (clips.Count == 1) return Clip(Outline(clips[0],viewport),draw);
            var builder = new CoverageBuilder(owner,width,height,samples);
            foreach (var clip in clips) builder.Add(clip,viewport);
            return Clip(builder.Finish(),draw);

            void Composite(int y, int left, int right, ProcessPixel[] dst)
            {
                owner.CompositeCost(right-left);
                var row = Clear(left,right);
                ProcessPixel[]? before = null, opacity = null;
                if (inherit)
                {
                    before = dst;
                    Array.Copy(dst,left,row,left,right-left);
                    for (int x = left; x < right; x++) row[x].Coverage = 0;
                }
                else if (backdrop != null)
                {
                    backdrop(y,left,right,row);
                    before = Row();
                    Array.Copy(row,left,before,left,right-left);
                    for (int x = left; x < right; x++) row[x].Coverage = 0;
                }
                members(y,left,right,row);
                if (mask != null)
                {
                    opacity = Clear(left,right);
                    mask(y,left,right,opacity);
                }
                for (int x = left; x < right; x++)
                {
                    float a = row[x].Coverage;
                    if (a <= 0) continue;
                    // Composite on the inherited backdrop, then remove the
                    // part of it still showing through the group's own alpha.
                    var c = before == null ? row[x].Color :
                        ClipComponents((row[x].Product-(1-a)*before[x].Product)/a);
                    if (convert != null) c = convert(c);
                    if (group.Transfer != null) c = ApplyTransfer(group.Transfer,c);
                    if (opacity != null)
                    {
                        Vector4 p = opacity[x].Product;
                        float t = group.Luminosity ? .30f*p.X+.59f*p.Y+.11f*p.Z : opacity[x].Alpha;
                        if (group.MaskTransfer is { } tr) t = tr[Byte(t)]/255f;
                        a *= group.InvertMask ? 1-t : t;
                    }
                    dst[x].Add(c,a*(float)group.Opacity,group.Blend,modern:modern);
                }
                free.Push(row);
                if (before != null && !inherit) free.Push(before);
                if (opacity != null) free.Push(opacity);
            }
        }

        Scan Tile(VectorTile tile, Matrix viewport, ProcessSpace model, int depth)
        {
            var grid = VectorTileGrid.Fit(tile,viewport,true);
            var matrix = viewport.Then(grid.Transform);
            double w = double.Hypot(matrix.A,matrix.B)*tile.Width*samples;
            double h = double.Hypot(matrix.C,matrix.D)*tile.Height*samples;
            if (!double.IsFinite(w+h) || w > 16384 || h > 16384)
                throw new InvalidDataException("PDF component tile dimensions limit.");
            int cols = Math.Max(1,(int)Math.Ceiling(w)), rows = Math.Max(1,(int)Math.Ceiling(h));
            owner.CompositeBytes(24L*cols*rows);
            var cell = new ProcessCanvas(owner,cols,rows,1);
            var transform = Matrix.Scale(cols/tile.Width,rows/tile.Height).Then(Matrix.Translate(-tile.X,-tile.Y));
            var draw = grid.Cells.Select(copy => cell.Compile(tile.Cell,transform.Then(copy),model,depth)).ToArray();
            var data = new ProcessPixel[rows][];
            for (int j = 0; j < rows; j++)
            {
                var line = data[j] = new ProcessPixel[cols];
                foreach (var paint in draw) paint(j,0,cols,line);
            }
            var inverse = transform.Then(Matrix.Scale(samples,samples).Then(matrix).Invert());
            static int Mod(double x, int period) => (int)((Math.Floor(x)%period + period)%period);
            return (y,left,right,destination) =>
            {
                owner.CompositeCost(right-left);
                for (int x = left; x < right; x++)
                {
                    int u = Mod(inverse.A*(x+.5) + inverse.C*(y+.5) + inverse.E,cols);
                    int v = Mod(inverse.B*(x+.5) + inverse.D*(y+.5) + inverse.F,rows);
                    var p = data[v][u];
                    destination[x].Add(p.Color,p.Alpha);
                }
            };
        }
    }
}
