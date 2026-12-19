using System.Numerics;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    readonly Dictionary<byte[],VectorMark> groupShapes = [];

    Vector4 SeparateRgb(Vector4 light, Dict? generation, Dict? removal)
    {
        double under = Math.Clamp(1-Math.Max(light.X,Math.Max(light.Y,light.Z)),0,1);
        float k = (float)DeviceFunction(generation,under);
        float u = (float)DeviceFunction(removal,under,-1);
        return ClipComponents(new(light.X+u,light.Y+u,light.Z+u,1-k));
    }

    Func<Vector4,Vector4>? ComponentChange(ProcessSpace source, ProcessSpace destination, State? outer)
    {
        if (source == destination || SameCalibration(source.Profile,destination.Profile)) return null;
        var values = new double[source.Count];
        var reverse = GroupDestination(destination);
        var generation = outer?.BlackGeneration;
        var removal = outer?.UndercolorRemoval;
        var last = new Vector4(-1);
        Vector4 previous = default;
        return light =>
        {
            if (source == NativeGray && destination == NativeCmyk) return new(1,1,1,light.X);
            if (source == NativeCmyk && destination == NativeGray)
            {
                float y = Math.Clamp(.30f*light.X+.59f*light.Y+.11f*light.Z+light.W-1,0,1);
                return new(new Vector3(y),1);
            }
            if (reverse != null)
            {
                source.Values(light,values);
                var pcs = source.Forward?.Pcs(values) ?? Connection(source.Space,values,0,false);
                Span<double> v = stackalloc double[4];
                reverse.FromPcs(pcs,v);
                return destination.Sample(v);
            }
            if (source == NativeRgb && destination == NativeCmyk)
            {
                if (light == last) return previous;
                last = light;
                return previous = SeparateRgb(light,generation,removal);
            }
            if (source == NativeCmyk && destination == NativeRgb)
                return ClipComponents(new(light.X+light.W-1,light.Y+light.W-1,light.Z+light.W-1,1));
            return destination.DisplayInput(source.Display(light,values));
        };
    }

    List<VectorMark> ConvertMembers(List<VectorMark> members, BlendingSpace? source, BlendingSpace? target,
        Matrix transform, double[] box, State? outer)
    {
        if (source == target || members.Count == 0) return members;
        if (target?.Native is { } enclosing)
        {
            // Keep nested groups at full precision. Only the outermost
            // conversion to the display or to a plate needs a stored raster.
            var model = source?.Native ?? NativeRgb;
            if (source?.Native == null) members = BlendingSpace.Convert(members,source,null);
            if (model == enclosing) return members;
            processGroups[members] = new(model,ComponentChange(model,enclosing,outer));
            return [new VectorGroup(members,Isolate:true)];
        }
        if (source?.Native is { } native)
        {
            members = RasterGroup(members,native,transform,box,outer,false);
            source = null;
        }
        return BlendingSpace.Convert(members,source,target);
    }

    // Only the group's contribution crosses the boundary. The outer BM,
    // opacity and soft mask remain attached to its original placement.
    List<VectorMark> RasterGroup(List<VectorMark> members, ProcessSpace source, Matrix transform,
        double[] box, State? outer, bool luminosity)
    {
        var scene = new VectorCanvas(page.Width,page.Height,0,members);
        ValidateScene(scene);
        var area = new ShadingBounds(0,0,page.Width,page.Height);
        if (box is [var x0,var y0,var x1,var y1]) area = area.Intersect(transform,x0,y0,x1,y1);
        if (area.Right <= area.Left || area.Bottom <= area.Top) return [];

        double dpi = Math.Max(1,Device?.Dpi ?? ShadingDpi)/72d;
        double x = Math.Floor(area.Left*dpi)/dpi, y = Math.Floor(area.Top*dpi)/dpi;
        double w = Math.Ceiling(area.Right*dpi)/dpi-x, h = Math.Ceiling(area.Bottom*dpi)/dpi-y;
        double reduction = Math.Min(1,Math.Min(8192/(Math.Max(w,h)*dpi),Math.Sqrt(16_000_000/(w*h*dpi*dpi))));
        if (!(reduction > 0) || w <= 0 || h <= 0) throw new InvalidDataException("PDF component image dimensions.");
        if (reduction < 1) file.Warnings.Add("Reduced PDF transparency group resolution at the raster size limit");
        int cols = Math.Max(1,(int)Math.Round(w*dpi*reduction)), rows = Math.Max(1,(int)Math.Round(h*dpi*reduction));
        long count = (long)cols*rows;
        CompositeCost(count);
        CompositeBytes(4*count);
        int ss = count <= 4_000_000 ? 2 : 1;
        var viewport = Matrix.Scale(cols/w,rows/h).Then(Matrix.Translate(-x,-y));
        var canvas = new ProcessCanvas(this,cols*ss,rows*ss,ss);
        var scan = canvas.Compile(members,viewport,source);
        var row = canvas.Row();
        var sum = new ProcessPixel[cols];
        var rgba = new byte[4*count];
        var values = new double[source.Count];
        var output = Device != null && maskDepth == 0;
        var state = outer ?? new State(Matrix.Identity,[]);
        var previous = (groupDepth,blending,colorResources);
        uint Project(Vector4 v)
        {
            if (luminosity) return source.Luminosity(v,values);
            uint rgb = source.Display(v,values);
            if (maskDepth != 0 || source == NativeSpot) return rgb;
            if (!output && ProofProfile == null && (source.Profile != null || OutputProfile(source.Count) == null))
                return rgb;
            source.Values(v,values);
            if (output && Device is { NativeOutputIntent:true } &&
                SameCalibration(source.Profile,outputBlendProfile))
            {
                int channel = Array.IndexOf(ProcessPlates,Device.Colorant);
                if (source.Count == 4 && channel >= 0) return Light(rgb,values[channel]);
                if (source.Count == 1 && Device.Monochrome) return Light(rgb,1-values[0]);
            }
            if (output) return PrintColor(state,source.Space,values,rgb,false,depth:1,remap:false);
            if (source.Profile == null && source.Calibrated == null && OutputProfile(source.Count) is { } profile) rgb = profile.ToRgb(values);
            return Proof(source.Space,values,rgb,true);
        }

        try
        {
            groupDepth = 0;
            blending = null;
            colorResources = null;
            int dest = 0;
            var last = new Vector4(-1);
            uint cached = 0;
            for (int j = 0; j < rows; j++)
            {
                Device?.CheckCancellation();
                Array.Clear(sum);
                for (int sy = 0; sy < ss; sy++)
                {
                    Array.Clear(row);
                    scan(j*ss+sy,0,row.Length,row);
                    for (int i = 0; i < row.Length; i++)
                    {
                        sum[i/ss].Product += row[i].Product;
                        sum[i/ss].Alpha += row[i].Alpha;
                    }
                }
                for (int i = 0; i < cols; i++, dest += 4)
                {
                    if (sum[i].Alpha <= 0) continue;
                    var light = sum[i].Color;
                    if (last != light) { cached = Project(light); last = light; }
                    rgba[dest] = (byte)(cached>>16);
                    rgba[dest+1] = (byte)(cached>>8);
                    rgba[dest+2] = (byte)cached;
                    rgba[dest+3] = (byte)Math.Round(Math.Min(1,sum[i].Alpha/(ss*ss))*255);
                }
            }
        }
        finally { (groupDepth,blending,colorResources) = previous; }

        var bytes = Metafiles.Png.Encode(cols,rows,rgba);
        if (groupDepth > 1) processImages[bytes] = new(cols,rows,rgba,null);
        if (outer?.Knockout == true && Shape(new VectorGroup(members),true) is { } outline)
            groupShapes[bytes] = outline;
        List<VectorMark> result = [new VectorImage(new(w,0,0,h,x,y),bytes,false,true,1)];
        if (!luminosity)
        {
            // Keep annotation links and accessible glyph labels with the
            // raster. Native text extraction and selection use PdfGlyph.
            void Retain(List<VectorMark> items)
            {
                foreach (var mark in items)
                    switch (mark)
                    {
                        case VectorLink:
                            result.Add(mark);
                            break;
                        case VectorPath { Text: { Length: > 0 } } glyph:
                            result.Add(glyph with { Fill = 0, Stroke = null, Gradient = null });
                            break;
                        case VectorGroup group:
                            Retain(group.Children);
                            break;
                    }
            }
            Retain(members);
        }
        return result;
    }
}
