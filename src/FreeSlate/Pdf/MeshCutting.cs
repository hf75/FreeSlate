using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    /// <summary>8.7.4.5.5 to 8.7.4.5.8. A shading without the triangles and patches that lie in some areas. The fields of the
    /// others stay as they are stored.</summary>
    /// <param name="areas">The areas in the space of the shading.</param>
    /// <returns>The shading itself if it has none there, and null if it has no others.</returns>
    internal Dict? Cut(Dict shading,IReadOnlyList<ConvexArea> areas)
    {
        int type = (int)file.Num(shading.Get("ShadingType"));
        if (type is not (>= 4 and <= 7)) return shading;
        int coord = (int)file.Num(shading.Get("BitsPerCoordinate")), component = (int)file.Num(shading.Get("BitsPerComponent")), flag = (int)file.Num(shading.Get("BitsPerFlag"));
        var decode = file.Numbers(shading.Get("Decode"));
        int channels = file.Resolve(shading.Get("Function")) != null || SpaceName(shading.Get("ColorSpace")) is "I" or "Indexed" ? 1 : Components(shading.Get("ColorSpace"));
        if (coord is not (1 or 2 or 4 or 8 or 12 or 16 or 24 or 32) || component is not (1 or 2 or 4 or 8 or 12 or 16) || type != 5 && flag is not (2 or 4 or 8) ||
            channels < 1 || decode.Length != 4+2*channels) return null;
        var data = file.Decode(shading);
        long bit = 0, end = data.LongLength*8;
        if (type == 5) flag = 8;
        long[] Read(int count,int bits)
        {
            var values = new long[count];
            for (int i = 0; i < count; i++) values[i] = ReadField(data,ref bit,bits);
            return values;
        }
        (double X,double Y) Place(long[] point)
        {
            double most = (1L << coord)-1;
            return (decode[0]+point[0]/most*(decode[1]-decode[0]),decode[2]+point[1]/most*(decode[3]-decode[2]));
        }
        bool Inside(IEnumerable<long[]> points)
        {
            var places = points.Select(Place).ToArray();
            return areas.Any(a => places.All(p => a.Outside(p) <= 1e-6*Math.Sqrt(a.Size)));
        }
        var output = new MemoryStream();
        int buffer = 0, count = 0, dropped = 0, kept = 0;
        void Write(long value,int bits)
        {
            for (int i = bits-1; i >= 0; i--)
            {
                buffer = buffer << 1 | (int)(value >> i & 1);
                if (++count != 8) continue;
                output.WriteByte((byte)buffer);
                buffer = count = 0;
            }
        }
        void Pad()
        {
            while (count != 0) Write(0,1);
        }

        if (type is 4 or 5)
        {
            (long[] Point,long[] Color) Vertex()
            {
                var vertex = (Read(2,coord),Read(channels,component));
                bit = bit+7 & ~7L;
                return vertex;
            }
            void Triangle(params ReadOnlySpan<(long[] Point,long[] Color)> corners)
            {
                TraceToken.ThrowIfCancellationRequested();
                if (Inside([corners[0].Point,corners[1].Point,corners[2].Point])) { dropped++; return; }
                kept++;
                foreach (var (point,color) in corners)
                {
                    Write(0,flag);
                    foreach (long v in point) Write(v,coord);
                    foreach (long v in color) Write(v,component);
                    Pad();
                }
            }
            if (type == 4)
            {
                (long[] Point,long[] Color) a = default, b = default, c = default;
                while (bit < end)
                {
                    int edge = (int)(ReadField(data,ref bit,flag) & 3);
                    if (edge == 0)
                    {
                        a = Vertex();
                        bit += flag;
                        b = Vertex();
                        bit += flag;
                        c = Vertex();
                    }
                    else
                    {
                        if (edge == 3 || a.Point == null) return null;
                        if (edge == 1) a = b;
                        (b,c) = (c,Vertex());
                    }
                    Triangle(a,b,c);
                }
            }
            else
            {
                int columns = (int)file.Num(shading.Get("VerticesPerRow"));
                if (columns is < 2 or > 65536) return null;
                var above = new (long[],long[])[columns];
                for (int i = 0; i < columns; i++) above[i] = Vertex();
                while (bit < end)
                {
                    var below = new (long[],long[])[columns];
                    for (int i = 0; i < columns; i++) below[i] = Vertex();
                    for (int i = 0; i+1 < columns; i++)
                    {
                        Triangle(above[i],above[i+1],below[i]);
                        Triangle(above[i+1],below[i],below[i+1]);
                    }
                    above = below;
                }
            }
        }
        else
        {
            if (PatchAlignment(data,type,coord,component,flag,channels,ref shadingWork) is not { } align) return null;
            long[][] points = [], colors = [];
            while (end-bit > 7)
            {
                int edge = (int)(ReadField(data,ref bit,flag) & 3);
                if (edge != 0 && points.Length == 0) return null;
                long[][] shared = edge == 0 ? [] : [..Enumerable.Range(0,4).Select(i => points[(3*edge+i)%12])], ends = edge == 0 ? [] : [colors[edge],colors[(edge+1)%4]];
                points = [..shared,..Enumerable.Range(0,(type == 6 ? 12 : 16)-shared.Length).Select(_ => Read(2,coord))];
                colors = [..ends,..Enumerable.Range(0,4-ends.Length).Select(_ => Read(channels,component))];
                if (align) bit = bit+7 & ~7L;
                if (Inside(points)) { dropped++; continue; }
                kept++;
                Write(0,flag);
                foreach (var point in points)
                    foreach (long v in point) Write(v,coord);
                foreach (var color in colors)
                    foreach (long v in color) Write(v,component);
            }
            Pad();
        }
        if (dropped == 0) return shading;
        if (kept == 0) return null;
        var result = PageOverlay.Stream(output.ToArray(),ObjectPlan.Copy(shading,"Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL","VerticesPerRow"));
        if (type == 5) (result["ShadingType"],result["BitsPerFlag"]) = (4d,(double)flag);
        return result;
    }
}
