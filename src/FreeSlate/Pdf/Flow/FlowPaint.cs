using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>A picture of a page as a file, without an edge that is not seen, and the part of it that is left.</summary>
        internal (byte[] Data,(double X,double Y,double R,double T) Part) Exported(FlowMark own,uint tint,CancellationToken token)
        {
            using var part = file.Part();
            var (data,_,left) = Reader(Page(own.Item.Page),token).Exported(((ContentTrace.ImageMark)own.Mark).Image,own.Run.Resources,tint,trim:true);
            return (data,left);
        }

        /// <summary>The color of which most of something is that does not belong to the paper: the color of letters in a picture of them.</summary>
        internal uint? Shade(FlowMark own,CancellationToken token)
        {
            if (own.Mark is ContentTrace.PathMark path) return path.Fills is { Pattern:not null } ? Gradient(own,token)?.At(.5) : (path.Fill ? path.Fills : path.Strokes)?.Color ?? 0xff000000;
            if (own.Mark is not ContentTrace.ImageMark image) return null;
            using var part = file.Part();
            try
            {
                var (wide,high,rgba) = Reader(Page(own.Item.Page),token).Colored(image.Image,own.Run.Resources,image.Fills is { Pattern:null } paint ? paint.Color : 0xff000000);
                var counts = new Dictionary<int,(double Count,double R,double G,double B)>();
                bool open = false;
                for (int i = 0, step = Math.Max(1,wide*high/100_000); i < wide*high; i += step)
                {
                    var (r,g,b,a) = (rgba[i*4],rgba[i*4+1],rgba[i*4+2],rgba[i*4+3]/255.0);
                    open |= a < .5;
                    if (a < .1) continue;
                    var known = counts.GetValueOrDefault(r >> 5 << 10 | g >> 5 << 5 | b >> 5);
                    a *= a;
                    counts[r >> 5 << 10 | g >> 5 << 5 | b >> 5] = (known.Count+a,known.R+a*r,known.G+a*g,known.B+a*b);
                }
                if (counts.Count == 0) return null;
                var all = counts.Values.Select(c => (c.Count,R:c.R/c.Count,G:c.G/c.Count,B:c.B/c.Count)).OrderByDescending(c => c.Count).ToArray();
                var most = all[0];
                // Without transparent parts the paper is what there is most of. The letters are what differs most from it.
                if (!open && all.Length > 1) most = all.Where(c => c.Count > .01*all.Sum(o => o.Count)).MaxBy(c => Math.Abs(c.R-all[0].R)+Math.Abs(c.G-all[0].G)+Math.Abs(c.B-all[0].B));
                return 0xff000000 | (uint)Math.Round(most.R) << 16 | (uint)Math.Round(most.G) << 8 | (uint)Math.Round(most.B);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { return null; }
        }

        /// <summary>The gradient with which something is filled. None if it is something more complicated.</summary>
        internal FlowGradient? Gradient(FlowMark own,CancellationToken token)
        {
            using var part = file.Part();
            var (shading,at) = own.Mark switch
            {
                ContentTrace.ShadingMark mark => (mark.Shading,mark.Ctm),
                ContentTrace.PathMark { Fills: { Pattern: { } pattern } fills } when file.Dictionary(pattern.Get("Shading")) is { } chosen => (chosen,fills.Base.Then(Interpreter.MatrixOf(file.Numbers(pattern.Get("Matrix"))))),
                _ => (null,default)
            };
            try
            {
                return shading == null ? null : Reader(Page(own.Item.Page),token).Gradient(shading,at);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { return null; }
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>Colors that go over into each other.</summary>
    /// <param name="From">Where the first one is on the page: a point of a line across the direction, or the middle of circles.</param>
    /// <param name="To">Where the last one is. The distance is the radius of the last circle.</param>
    /// <param name="Stops">The colors between them, from 0 to 1.</param>
    sealed record FlowGradient(bool Round,(double X,double Y) From,(double X,double Y) To,List<(double At,uint Color)> Stops)
    {
        /// <summary>The color at some place, also in front of the first one and behind the last one.</summary>
        internal uint At(double place)
        {
            if (place <= Stops[0].At) return Stops[0].Color;
            for (int i = 1; i < Stops.Count; i++)
                if (place <= Stops[i].At) return Mixed(Stops[i-1].Color,Stops[i].Color,(place-Stops[i-1].At)/Math.Max(1e-9,Stops[i].At-Stops[i-1].At));
            return Stops[^1].Color;
        }

        static uint Mixed(uint a,uint b,double share)
        {
            uint result = 0;
            for (int shift = 24; shift >= 0; shift -= 8) result |= (uint)Math.Round((a >> shift & 255)*(1-share)+(b >> shift & 255)*share) << shift;
            return result;
        }

        /// <summary>The fewest colors from which all others follow.</summary>
        internal static List<(double At,uint Color)> Fewest(uint[] colors)
        {
            var kept = new SortedSet<int> { 0,colors.Length-1 };
            Part(0,colors.Length-1);
            return [.. kept.Select(i => (i/(double)(colors.Length-1),colors[i]))];

            void Part(int from,int to)
            {
                int most = 2, at = 0;
                for (int i = from+1; i < to; i++)
                {
                    uint wanted = Mixed(colors[from],colors[to],(i-from)/(double)(to-from));
                    int off = 0;
                    for (int shift = 0; shift < 24; shift += 8) off = Math.Max(off,Math.Abs((int)(wanted >> shift & 255)-(int)(colors[i] >> shift & 255)));
                    if (off > most) (most,at) = (off,i);
                }
                if (at == 0) return;
                kept.Add(at);
                Part(from,at);
                Part(at,to);
            }
        }
    }

    sealed partial class Interpreter
    {
        // 8.7.4.5.3, 8.7.4.5.4. A gradient along a line, or from a point to a circle around it.
        internal FlowGradient? Gradient(Dict shading,Matrix at)
        {
            int type = (int)file.Num(shading.Get("ShadingType"));
            if (type is not (2 or 3) || file.Numbers(shading.Get("Coords")) is not { } coords || coords.Length != 2*type || file.Resolve(shading.Get("Function")) is not { } wanted) return null;
            var space = file.Resolve(shading.Get("ColorSpace"));
            int channels = Components(space);
            if (channels is < 1 or > PdfFile.MaxColorComponents) return null;
            var domain = file.Numbers(shading.Get("Domain"));
            if (domain.Length != 2) domain = [0,1];
            var function = PrepareFunction(wanted);
            var range = file.ImageRanges(space,channels);
            var colors = new uint[65];
            for (int i = 0; i < colors.Length; i++)
            {
                var values = function([domain[0]+(domain[1]-domain[0])*i/(colors.Length-1)]);
                if (values.Length != channels) return null;
                for (int k = 0; k < channels; k++)
                    if (range[2*k] <= range[2*k+1]) values[k] = Math.Clamp(values[k],range[2*k],range[2*k+1]);
                colors[i] = Color(space,values);
            }
            var stops = FlowGradient.Fewest(colors);
            if (type == 2)
            {
                // The lines of equal color stay such lines, but they need not be upright to the way between the two points any more.
                var (from,to) = (at.Map((coords[0],coords[1])),at.Map((coords[2],coords[3])));
                double dx = coords[2]-coords[0], dy = coords[3]-coords[1];
                if (dx == 0 && dy == 0) return null;
                var (x,y) = at.Map((coords[0]-dy,coords[1]+dx));
                double lineX = x-from.X, lineY = y-from.Y, length = double.Hypot(lineX,lineY);
                if (length < 1e-9) return null;
                double way = ((to.X-from.X)*-lineY+(to.Y-from.Y)*lineX)/length;
                return new(false,from,(from.X-lineY/length*way,from.Y+lineX/length*way),stops);
            }
            // The smaller circle is the first one.
            var (inner,outer) = ((X:coords[0],Y:coords[1],R:coords[2]),(X:coords[3],Y:coords[4],R:coords[5]));
            if (inner.R > outer.R)
            {
                (inner,outer) = (outer,inner);
                stops = [.. stops.Select(s => (1-s.At,s.Color)).Reverse()];
            }
            if (outer.R <= 0) return null;
            double begin = inner.R/outer.R, scale = Math.Sqrt(Math.Abs(at.A*at.D-at.B*at.C));
            if (begin > 0) stops = [.. stops.Select(s => (begin+(1-begin)*s.At,s.Color))];
            var middle = at.Map((outer.X,outer.Y));
            return new(true,middle,(middle.X+outer.R*scale,middle.Y),stops);
        }
    }
}
