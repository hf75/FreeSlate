using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>The pixels of a picture that lie in some areas, as parts of its rows.</summary>
sealed class PixelAreas
{
    readonly List<(int From,int To)>?[] rows;

    PixelAreas(int width,int height) => (Width,rows) = (width,new List<(int,int)>?[height]);

    internal int Width { get; }
    internal int Height => rows.Length;

    /// <summary>Whether there is any.</summary>
    internal bool Any { get; private set; }

    /// <summary>Whether a pixel reaches into an area and does not belong to it, because much of it lies outside.</summary>
    internal bool Partly { get; private set; }

    /// <param name="areas">The areas in the unit square the picture fills (8.9.5.1).</param>
    /// <param name="large">Whether a pixel is so large that one that only reaches into an area stays.</param>
    internal static PixelAreas Of(IReadOnlyList<ConvexArea> areas,int width,int height,bool large)
    {
        const double little = .01;
        var result = new PixelAreas(width,height);
        var grid = new Matrix(width,0,0,-height,0,height);
        foreach (var area in areas)
        {
            if (area.Mapped(grid) is not { } own || own.Without(little) is not { } inner) continue;
            var touched = new PixelAreas(width,height);
            touched.Add(inner,false);
            if (!touched.Any) continue;
            if (large)
            {
                var whole = new PixelAreas(width,height);
                whole.Add(own.With(little),true);
                for (int y = 0; y < height; y++)
                {
                    var (some,all) = (touched.rows[y],whole.rows[y]);
                    result.Partly |= some != null && (all == null || all[0] != some[0]);
                }
                touched = whole;
            }
            for (int y = 0; y < height; y++)
                if (touched.rows[y] is { } row) (result.rows[y] ??= []).AddRange(row);
            result.Any |= touched.Any;
        }
        return result;
    }

    // What a convex shape has of each row: the pixels it touches or the ones that lie in it.
    void Add(ConvexArea area,bool whole)
    {
        var (_,low,_,high) = area.Box;
        int first = Math.Max(0,(int)Math.Floor(Math.Max(low,-1))), end = Math.Min(Height,(int)Math.Ceiling(Math.Min(high,Height)));
        for (int y = first; y < end; y++)
        {
            double from, to;
            if (whole)
            {
                var (above,below) = (Cut(area,y,y),Cut(area,y+1,y+1));
                (from,to) = (Math.Ceiling(Math.Max(above.From,below.From)),Math.Floor(Math.Min(above.To,below.To)));
            }
            else
            {
                (from,to) = Cut(area,y,y+1);
                (from,to) = (Math.Floor(from),Math.Ceiling(to));
            }
            if (!(Math.Max(0,from) < Math.Min(Width,to))) continue;
            rows[y] = [((int)Math.Max(0,from),(int)Math.Min(Width,to))];
            Any = true;
        }
    }

    // From where to where a shape goes between two heights.
    static (double From,double To) Cut(ConvexArea area,double low,double high)
    {
        double from = double.MaxValue, to = double.MinValue;
        var corners = area.Corners;
        for (int i = 0; i < corners.Length; i++)
        {
            var (a,b) = (corners[i],corners[(i+1)%corners.Length]);
            if (a.Y >= low && a.Y <= high) Reach(a.X);
            foreach (double y in new[] { low,high })
                if (a.Y < y && b.Y > y || a.Y > y && b.Y < y) Reach(a.X+(b.X-a.X)*(y-a.Y)/(b.Y-a.Y));
        }
        return (from,to);

        void Reach(double x) => (from,to) = (Math.Min(from,x),Math.Max(to,x));
    }

    internal IReadOnlyList<(int From,int To)> Row(int y) => rows[y] ?? (IReadOnlyList<(int,int)>)[];

    internal bool Has(int x,int y)
    {
        if (rows[y] is { } row)
            foreach (var (from,to) in row)
                if (x >= from && x < to) return true;
        return false;
    }

    /// <summary>The same in a grid in which several pixels share a value, which goes with the first of them.</summary>
    internal PixelAreas Shared(int width,int height,double across,double down)
    {
        var result = new PixelAreas(width,height) { Any = Any };
        for (int y = 0; y < Height; y++)
        {
            if (rows[y] is not { } row) continue;
            for (int at = Math.Min(height-1,(int)Math.Floor(y*down+1e-9)); at < Math.Min(height,(int)Math.Ceiling((y+1)*down-1e-9)); at++)
            {
                var target = result.rows[at] ??= [];
                foreach (var (from,to) in row)
                {
                    var part = (Math.Min(width-1,(int)Math.Floor(from*across+1e-9)),Math.Min(width,(int)Math.Ceiling(to*across-1e-9)));
                    if (!target.Contains(part)) target.Add(part);
                }
            }
        }
        return result;
    }
}
