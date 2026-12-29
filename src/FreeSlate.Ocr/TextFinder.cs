namespace FreeSlate.Ocr;

/// <summary>Finds where text stands in a picture. The network says for each pixel how probably it lies in the middle of a line of text.
/// Areas of such pixels are lines, and the lines are higher and longer than their areas.</summary>
sealed class TextFinder(Network network)
{
    // What the network has been trained with, for blue, green and red.
    static readonly (float,float)[] Scale = [(.485f,.229f),(.456f,.224f),(.406f,.225f)];
    // From which probability on a pixel belongs to a line, and how probable a line has to be as a whole.
    const float Pixel = .3f, Line = .6f;
    // How much a line is larger than its area: this part of the area is laid around it.
    const double Around = 1.5;
    // The sizes the network can work with are multiples of this.
    const int Step = 32;
    // It sees a large picture in several parts of about this size, which overlap each other by twice this margin.
    const int Part = 1920, Margin = 96;

    /// <param name="scale">The size in which the network sees the picture.</param>
    internal List<Strip> Find(Picture picture,double scale,bool parallel,CancellationToken token)
    {
        var found = See(picture,scale,parallel,token);
        // Very large letters fall apart when they are seen that close.
        const int far = 4;
        const double large = 80;
        if (Math.Min(picture.Width,picture.Height)*scale < 2*large) return found;
        foreach (var strip in See(picture,scale/far,parallel,token))
        {
            if (strip.High*scale < large) continue;
            var inside = found.Where(s => strip.Holds(s.X,s.Y)).ToArray();
            // Many small lines look like a large one from far away.
            if (inside.Any(s => s.High < .4*strip.High) || inside.Length == 1 && inside[0].Long > .9*strip.Long) continue;
            found.RemoveAll(inside.Contains);
            found.Add(strip);
        }
        return found;
    }

    List<Strip> See(Picture picture,double scale,bool parallel,CancellationToken token)
    {
        int wide = Math.Max(1,(int)Math.Round(picture.Width*scale)), high = Math.Max(1,(int)Math.Round(picture.Height*scale));
        var (across,down) = (Picture.Shares(picture.Width,wide),Picture.Shares(picture.Height,high));
        var map = Tensor.Rent(1,1,high,wide);
        foreach (var (top,bottom) in Parts(high))
            foreach (var (left,end) in Parts(wide))
            {
                int x = Math.Max(0,left-Margin), y = Math.Max(0,top-Margin), width = (Math.Min(wide,end+Margin)-x+Step-1)/Step*Step, height = (Math.Min(high,bottom+Margin)-y+Step-1)/Step*Step;
                var seen = picture.Scaled(across,down,x,y,width,height,Scale);
                var part = network.Run(seen,parallel,token);
                seen.Return();
                for (int row = top; row < bottom; row++) part.Values.AsSpan((row-y)*width+left-x,end-left).CopyTo(map.Values.AsSpan(row*wide+left));
                part.Return();
            }
        double back = picture.Width/(double)wide;
        var shapes = Areas(map.Span,wide,high).Select(Hull).Select(hull => (Hull:hull,Strip:Least(hull))).Where(s => s.Strip is { } strip && Math.Min(strip.Long,strip.High) >= 3).ToList();
        var (right,below) = Main([.. shapes.Select(s => s.Strip!.Value)]);
        var found = new List<Strip>();
        foreach (var (hull,own) in shapes)
        {
            // What is hardly longer than high does not tell itself where its text goes, and what is as good as parallel to the others is.
            var strip = own!.Value;
            if (strip.Long < 3*strip.High || strip.Right*right+strip.Down*below > .9 && Math.Abs(strip.Right*below-strip.Down*right)*strip.Long < .25*strip.High) strip = Within(hull,right,below);
            double score = Mean(map.Span,wide,high,strip);
            if (score < Line) continue;
            double more = strip.Long*strip.High*Around/(2*(strip.Long+strip.High));
            found.Add(strip with { X = strip.X*back,Y = strip.Y*back,Long = (strip.Long+2*more)*back,High = (strip.High+2*more)*back,Score = score });
        }
        map.Return();
        return found;
    }

    static IEnumerable<(int From,int To)> Parts(int length)
    {
        int count = length <= Part*4/3 ? 1 : (length+Part-1)/Part;
        for (int i = 0; i < count; i++) yield return ((int)((long)length*i/count),(int)((long)length*(i+1)/count));
    }

    /// <summary>The direction of most of the text.</summary>
    internal static (double Right,double Down) Main(IReadOnlyList<Strip> strips)
    {
        var lines = strips.Where(s => s.Long >= 4*s.High).OrderByDescending(s => s.Long).Take(500).ToArray();
        if (lines.Length == 0) return (1,0);
        // Those that go in the same direction, to within five degrees.
        var best = lines.Select(a => lines.Where(b => Math.Abs(a.Right*b.Down-a.Down*b.Right) < .087).ToArray()).MaxBy(group => group.Sum(s => s.Long))!;
        double x = 0, y = 0;
        foreach (var line in best)
        {
            double weight = line.Right*best[0].Right+line.Down*best[0].Down < 0 ? -line.Long : line.Long;
            (x,y) = (x+weight*line.Right,y+weight*line.Down);
        }
        double length = double.Hypot(x,y);
        return (x/length,y/length);
    }

    // Pixels that touch each other, given by the ends of their rows.
    static List<List<(double X,double Y)>> Areas(ReadOnlySpan<float> map,int width,int height)
    {
        var runs = new List<(int Y,int From,int To)>();
        var parents = new List<int>();
        for (int y = 0, before = 0, last = 0; y < height; y++)
        {
            int first = runs.Count, at = before;
            var row = map.Slice(y*width,width);
            for (int x = 0; x < width; x++)
            {
                if (row[x] <= Pixel) continue;
                int from = x;
                while (x < width && row[x] > Pixel) x++;
                int id = runs.Count;
                runs.Add((y,from,x));
                parents.Add(id);
                // Those of the row above that it touches, also at a corner.
                while (at < last && runs[at].To < from) at++;
                for (int k = at; k < last && runs[k].From <= x; k++) parents[Root(k)] = Root(id);
            }
            (before,last) = (first,runs.Count);
        }
        var areas = new Dictionary<int,List<(double,double)>>();
        for (int i = 0; i < runs.Count; i++)
        {
            int root = Root(i);
            if (!areas.TryGetValue(root,out var points)) areas[root] = points = [];
            var (y,from,to) = runs[i];
            points.AddRange([(from,y),(to,y),(from,y+1),(to,y+1)]);
        }
        return [.. areas.Values];

        int Root(int id)
        {
            while (parents[id] != id) id = parents[id] = parents[parents[id]];
            return id;
        }
    }

    // The convex shape around points.
    internal static List<(double X,double Y)> Hull(List<(double X,double Y)> points)
    {
        points.Sort();
        var hull = new List<(double X,double Y)>();
        for (int side = 0; side < 2; side++)
        {
            int begin = hull.Count;
            foreach (var p in side == 0 ? points : Enumerable.Reverse(points))
            {
                while (hull.Count >= begin+2 && (hull[^1].X-hull[^2].X)*(p.Y-hull[^2].Y)-(hull[^1].Y-hull[^2].Y)*(p.X-hull[^2].X) <= 0) hull.RemoveAt(hull.Count-1);
                hull.Add(p);
            }
            hull.RemoveAt(hull.Count-1);
        }
        return hull;
    }

    // The smallest rectangle around a convex shape. One of its sides lies on a side of the shape.
    static Strip? Least(List<(double X,double Y)> hull)
    {
        Strip? best = null;
        for (int i = 0; i < hull.Count; i++)
        {
            var (a,b) = (hull[i],hull[(i+1)%hull.Count]);
            double dx = b.X-a.X, dy = b.Y-a.Y, length = double.Hypot(dx,dy);
            if (length < 1e-9) continue;
            var strip = Within(hull,dx/length,dy/length);
            if (best is not { } known || strip.Long*strip.High < known.Long*known.High) best = strip;
        }
        // Text goes along the longer side, and first of all to the right.
        if (best is not { } found) return null;
        if (found.High > found.Long) found = found with { Right = -found.Down,Down = found.Right,Long = found.High,High = found.Long };
        return found.Right < 0 || found.Right == 0 && found.Down < 0 ? found.Turned() : found;
    }

    /// <summary>The rectangle around points whose text goes in a certain direction.</summary>
    internal static Strip Within(IEnumerable<(double X,double Y)> points,double right,double down)
    {
        double from = double.MaxValue, to = double.MinValue, above = double.MaxValue, below = double.MinValue;
        foreach (var (x,y) in points)
        {
            double along = x*right+y*down, across = y*right-x*down;
            (from,to,above,below) = (Math.Min(from,along),Math.Max(to,along),Math.Min(above,across),Math.Max(below,across));
        }
        double middle = (from+to)/2, half = (above+below)/2;
        return new(middle*right-half*down,middle*down+half*right,right,down,to-from,below-above);
    }

    static double Mean(ReadOnlySpan<float> map,int width,int height,Strip strip)
    {
        var corners = new[] { strip.At(0,0),strip.At(strip.Long,0),strip.At(0,strip.High),strip.At(strip.Long,strip.High) };
        int left = Math.Max(0,(int)corners.Min(c => c.X)), right = Math.Min(width-1,(int)corners.Max(c => c.X)), top = Math.Max(0,(int)corners.Min(c => c.Y)), bottom = Math.Min(height-1,(int)corners.Max(c => c.Y));
        double sum = 0;
        int count = 0;
        for (int y = top; y <= bottom; y++)
            for (int x = left; x <= right; x++)
            {
                double dx = x+.5-strip.X, dy = y+.5-strip.Y;
                if (Math.Abs(dx*strip.Right+dy*strip.Down) > strip.Long/2 || Math.Abs(dy*strip.Right-dx*strip.Down) > strip.High/2) continue;
                sum += map[y*width+x];
                count++;
            }
        return count == 0 ? 0 : sum/count;
    }
}
