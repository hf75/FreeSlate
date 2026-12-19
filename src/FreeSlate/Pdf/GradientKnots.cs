namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Discover all known changes of interval before refining a vector
    // gradient. A calculator can branch anywhere, so it stays on the
    // per-pixel path. Never try to infer its continuity from a few samples.
    bool GradientKnots(object? definition, object? space, double[] domain,
        out SortedSet<double> positions, out HashSet<double> jumps)
    {
        var knots = positions = [];
        var edges = jumps = [];
        if (SpaceName(space) is "DeviceN" or "Separation") return false;
        int work = 8192;
        for (int i = 0; i <= 256; i++) knots.Add(i/256.0);

        bool Visit(object? part, double x0, double x1, double t0, double t1, int depth)
        {
            if (--work < 0 || depth > 16 || knots.Count > 4096) return false;
            if (file.Resolve(part) is object?[] functions)
                return functions.All(p => Visit(p,x0,x1,t0,t1,depth+1));
            if (file.Dictionary(part) is not { } fn ||
                file.Numbers(fn.Get("Domain")) is not [var lo,var hi]) return false;
            if (x0 == x1 || lo == hi) return true;
            double Map(double x) => t0 + (t1-t0)*((x-x0)/(x1-x0));
            bool Inside(double t) => t > 0 && t < 1;
            if (Inside(Map(lo))) knots.Add(Map(lo));
            if (Inside(Map(hi))) knots.Add(Map(hi));
            switch (file.Num(fn.Get("FunctionType")))
            {
                case 2:
                    return true;
                case 0:
                {
                    if (file.Numbers(fn.Get("Size")) is not [var size] || size > 4096) return false;
                    double a = 0, b = size-1;
                    if (file.Numbers(fn.Get("Encode")) is [var first,var last]) (a,b) = (first,last);
                    if (a == b) return true;
                    for (int k = 0; k < size; k++)
                    {
                        if (--work < 0) return false;
                        double fraction = (k-a)/(b-a);
                        if (fraction < 0 || fraction > 1) continue;
                        double t = Map(lo+(hi-lo)*fraction);
                        if (Inside(t)) knots.Add(t);
                    }
                    return true;
                }
                case 3:
                {
                    var items = file.Array(fn.Get("Functions"));
                    double[] limits = [lo,.. file.Numbers(fn.Get("Bounds")),hi];
                    var enc = file.Numbers(fn.Get("Encode"));
                    if (limits.Length != items.Length+1 || enc.Length != 2*items.Length) return false;
                    for (int i = 0; i < items.Length; i++)
                    {
                        double left = Map(limits[i]), right = Map(limits[i+1]);
                        if (i > 0 && left is >= 0 and <= 1)
                        {
                            knots.Add(left);
                            edges.Add(left);
                        }
                        if (left != right && Math.Min(left,right) < 1 && Math.Max(left,right) > 0 &&
                            !Visit(items[i],enc[2*i],enc[2*i+1],left,right,depth+1)) return false;
                    }
                    return true;
                }
                default: return false;
            }
        }

        if (!Visit(definition,domain[0],domain[1],0,1,0) || knots.Count > 4096) return false;
        // A stop could be lost on the single-precision backend. In that case
        // sample the original function at each surface coordinate.
        double previous = -1;
        List<double>? redundant = null;
        foreach (double knot in knots)
        {
            if ((float)knot == (float)previous)
            {
                // A knot reached through several affine encodings can be
                // a few binary64 ulps from the same rational base stop.
                // Keep the discontinuity, if any, at a single position.
                if (knot-previous > 1e-14 || edges.Contains(knot) && edges.Contains(previous)) return false;
                double keep = edges.Contains(knot) || knot == 1 ? knot : previous;
                double remove = keep == knot ? previous : knot;
                if (edges.Remove(remove)) edges.Add(keep);
                (redundant ??= []).Add(remove);
                previous = keep;
            }
            else previous = knot;
        }
        if (redundant != null) knots.ExceptWith(redundant);
        return true;
    }
}
