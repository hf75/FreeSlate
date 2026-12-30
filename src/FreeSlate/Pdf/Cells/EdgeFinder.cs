namespace FreeSlate.Pdf;

/// <summary>An edge has to be between two places, because something ends before it and something else begins behind it.</summary>
/// <param name="At">Where it would be at its best.</param>
/// <param name="Weight">What it costs if it is a point beside that.</param>
readonly record struct EdgeClaim(double Low,double High,double At,double Weight);

/// <summary>What an edge between two places costs, because something would be divided by it.</summary>
readonly record struct EdgeCut(double Low,double High,double Cost);

/// <summary>Finds the edges of the rows or of the columns of a sheet: as few as possible, but one for each claim.</summary>
static class EdgeFinder
{
    /// <summary>A claim that lies farther from its best place costs no more than this distance does.</summary>
    const double Far = 40;

    /// <param name="each">What an edge costs by itself.</param>
    internal static double[] Find(IReadOnlyList<EdgeClaim> claims,IReadOnlyList<EdgeCut> cuts,double each,CancellationToken token)
    {
        var wanted = Merge(claims);
        if (wanted.Count == 0) return [];
        double[] places = [.. wanted.SelectMany(Places).Order()];
        int count = 1;
        for (int i = 1; i < places.Length; i++)
            if (places[i]-places[count-1] > .02) places[count++] = places[i];
        places = places[..count];
        var own = Costs(places,cuts,each);
        // The best way to each place: which one comes before it, and what all of them cost so far.
        var best = new double[count+1];
        var before = new int[count+1];
        Array.Fill(best,double.PositiveInfinity);
        int first = 0;
        for (int from = -1; from < count; from++)
        {
            if ((from & 15) == 0) token.ThrowIfCancellationRequested();
            double sum = from < 0 ? 0 : best[from], place = from < 0 ? double.NegativeInfinity : places[from];
            if (double.IsPositiveInfinity(sum)) continue;
            while (first < wanted.Count && wanted[first].At < place) first++;
            // What the claims between the two places cost of which the second one is too far away to serve them.
            for (int to = from+1; to <= count; to++)
            {
                double next = to == count ? double.PositiveInfinity : places[to], cost = sum+(to == count ? 0 : own[to]);
                bool open = false;
                for (int k = first; k < wanted.Count && wanted[k].At < next; k++)
                {
                    var (low,high,at,weight) = wanted[k];
                    double way = Math.Min(place >= low ? at-place : double.PositiveInfinity,next <= high ? next-at : double.PositiveInfinity);
                    if (double.IsPositiveInfinity(way))
                    {
                        open = true;
                        break;
                    }
                    cost += weight*Math.Min(Far,way);
                    if (cost >= best[to]) break;
                }
                // No place behind this one could serve that claim either.
                if (open) break;
                if (cost < best[to]) (best[to],before[to]) = (cost,from);
            }
        }
        var result = new List<double>();
        for (int at = double.IsPositiveInfinity(best[count]) ? -1 : before[count]; at >= 0; at = before[at]) result.Add(places[at]);
        result.Reverse();
        return [.. result];
    }

    static IEnumerable<double> Places(EdgeClaim claim)
    {
        double near = Math.Min(.3,(claim.High-claim.Low)/2);
        yield return claim.At;
        yield return claim.Low+near;
        yield return claim.High-near;
    }

    // Claims for the same place are one. Those that begin or end there can have come from many rows.
    static List<EdgeClaim> Merge(IReadOnlyList<EdgeClaim> claims)
    {
        var result = new List<EdgeClaim>();
        foreach (var claim in claims.Select(Sound).OrderBy(c => c.At))
        {
            if (result.Count != 0 && result[^1] is var last && claim.At-last.At < .6)
            {
                var (low,high,weight) = (Math.Max(last.Low,claim.Low),Math.Min(last.High,claim.High),last.Weight+claim.Weight);
                double at = weight > 0 ? (last.At*last.Weight+claim.At*claim.Weight)/weight : last.At;
                if (high-low > .1 && at >= low && at <= high)
                {
                    result[^1] = new(low,high,at,weight);
                    continue;
                }
            }
            result.Add(claim);
        }
        result.Sort((a,b) => a.At.CompareTo(b.At));
        return result;

        static EdgeClaim Sound(EdgeClaim claim) => claim.High > claim.Low ? claim with { At = Math.Clamp(claim.At,claim.Low,claim.High) } : new((claim.Low+claim.High)/2-.05,(claim.Low+claim.High)/2+.05,(claim.Low+claim.High)/2,claim.Weight);
    }

    static double[] Costs(double[] places,IReadOnlyList<EdgeCut> cuts,double each)
    {
        // What begins and ends at which place is enough to know what lies over it.
        var change = new double[places.Length+1];
        foreach (var (low,high,cost) in cuts)
        {
            int from = After(low), to = After(high);
            if (from >= to) continue;
            change[from] += cost;
            change[to] -= cost;
        }
        var result = new double[places.Length];
        double sum = each;
        for (int i = 0; i < places.Length; i++) result[i] = Math.Max(each,sum += change[i]);
        return result;

        int After(double at)
        {
            int index = Array.BinarySearch(places,at);
            return index < 0 ? ~index : index;
        }
    }
}
