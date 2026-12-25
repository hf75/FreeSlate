namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The lines on a surface chart cut into triangles: its grid along the categories and the series, and the contours where
/// it passes from one band of values to the next, each piece with the band whose line it takes. Wireframes consist of them;
/// filled surfaces have them where their bands have a line.
/// </summary>
sealed class SurfaceLines
{
    readonly List<(double Low, double High)> bands;

    /// <summary>The third corners of the triangles along each edge.</summary>
    readonly Dictionary<((double, double), (double, double)), List<double>> beside = [];

    public SurfaceLines(List<(double Low, double High)> bands, IEnumerable<(double X, double Y, double V)[]> triangles)
    {
        this.bands = bands;
        foreach (var corners in triangles)
        {
            for (var n = 0; n < 3; n++)
            {
                var key = Key(corners[n], corners[(n + 1) % 3]);
                if (!beside.TryGetValue(key, out var thirds))
                    beside[key] = thirds = [];
                thirds.Add(corners[(n + 2) % 3].V);
            }
        }
    }

    static ((double, double), (double, double)) Key((double X, double Y, double V) p, (double X, double Y, double V) q) =>
        (p.X, p.Y).CompareTo((q.X, q.Y)) <= 0 ? ((p.X, p.Y), (q.X, q.Y)) : ((q.X, q.Y), (p.X, p.Y));

    /// <summary>
    /// An edge of the grid, each piece in the line of its band, the first and last bands reaching on below and above their
    /// limits; a level piece on a band boundary belongs to the band of the surface beside it (measured: the band below on
    /// single wireframe cells rising to it, the band above on generated/charts-3d slide 13's back row).
    /// </summary>
    public IEnumerable<(int Band, (double X, double Y, double V) From, (double X, double Y, double V) To)> Edge((double X, double Y, double V) p, (double X, double Y, double V) q)
    {
        var flat = Math.Abs(q.V - p.V) < 1e-12;
        var above = flat && beside.TryGetValue(Key(p, q), out var thirds) && thirds.Any(v => v > p.V) && !thirds.Any(v => v < p.V);
        (double, double, double) At(double t) => (p.X + (q.X - p.X) * t, p.Y + (q.Y - p.Y) * t, p.V + (q.V - p.V) * t);
        for (var band = 0; band < bands.Count; band++)
        {
            var (low, high) = bands[band];
            if (flat)
            {
                if (above ? (band == 0 || p.V >= low) && (band == bands.Count - 1 || p.V < high) : (band == 0 || p.V > low) && (band == bands.Count - 1 || p.V <= high))
                    yield return (band, p, q);
                continue;
            }
            var (lowV, highV) = (band == 0 ? double.NegativeInfinity : low, band == bands.Count - 1 ? double.PositiveInfinity : high);
            var (lo, hi) = ((lowV - p.V) / (q.V - p.V), (highV - p.V) / (q.V - p.V));
            if (lo > hi) (lo, hi) = (hi, lo);
            var (from, to) = (Math.Max(0, lo), Math.Min(1, hi));
            if (to - from >= 1e-9)
                yield return (band, At(from), At(to));
        }
    }

    /// <summary>
    /// The contours on a triangle, in the line of the band below them (measured on single wireframe cells), at the level
    /// <paramref name="top"/> in that of the band above (<see cref="TopContour"/>).
    /// </summary>
    public IEnumerable<(int Band, (double X, double Y, double V) From, (double X, double Y, double V) To)> Contours((double X, double Y, double V)[] corners, double top = double.NaN)
    {
        for (var band = 1; band < bands.Count; band++)
        {
            var level = bands[band].Low;
            // Where the triangle crosses the level: on two of its edges, or at a corner on the level and on the edge across
            // from it (measured: generated/charts-3d slide 13, values on band boundaries); a corner that only touches the
            // level or an edge along it draws no contour.
            var tolerance = 1e-9 * Math.Max(1, Math.Abs(level));
            var crossing = new List<(double X, double Y, double V)>();
            var onLevel = 0;
            for (var e = 0; e < 3; e++)
            {
                var (p, q) = (corners[e], corners[(e + 1) % 3]);
                if (Math.Abs(p.V - level) <= tolerance)
                {
                    onLevel++;
                    crossing.Add((p.X, p.Y, level));
                }
                else if (Math.Abs(q.V - level) > tolerance && (p.V - level) * (q.V - level) < 0)
                {
                    var t = (level - p.V) / (q.V - p.V);
                    crossing.Add((p.X + (q.X - p.X) * t, p.Y + (q.Y - p.Y) * t, level));
                }
            }
            if (crossing.Count == 2 && onLevel < 2)
                yield return (top == level ? band : band - 1, crossing[0], crossing[1]);
        }
    }

    /// <summary>
    /// The level of a plane cell's topmost contour, which a wireframe draws in the band above unless the cell's highest
    /// corner lies on a band boundary (measured: local/wire and wire2, ten plane cells rising to 3 … 10 between boundaries
    /// every 2, one rising to 8); NaN for other cells. The corners <paramref name="a"/> and <paramref name="d"/> lie across
    /// from each other.
    /// </summary>
    public double TopContour(double a, double b, double c, double d)
    {
        var (min, max) = (Math.Min(Math.Min(a, b), Math.Min(c, d)), Math.Max(Math.Max(a, b), Math.Max(c, d)));
        if (Math.Abs(a + d - b - c) > 1e-9 * Math.Max(1, Math.Abs(min) + Math.Abs(max)))
            return double.NaN;
        var levels = bands.Skip(1).Select(band => band.Low).ToList();
        if (levels.Any(level => Math.Abs(level - max) <= 1e-9 * Math.Max(1, Math.Abs(level))))
            return double.NaN;
        var crossed = levels.Where(level => level > min && level < max).ToList();
        return crossed.Count > 0 ? crossed.Max() : double.NaN;
    }
}
