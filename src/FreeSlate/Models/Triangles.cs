using System.Numerics;

namespace FreeSlate.Models;

/// <summary>Cuts flat faces with holes into triangles, by taking off their ears one after another (G. H. Meisters, 1975); holes are joined to the outline around them first.</summary>
static class Triangles
{
    /// <summary>The corners of the triangles, numbered through all outlines; what an odd number of outlines holds is inside.</summary>
    public static List<int> Of(IReadOnlyList<Vector2[]> outlines)
    {
        var (points, rings) = (outlines.SelectMany(o => o).ToArray(), new List<List<int>>());
        var at = 0;
        foreach (var outline in outlines)
        {
            // Points twice in a row make no side.
            var ring = new List<int>();
            for (var i = 0; i < outline.Length; i++)
            {
                if (ring.Count == 0 || points[ring[^1]] != outline[i])
                    ring.Add(at + i);
            }
            while (ring.Count > 1 && points[ring[^1]] == points[ring[0]])
                ring.RemoveAt(ring.Count - 1);
            at += outline.Length;
            if (ring.Count > 2 && Area(ring) != 0)
                rings.Add(ring);
        }
        var depths = rings.Select(r => rings.Count(o => o != r && Inside(points[r[0]], o))).ToList();
        var result = new List<int>();
        for (var i = 0; i < rings.Count; i++)
        {
            if (depths[i] % 2 != 0)
                continue;
            var whole = Area(rings[i]) > 0 ? rings[i] : Enumerable.Reverse(rings[i]).ToList();
            var holes = Enumerable.Range(0, rings.Count).Where(j => depths[j] == depths[i] + 1 && Inside(points[rings[j][0]], rings[i])).Select(j => Area(rings[j]) < 0 ? rings[j] : Enumerable.Reverse(rings[j]).ToList());
            foreach (var hole in holes.OrderByDescending(h => h.Max(p => points[p].X)))
                Join(whole, hole);
            Clip(whole);
        }
        return result;

        double Area(List<int> ring)
        {
            var sum = 0.0;
            for (var i = 0; i < ring.Count; i++)
            {
                var (a, b) = (points[ring[i]], points[ring[(i + 1) % ring.Count]]);
                sum += (double)a.X * b.Y - (double)b.X * a.Y;
            }
            return sum;
        }

        bool Inside(Vector2 p, List<int> ring)
        {
            var inside = false;
            for (var i = 0; i < ring.Count; i++)
            {
                var (a, b) = (points[ring[i]], points[ring[(i + 1) % ring.Count]]);
                if (a.Y > p.Y != b.Y > p.Y && p.X < (b.X - a.X) * (p.Y - a.Y) / (b.Y - a.Y) + a.X)
                    inside = !inside;
            }
            return inside;
        }

        // A way from the hole's rightmost point to a corner of the outline that sees it.
        void Join(List<int> ring, List<int> hole)
        {
            var from = Enumerable.Range(0, hole.Count).MaxBy(i => points[hole[i]].X);
            var p = points[hole[from]];
            var (nearest, best) = (float.PositiveInfinity, -1);
            for (var i = 0; i < ring.Count; i++)
            {
                var (a, b) = (points[ring[i]], points[ring[(i + 1) % ring.Count]]);
                if (a.Y > p.Y == b.Y > p.Y && a.Y != p.Y && b.Y != p.Y || a.Y == b.Y)
                    continue;
                var x = a.X + (p.Y - a.Y) / (b.Y - a.Y) * (b.X - a.X);
                if (x >= p.X && x < nearest && Math.Min(a.Y, b.Y) <= p.Y && Math.Max(a.Y, b.Y) >= p.Y)
                    (nearest, best) = (x, a.X > b.X ? i : (i + 1) % ring.Count);
            }
            if (best < 0)
                return;
            // A corner within the triangle of the point, the place it looks at and that corner stands before it.
            var (hit, corner) = (new Vector2(nearest, p.Y), points[ring[best]]);
            var steepest = float.PositiveInfinity;
            for (var i = 0; i < ring.Count; i++)
            {
                var q = points[ring[i]];
                if (q == corner || q.X < p.X || !Within(q, p, hit, corner))
                    continue;
                var steep = Math.Abs(q.Y - p.Y) / Math.Max(1e-20f, q.X - p.X);
                if (steep < steepest)
                    (steepest, best) = (steep, i);
            }
            // Where an earlier way has doubled the corner, the one whose angle holds the new way.
            var end = points[ring[best]];
            for (var i = 0; i < ring.Count; i++)
            {
                var (a, b) = (points[ring[(i + ring.Count - 1) % ring.Count]], points[ring[(i + 1) % ring.Count]]);
                if (points[ring[i]] == end && (Side(a, end, b) > 0 ? Side(a, end, p) > 0 && Side(end, b, p) > 0 : Side(a, end, p) > 0 || Side(end, b, p) > 0))
                    best = i;
            }
            ring.InsertRange(best + 1, [.. hole.Skip(from), .. hole.Take(from + 1), ring[best]]);
        }

        static double Side(Vector2 a, Vector2 b, Vector2 c) => ((double)b.X - a.X) * ((double)c.Y - a.Y) - ((double)c.X - a.X) * ((double)b.Y - a.Y);

        static bool Within(Vector2 p, Vector2 a, Vector2 b, Vector2 c)
        {
            var (x, y, z) = (Side(a, b, p), Side(b, c, p), Side(c, a, p));
            return x >= 0 && y >= 0 && z >= 0 || x <= 0 && y <= 0 && z <= 0;
        }

        void Clip(List<int> ring)
        {
            var (i, since) = (0, 0);
            while (ring.Count > 3)
            {
                i %= ring.Count;
                var (before, here, after) = (ring[(i + ring.Count - 1) % ring.Count], ring[i], ring[(i + 1) % ring.Count]);
                var (a, b, c) = (points[before], points[here], points[after]);
                var side = Side(a, b, c);
                // What crosses itself has no ears at last; its corners are taken as they come.
                if (side > 0 && !ring.Exists(r => r != before && r != here && r != after && points[r] is var p && p != a && p != b && p != c && Within(p, a, b, c)) || side == 0 || since > ring.Count)
                {
                    if (side != 0)
                        result.AddRange([before, here, after]);
                    ring.RemoveAt(i);
                    since = 0;
                    i = i > 0 ? i - 1 : 0;
                }
                else
                    (i, since) = (i + 1, since + 1);
            }
            if (Side(points[ring[0]], points[ring[1]], points[ring[2]]) != 0)
                result.AddRange(ring);
        }
    }
}
