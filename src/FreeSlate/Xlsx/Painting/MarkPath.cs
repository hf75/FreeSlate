namespace FreeSlate.Xlsx.Painting;

/// <summary>The outlines of the arrows and circles that auditing draws over the cells, as the data of paths whose places a function writes.</summary>
readonly struct MarkPath(Func<double, double, string> at)
{
    public string Line((double X, double Y) from, (double X, double Y) to) => $"M{at(from.X, from.Y)}L{at(to.X, to.Y)}";

    public string Box(double left, double top, double right, double bottom) => $"M{at(left, top)}L{at(right, top)}L{at(right, bottom)}L{at(left, bottom)}Z";

    public string Oval(double left, double top, double right, double bottom)
    {
        // Four curves; what is a quarter of an ellipse differs from one of them by less than a thousandth.
        const double bend = 0.5523;
        var (x, y, a, b) = ((left + right) / 2, (top + bottom) / 2, (right - left) / 2, (bottom - top) / 2);
        return $"M{at(x + a, y)}C{at(x + a, y + b * bend)} {at(x + a * bend, y + b)} {at(x, y + b)}C{at(x - a * bend, y + b)} {at(x - a, y + b * bend)} {at(x - a, y)}"
            + $"C{at(x - a, y - b * bend)} {at(x - a * bend, y - b)} {at(x, y - b)}C{at(x + a * bend, y - b)} {at(x + a, y - b * bend)} {at(x + a, y)}Z";
    }

    /// <summary>The round point an arrow begins with.</summary>
    public string Dot((double X, double Y) place, double radius) => Oval(place.X - radius, place.Y - radius, place.X + radius, place.Y + radius);

    /// <summary>A square on its corner around a place, from which its corners are so far.</summary>
    public string Lozenge((double X, double Y) place, double radius) =>
        $"M{at(place.X - radius, place.Y)}L{at(place.X, place.Y - radius)}L{at(place.X + radius, place.Y)}L{at(place.X, place.Y + radius)}Z";

    /// <summary>The place so far from one on the way to another; behind the one where the way is negative.</summary>
    public static (double X, double Y) Along((double X, double Y) from, (double X, double Y) to, double way) =>
        Distance(from, to) is > 0 and var length ? (from.X + (to.X - from.X) * way / length, from.Y + (to.Y - from.Y) * way / length) : from;

    public static double Distance((double X, double Y) from, (double X, double Y) to) => Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));

    /// <summary>The tip an arrow ends with, so long, and to each side so wide; empty for an arrow that leads nowhere.</summary>
    public string Head((double X, double Y) from, (double X, double Y) to, double back, double side)
    {
        if (Distance(from, to) is not (> 0 and var length))
            return "";
        var (dx, dy, foot) = ((to.X - from.X) / length, (to.Y - from.Y) / length, Along(to, from, back));
        return $"M{at(to.X, to.Y)}L{at(foot.X - dy * side, foot.Y + dx * side)}L{at(foot.X + dy * side, foot.Y - dx * side)}Z";
    }

    public string Dashes((double X, double Y) from, (double X, double Y) to, double dash, double gap)
    {
        var (length, dashes) = (Distance(from, to), new List<string>());
        for (var way = 0.0; way < length && dashes.Count < 1_000; way += dash + gap)
            dashes.Add(Line(Along(from, to, way), Along(from, to, Math.Min(length, way + dash))));
        return string.Concat(dashes);
    }

    /// <summary>The lines of the sign for another sheet, below the band at its top.</summary>
    public string Rules(double left, double top, double wide, double high)
    {
        var path = this;
        return string.Concat(new[] { 0.5, 0.75 }.Select(share => path.Line((left, top + high * share), (left + wide, top + high * share)))
            .Concat(new[] { 1 / 3.0, 2 / 3.0 }.Select(share => path.Line((left + wide * share, top + high / 4), (left + wide * share, top + high)))));
    }
}
