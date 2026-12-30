using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

/// <summary>A line straight across a page or down it, wherever it comes from: drawn, or a box as thin as a line.</summary>
/// <param name="At">Where it stands: its height for one across, else its distance from the left.</param>
readonly record struct PageRule(double At, double From, double To)
{
    public double Length => To - From;
}

/// <summary>The lines of a page that may be the borders of tables, and its pictures.</summary>
sealed class PageRules
{
    /// <summary>A box higher and wider than that is a surface, not a line.</summary>
    const double Thick = 3.5;

    public List<PageRule> Across { get; private set; } = [];
    public List<PageRule> Down { get; private set; } = [];

    /// <summary>The sides of boxes that are filled, such as the shading behind words.</summary>
    public List<PageRule> Sides { get; } = [];

    /// <summary>Those boxes, but white ones.</summary>
    public List<(double Left, double Top, double Right, double Bottom)> Boxes { get; } = [];
    public List<(double Left, double Top, double Right, double Bottom)> Pictures { get; } = [];

    public static PageRules Read(PageScene scene)
    {
        var rules = new PageRules();
        var all = (double.NegativeInfinity, double.NegativeInfinity, double.PositiveInfinity, double.PositiveInfinity);
        foreach (var item in scene.Items)
        {
            if (item is VectorCanvas canvas)
                rules.Add(canvas.Marks, all);
        }
        rules.Across = Joined(rules.Across);
        rules.Down = Joined(rules.Down);
        return rules;
    }

    void Add(List<VectorMark> marks, (double Left, double Top, double Right, double Bottom) clip)
    {
        foreach (var mark in marks)
        {
            switch (mark)
            {
                case VectorGroup group:
                {
                    var inner = clip;
                    foreach (var shape in group.Clip ?? [])
                    {
                        if (Bounds(PathData.Read(shape.Data, shape.Transform)) is { } b)
                            inner = (Math.Max(inner.Left, b.Left), Math.Max(inner.Top, b.Top), Math.Min(inner.Right, b.Right), Math.Min(inner.Bottom, b.Bottom));
                    }
                    if (inner.Right >= inner.Left && inner.Bottom >= inner.Top)
                        Add(group.Children, inner);
                    break;
                }
                case VectorPath { Text: null } path:
                    Add(path, clip);
                    break;
                case VectorImage { Transform: var m }:
                {
                    var (left, right) = (Math.Min(m.E + Math.Min(0, m.A), m.E + m.C + Math.Min(0, m.A)), Math.Max(m.E + Math.Max(0, m.A), m.E + m.C + Math.Max(0, m.A)));
                    var (top, bottom) = (Math.Min(m.F + Math.Min(0, m.B), m.F + m.D + Math.Min(0, m.B)), Math.Max(m.F + Math.Max(0, m.B), m.F + m.D + Math.Max(0, m.B)));
                    (left, top, right, bottom) = (Math.Max(left, clip.Left), Math.Max(top, clip.Top), Math.Min(right, clip.Right), Math.Min(bottom, clip.Bottom));
                    if (right > left && bottom > top)
                        Pictures.Add((left, top, right, bottom));
                    break;
                }
            }
        }
    }

    void Add(VectorPath path, (double Left, double Top, double Right, double Bottom) clip)
    {
        List<PathData.Piece> pieces;
        try
        {
            pieces = PathData.Read(path.Shape.Data, path.Shape.Transform);
        }
        catch (FormatException)
        {
            return;
        }
        if (path.Stroke is { Color: > 0x00ffffff })
        {
            var (start, at) = ((X: 0.0, Y: 0.0), (X: 0.0, Y: 0.0));
            foreach (var piece in pieces)
            {
                switch (piece.Kind)
                {
                    case 'M':
                        start = at = piece.First;
                        break;
                    case 'L':
                        Line(at, piece.First);
                        at = piece.First;
                        break;
                    case 'C':
                        at = piece.End;
                        break;
                    case 'Z':
                        Line(at, start);
                        at = start;
                        break;
                }
            }
        }
        if (path.Fill is > 0x00ffffff)
        {
            // Each figure by itself: a program may draw all borders of a table as one path of boxes.
            for (var from = 0; from < pieces.Count;)
            {
                var to = from + 1;
                while (to < pieces.Count && pieces[to].Kind != 'M')
                    to++;
                if (Bounds(pieces[from..to]) is { } b && !pieces[from..to].Exists(p => p.Kind == 'C'))
                {
                    if (b.Bottom - b.Top <= Thick && b.Right - b.Left > b.Bottom - b.Top)
                        Line((b.Left, (b.Top + b.Bottom) / 2), (b.Right, (b.Top + b.Bottom) / 2));
                    else if (b.Right - b.Left <= Thick)
                        Line(((b.Left + b.Right) / 2, b.Top), ((b.Left + b.Right) / 2, b.Bottom));
                    else
                    {
                        Sides.Add(new PageRule(b.Left, b.Top, b.Bottom));
                        Sides.Add(new PageRule(b.Right, b.Top, b.Bottom));
                        if (path.Fill != 0xffffffff)
                            Boxes.Add(b);
                    }
                }
                from = to;
            }
        }

        void Line((double X, double Y) a, (double X, double Y) b)
        {
            if (Math.Abs(a.Y - b.Y) <= 0.2 && a.X != b.X)
            {
                var (y, from, to) = ((a.Y + b.Y) / 2, Math.Max(Math.Min(a.X, b.X), clip.Left), Math.Min(Math.Max(a.X, b.X), clip.Right));
                if (y >= clip.Top - Thick && y <= clip.Bottom + Thick && to > from)
                    Across.Add(new PageRule(y, from, to));
            }
            else if (Math.Abs(a.X - b.X) <= 0.2 && a.Y != b.Y)
            {
                var (x, from, to) = ((a.X + b.X) / 2, Math.Max(Math.Min(a.Y, b.Y), clip.Top), Math.Min(Math.Max(a.Y, b.Y), clip.Bottom));
                if (x >= clip.Left - Thick && x <= clip.Right + Thick && to > from)
                    Down.Add(new PageRule(x, from, to));
            }
        }
    }

    static (double Left, double Top, double Right, double Bottom)? Bounds(List<PathData.Piece> pieces)
    {
        var (left, top, right, bottom) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (var piece in pieces)
        {
            if (piece.Kind == 'Z')
                continue;
            foreach (var (x, y) in piece.Kind == 'C' ? (ReadOnlySpan<(double, double)>)[piece.First, piece.Second, piece.End] : [piece.First])
                (left, top, right, bottom) = (Math.Min(left, x), Math.Min(top, y), Math.Max(right, x), Math.Max(bottom, y));
        }
        return left > right ? null : (left, top, right, bottom);
    }

    /// <summary>Pieces of one line, as those of the cells beside each other or of dashes, are one line.</summary>
    internal static List<PageRule> Joined(List<PageRule> rules)
    {
        const double Near = 1, Gap = 3;
        var lines = new List<PageRule>();
        rules.Sort((a, b) => a.At != b.At ? a.At.CompareTo(b.At) : a.From.CompareTo(b.From));
        for (var from = 0; from < rules.Count;)
        {
            var to = from + 1;
            while (to < rules.Count && rules[to].At - rules[to - 1].At <= Near && rules[to].At - rules[from].At <= 2 * Near)
                to++;
            PageRule? open = null;
            foreach (var rule in rules[from..to].OrderBy(r => r.From))
            {
                if (open is { } o && rule.From <= o.To + Gap)
                    open = o with { To = Math.Max(o.To, rule.To) };
                else
                {
                    if (open != null)
                        lines.Add(open.Value);
                    open = rule;
                }
            }
            lines.Add(open!.Value);
            from = to;
        }
        // What is shorter than letters are high frames nothing.
        lines.RemoveAll(l => l.Length < 4);
        return lines;
    }
}
