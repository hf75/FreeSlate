using System.Runtime.CompilerServices;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Cells drawn as slanted boxes, since their text is turned to something between level and upright. In Excel they are those that hold something, be it a text
/// without a letter or a number whose format shows none, and have a line at one of their edges, but no merged ones (measured in its prints at ten angles):
/// <list type="bullet">
/// <item>The box stands on its cell's bottom; its top lies as far aside as the text's slant has it over the height of the row. Its fill, the lines at its sides
/// and above it and its text go along. An edge between two such cells leans as the one behind it does.</item>
/// <item>Under a box that is filled shows the fill of the level cell it leans away from, over all of its column, also through other filled boxes between them;
/// the line above that cell runs on to where the box's own begins, if it has one.</item>
/// <item>The lines between level cells a box leans over are left out.</item>
/// </list>
/// In files of other programs (measured with LibreOffice 26.8) they are all those whose text is turned so and does not stand within its cell (style:rotation-align),
/// also empty ones and those without lines. Their boxes stand on the edge the file names, half to either side of the middle. Each has its own lines at all its
/// sides, whose ends run into the margins of the page; behind the first cell of a sheet or a page lies its own fill or that of the one before.
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>How far the bottom and the top of a slanted box lie to the right of their places, in pixels.</summary>
    readonly record struct Slant(double Foot, double Head)
    {
        /// <summary>The side of the cell whose fill shows behind the box: the one it leans away from.</summary>
        public int From => Head > 0 || Head == 0 && Foot > 0 ? -1 : 1;
    }

    /// <summary>
    /// The slanted cells by their rows and columns in the part once they are found, with those beside it that lie over it (their columns are below 0 or from the
    /// count on), and the lines of the edges that lean, taken out of those of the level ones: the ones before columns and the ones above rows.
    /// </summary>
    Dictionary<(int Row, int Column), Slant>? slants;
    readonly Dictionary<(int Row, int Edge), Edge> leaning = [], risen = [];

    /// <summary>The first and the last of the columns of each row that has slanted cells.</summary>
    readonly Dictionary<int, (int First, int Last)> spans = [];

    /// <summary>Where the columns beside the part begin, by their distance from it.</summary>
    readonly List<double> before = [], after = [];

    /// <summary>How a cell of the part is slanted; null for one that is level.</summary>
    Slant? SlantOf(int i, int j) => FindSlants() && slants!.TryGetValue((i, j), out var slant) ? slant : null;

    /// <summary>How the edge before a column leans: as the cell behind it does, else as the one before.</summary>
    Slant? LeanOf(int i, int edge) => SlantOf(i, edge) ?? SlantOf(i, edge - 1);

    /// <summary>How far left of its place a slanted edge stands.</summary>
    double LeftOfEdge => device.OnPaper && !Exact(device) ? 4 : 0;

    /// <summary>Where a column of the part or beside it begins; past the last one, where that ends.</summary>
    double Beginning(int j)
    {
        if (j >= 0 && j <= columns.Length)
            return xs[j];
        var (known, step) = j < 0 ? (before, -1) : (after, 1);
        var distance = j < 0 ? -j : j - columns.Length;
        while (known.Count < distance)
        {
            var column = j < 0 ? columns[0] - 1 - known.Count : columns[^1] + 1 + known.Count;
            known.Add((known.Count > 0 ? known[^1] : j < 0 ? xs[0] : xs[^1]) + step * ((uint)column < Grid.Columns ? device.ColumnWidth(column) : 0));
        }
        return known[distance - 1];
    }

    /// <summary>The sheet's column at an index of the part or beside it.</summary>
    int ColumnAt(int j) => j < 0 ? columns[0] + j : j >= columns.Length ? columns[^1] + 1 + j - columns.Length : columns[j];

    /// <summary>The format of a cell of the part or beside it.</summary>
    CellFormat? Look(int i, int j) => j >= -1 && j <= columns.Length ? Format(i, j) : (uint)SheetRow(i) < Grid.Rows && (uint)ColumnAt(j) < Grid.Columns ? Style(SheetRow(i), ColumnAt(j)) : null;

    /// <summary>The lines before and above a cell, which beside the part are found from the cells at both their sides.</summary>
    Edge Before(int i, int edge) => edge >= 0 && edge <= columns.Length ? vertical[i, edge] : Heavier(EdgeAt(i, edge - 1, RightEdge), EdgeAt(i, edge, LeftEdge), ByCell, ByCell);

    Edge Above(int i, int j) => j >= 0 && j < columns.Length ? horizontal[i, j] : Heavier(EdgeAt(i - 1, j, BottomEdge), EdgeAt(i, j, TopEdge), ByCell, ByCell);

    /// <summary>Finds the slanted cells, and says whether there are any.</summary>
    bool FindSlants()
    {
        if (slants != null)
            return slants.Count > 0;
        slants = [];
        if (device.Slope == 0 || rows.Length == 0 || columns.Length == 0 || device.Formulas)
            return false;
        Lined();
        for (var i = 0; i < rows.Length; i++)
        {
            var reach = (ys[i + 1] - ys[i]) * device.Slope;
            if (reach <= 0)
                continue;
            var (first, last) = (int.MaxValue, int.MinValue);
            for (var j = 0; j < columns.Length; j++)
                Find(j);
            var exact = Exact(device);
            for (var j = -1; !exact && !Apart && ColumnAt(j) >= 0 && Beginning(j + 1) + reach > xs[0]; j--)
                Find(j);
            for (var j = columns.Length; !exact && ColumnAt(j) < Grid.Columns && Beginning(j) - reach < xs[^1]; j++)
                Find(j);
            if (first <= last)
            {
                spans[i] = (first, last);
                if (!exact)
                    Lean(i, first, last);
            }

            void Find(int j)
            {
                if (Measured(i, j) is not { } slant)
                    return;
                slants[(i, j)] = slant;
                (first, last) = (Math.Min(first, j), Math.Max(last, j));
            }
        }
        return slants.Count > 0;
    }

    /// <summary>How a cell of the part or beside it is slanted.</summary>
    Slant? Measured(int i, int j)
    {
        if (Look(i, j) is not { } format || Math.Abs(format.Alignment.Degrees) is not (> 0 and < 90) || Beginning(j + 1) <= Beginning(j) || sheet.MergedAt(rows[i], ColumnAt(j)) != null)
            return null;
        var aside = (ys[i + 1] - ys[i]) / Math.Tan(format.Alignment.Degrees * Math.PI / 180);
        if (Exact(device))
        {
            return sheet.Workbook.Said!.RoomAt(sheet, rows[i], ColumnAt(j)).Room.Edge switch
            {
                SaidEdge.Bottom => new(0, aside),
                SaidEdge.Top => new(-aside, 0),
                SaidEdge.Center => new(-aside / 2, aside / 2),
                _ => null,
            };
        }
        ref readonly var cell = ref sheet.Cells.Find(rows[i], ColumnAt(j));
        return Unsafe.IsNullRef(in cell) || cell.Kind == ValueKind.Empty && !cell.HasFormula || Before(i, j).IsNone && Before(i, j + 1).IsNone && Above(i, j).IsNone && Above(i + 1, j).IsNone
            ? null : new(0, aside);
    }

    /// <summary>Takes the lines of a row that lean out of those of the level edges, and those that a slanted box lies over away.</summary>
    void Lean(int i, int first, int last)
    {
        for (var j = first; j <= last; j++)
        {
            if (!slants!.ContainsKey((i, j)))
                continue;
            risen[(i, j)] = Above(i, j);
            if (j >= 0 && j < columns.Length)
                horizontal[i, j] = default;
        }
        for (var edge = first; edge <= last + 1; edge++)
        {
            if (LeanOf(i, edge) != null)
                leaning[(i, edge)] = Before(i, edge);
        }
        for (var edge = first; edge <= last + 1; edge++)
        {
            if (LeanOf(i, edge) is not { } lean)
                continue;
            Clear(edge);
            var top = Beginning(edge) + lean.Head;
            for (var (step, over) = (Math.Sign(lean.Head), edge + Math.Sign(lean.Head)); over >= 0 == step > 0 || over <= columns.Length == step < 0; over += step)
            {
                if (step > 0 ? over > columns.Length || Beginning(over) >= top : over < 0 || Beginning(over) <= top)
                    break;
                if (LeanOf(i, over) == null)
                    Clear(over);
            }
        }

        void Clear(int edge)
        {
            if (edge < 0 || edge > columns.Length)
                return;
            vertical[i, edge] = default;
            openVertical.Add((i, edge));
        }
    }

    /// <summary>The fills of the slanted cells, which lie over those of the level ones, and what shows behind them.</summary>
    void SlantedFills()
    {
        if (!FindSlants())
            return;
        foreach (var (i, span) in spans.OrderBy(s => s.Key))
        {
            for (var j = Math.Max(0, span.First); j <= Math.Min(columns.Length - 1, span.Last); j++)
            {
                if (SlantOf(i, j) is { } slant && Filled(Look(i, j), out _) && Behind(i, j, slant.From) is { } fill)
                    Fill(fill, xs[j], ys[i], xs[j + 1], ys[i + 1]);
            }
        }
        var drawn = new List<SceneItem>();
        foreach (var (i, span) in spans.OrderBy(s => s.Key))
        {
            for (var j = span.First; j <= span.Last; j++)
            {
                if (SlantOf(i, j) is not { } slant || !Filled(Look(i, j), out var fill))
                    continue;
                var exact = Exact(device);
                var (left, right) = exact ? (slant, slant) : (LeanOf(i, j)!.Value, LeanOf(i, j + 1)!.Value);
                var (x0, x1) = (Beginning(j) - LeftOfEdge, Beginning(j + 1) - LeftOfEdge);
                (double X, double Y)[] corners = [(x0 + left.Foot, ys[i + 1]), (x1 + right.Foot, ys[i + 1]), (x1 + right.Head, ys[i]), (x0 + left.Head, ys[i])];
                if (!exact)
                    openHorizontal.Add((j, i + 1));
                if (fill.Pattern != FillPattern.Solid || fill.Gradient != null)
                    continue;
                var color = Color(fill.Foreground, Ink);
                drawn.Add(new PathsItem([new PathItem(Polygon(corners.Select(c => (flow.X(c.X), c.Y))), color, null, 0)]));
                if (!exact)
                    drawn.Add(new RectItem(flow.X(x0 + left.Foot, x1 - x0) * Pt, ys[i + 1] * Pt, (x1 - x0) * Pt, Thin * Pt, color));
            }
        }
        if (drawn.Count > 0)
            items.Add(Within(drawn));
    }

    /// <summary>
    /// What shows behind a slanted cell that is filled: the fill of the level one it leans away from, over all of its column, handed on by filled ones between them that
    /// lean as it does.
    /// </summary>
    CellFill? Behind(int i, int j, int step)
    {
        var (exact, k) = (Exact(device), j);
        do
        {
            k += step;
            // Beside the page every cell counts as a level one there, and before the first column the first.
            if (exact && (k < 0 || k >= columns.Length))
                return Filled(Look(i, (uint)ColumnAt(k) < Grid.Columns ? k : k - step), out var own) ? own : null;
            if ((uint)ColumnAt(k) >= Grid.Columns || !exact && Apart && k < 0)
                return null;
        } while (Measured(i, k) is { } slant && slant.From == step && Filled(Look(i, k), out _));
        return (exact ? Measured(i, k) is not { } other || other.From != step : Measured(i, k) == null) && Filled(Look(i, k), out var fill) ? fill : null;
    }

    /// <summary>Items cut at the edges of the part's cells: a little inside its left and its top one, as much beyond the others.</summary>
    ClipItem Within(List<SceneItem> drawn)
    {
        var width = xs[^1] - xs[0];
        return new(flow.X(xs[0] + LeftOfEdge, width) * Pt, (ys[0] + LeftOfEdge) * Pt, width * Pt, (ys[^1] - ys[0]) * Pt, drawn);
    }

    /// <summary>The lines at the sides of slanted cells and above them.</summary>
    List<SceneItem> SlantedLines()
    {
        var lines = new List<SceneItem>();
        if (Exact(device))
        {
            SaidLines(lines);
            return lines;
        }
        foreach (var (i, span) in spans.OrderBy(s => s.Key))
        {
            for (var j = span.First; j <= span.Last + 1; j++)
            {
                if (LeanOf(i, j) is { } lean && leaning.TryGetValue((i, j), out var side) && !side.IsNone)
                    LeaningLine(side, Beginning(j) - LeftOfEdge + lean.Foot, ys[i + 1], Beginning(j) - LeftOfEdge + lean.Head, ys[i], lines);
                if (SlantOf(i, j) is not { } slant || !risen.TryGetValue((i, j), out var top) || top.IsNone)
                    continue;
                var (from, to) = (Beginning(j) + LeanOf(i, j)!.Value.Head, Beginning(j + 1) + LeanOf(i, j + 1)!.Value.Head);
                // The line above the level cell it leans away from runs on to it.
                if (slant.Head > 0 && Above(i, j - 1) is { IsNone: false } before && SlantOf(i, j - 1) == null)
                    Stroke(before, true, ys[i] - before.Width / 2, Beginning(j), from, lines);
                if (slant.Head < 0 && Above(i, j + 1) is { IsNone: false } behind && SlantOf(i, j + 1) == null)
                    Stroke(behind, true, ys[i] - behind.Width / 2, to - LeftOfEdge, Beginning(j + 1), lines);
                if (to > from)
                    Stroke(top, true, ys[i] - top.Width / 2, from - LeftOfEdge, to, lines);
            }
        }
        return lines.Count > 0 ? [Within(lines)] : [];
    }

    /// <summary>The lines of the slanted cells of a file of another program, each cell's own unless its neighbour's is heavier, in place of those of the level edges.</summary>
    void SaidLines(List<SceneItem> drawn)
    {
        foreach (var (i, span) in spans.OrderBy(s => s.Key))
        {
            for (var j = span.First; j <= span.Last; j++)
            {
                if (SlantOf(i, j) is not { } slant)
                    continue;
                var (left, right) = (Heavier(EdgeAt(i, j - 1, RightEdge), EdgeAt(i, j, LeftEdge), ByCell, ByCell), Heavier(EdgeAt(i, j + 1, LeftEdge), EdgeAt(i, j, RightEdge), ByCell, ByCell));
                var (top, bottom) = (Heavier(EdgeAt(i - 1, j, BottomEdge), EdgeAt(i, j, TopEdge), ByCell, ByCell), Heavier(EdgeAt(i + 1, j, TopEdge), EdgeAt(i, j, BottomEdge), ByCell, ByCell));
                (vertical[i, j], vertical[i, j + 1], horizontal[i, j], horizontal[i + 1, j]) = (default, default, default, default);
                var (height, aside) = (ys[i + 1] - ys[i], slant.Head - slant.Foot);
                var longer = Math.Sqrt(height * height + aside * aside) / height / 2;
                foreach (var (edge, x) in ((Edge, double)[])[(left, xs[j]), (right, xs[j + 1])])
                {
                    if (!edge.IsNone)
                        LeaningLine(edge, x + slant.Foot, ys[i + 1], x + slant.Head, ys[i], drawn);
                }
                foreach (var (edge, y, over) in ((Edge, double, double)[])[(top, ys[i], slant.Head), (bottom, ys[i + 1], slant.Foot)])
                {
                    var (from, to) = (xs[j] + over - left.Width * longer, xs[j + 1] + over + right.Width * longer);
                    if (edge.IsDouble)
                    {
                        var (start, inner, outer, first) = edge.Lines;
                        Line(from, y + start, to - from, first, edge.Color, drawn);
                        Line(from, y + inner, to - from, outer - inner, edge.Color, drawn);
                    }
                    else if (!edge.IsNone)
                        Stroke(edge.Said.Strokes is { } strokes ? edge with { Broken = ([.. strokes.Select(s => s / Pt * device.Percent / 100)], from) } : edge, true, y - edge.Width / 2.0, from, to, drawn);
                }
            }
        }
    }

    /// <summary>A line from the bottom of a row to its top, its strokes laid from the bottom on; the printer's pen for it is as many whole thin ones wide as the sheet's scale makes it.</summary>
    void LeaningLine(Edge edge, double x0, double y0, double x1, double y1, List<SceneItem> drawn)
    {
        var length = Math.Sqrt((x1 - x0) * (x1 - x0) + (y1 - y0) * (y1 - y0));
        var (across, up) = ((x1 - x0) / length, (y1 - y0) / length);
        int Pen(int width) => device.OnPaper && width > 1 ? 8 * Math.Max(1, (int)Math.Round(width / 8.0)) : width;
        (double, double, double, double) Piece(double from, double to, double aside = 0) =>
            (flow.X(x0 + across * from + aside) * Pt, (y0 + up * from) * Pt, flow.X(x0 + across * to + aside) * Pt, (y0 + up * to) * Pt);
        if (edge.Said.Pen != SaidPen.None)
        {
            void Along(double aside, double thick)
            {
                var (a, b, c, d) = Piece(0, length, aside / Math.Abs(up));
                drawn.Add(new LineItem(a, b, c, d, thick * Pt, edge.Color));
            }
            if (edge.IsDouble)
            {
                var (start, inner, outer, first) = edge.Lines;
                Along(start + first / 2.0, first);
                Along((inner + outer) / 2.0, outer - inner);
            }
            else if (edge.Said.Strokes is { } strokes)
            {
                var broken = new List<(double, double, double, double)>();
                for (var (k, at) = (0, 0.0); at < length; at += strokes[k] / Pt * device.Percent / 100, k = (k + 1) % strokes.Length)
                {
                    if (k % 2 == 0)
                        broken.Add(Piece(at, Math.Min(length, at + strokes[k] / Pt * device.Percent / 100)));
                }
                drawn.Add(new DashesItem(broken, edge.Width * Pt, edge.Color));
            }
            else
                Along(0, edge.Width);
            return;
        }
        if (edge.IsDouble)
        {
            var apart = Pen(Thin) / Math.Abs(up);
            foreach (var aside in (double[])[-apart, apart])
            {
                var (a, b, c, d) = Piece(0, length, aside);
                drawn.Add(new LineItem(a, b, c, d, Pen(Thin) * Pt, edge.Color));
            }
            return;
        }
        var (dash, dot, width) = (Scaled(72), Scaled(24), Pen(edge.Width));
        (int Period, (int Start, int Length)[] Dashes)? pattern = edge.Style switch
        {
            BorderStyle.Dashed => (Scaled(32), [(0, dot)]),
            BorderStyle.MediumDashed => (Scaled(96), [(0, dash)]),
            BorderStyle.DashDot or BorderStyle.MediumDashDot or BorderStyle.SlantDashDot => (dash + 3 * dot, [(0, dash), (dash + dot, dot)]),
            BorderStyle.DashDotDot or BorderStyle.MediumDashDotDot => (dash + 5 * dot, [(0, dash), (dash + dot, dot), (dash + 3 * dot, dot)]),
            BorderStyle.Dotted => (2 * width, [(0, width)]),
            _ => null,
        };
        if (pattern is not var (period, dashes) || period <= 0)
        {
            var (a, b, c, d) = Piece(0, length);
            drawn.Add(new LineItem(a, b, c, d, width * Pt, edge.Color));
            return;
        }
        var pieces = new List<(double, double, double, double)>();
        for (var start = 0.0; start < length; start += period)
        {
            foreach (var (offset, size) in dashes)
            {
                if (start + offset < length)
                    pieces.Add(Piece(start + offset, Math.Min(length, start + offset + size)));
            }
        }
        drawn.Add(new DashesItem(pieces, width * Pt, edge.Color));
    }
}
