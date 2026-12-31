using FreeSlate.Docx.Layout;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Docx;

/// <summary>The lines under, through and above the letters of texts of LibreOffice and other programs, as LibreOffice prints them (measured; see <see cref="OpenRules"/>).</summary>
public sealed partial class PageRenderer
{
    /// <summary>
    /// How far the ground behind a run reaches above and below its line's base: as far as letters of its font and size in a line of their own, raised ones as far
    /// as those they stand among too, with the room of a box round them; by the line's share less in closer lines, and not beyond one of an exact height, which a
    /// run alone in its line fills (measured with LibreOffice: letters of 10, 20 and 30 points and raised ones side by side and alone in lines of eight kinds of spacing).
    /// </summary>
    static (double Above, double Below) Ground(Piece piece, Line line)
    {
        var style = piece.Style;
        var (above, below) = style.Metrics;
        if (style.ScriptBase is { } size)
        {
            var (high, deep) = WordFonts.LineMetrics(style.Font.Data, size, style.LineHeights);
            (above, below) = (Math.Max(high, above + style.Raise), Math.Max(deep, below - style.Raise));
        }
        if (style.Border is { } around)
        {
            var rooms = PageBorders.Rooms(around);
            (above, below) = (above + rooms.Top, below + rooms.Bottom);
        }
        // Spaces that are left out at a line's end stand by themselves behind its last run.
        var alone = line.Pieces.Count == 1 && (piece.Text.Length == 0 || piece.Text[^1] != ' ' || string.IsNullOrWhiteSpace(piece.Text) && piece.Advances[^1] > 0);
        (above, below) = line.Closer switch
        {
            null => (above, below),
            (_, true) when alone => (line.Baseline, line.Height - line.Baseline),
            (_, true) => (Math.Min(above + piece.Shift, line.Baseline) - piece.Shift, Math.Min(below - piece.Shift, line.Height - line.Baseline) + piece.Shift),
            // One alone in its line gives way with it once more.
            (var share, _) => (above * share * (alone ? share : 1), below * share * (alone ? share : 1)),
        };
        return (above + piece.Shift, below - piece.Shift);
    }

    /// <summary>
    /// All of a line's: neighbors with the same line under them share one, as high as their sizes are on the average of their widths, by the font of the first;
    /// raised letters beside others are underlined with them, lowered ones by themselves. The lines through and above letters are those of each piece. Tabs and the
    /// spaces that end a line have them too, but for the spaces that end a justified one.
    /// </summary>
    /// <param name="above">Only the lines above the letters, which Word knows nothing of.</param>
    void OpenLines(Line line, double left, double baseline, double contentEnd, IReadOnlyDictionary<Piece, double[]>? device, List<SceneItem> items, bool above = false)
    {
        var pieces = line.Pieces;
        if (above && pieces.TrueForAll(p => p.Style.Overline == null))
            return;
        // Small capitals have the lines of the capitals beside them.
        double SizeOf(int at)
        {
            if (!pieces[at].Style.SmallCaps)
                return pieces[at].Style.Size;
            var (first, last) = (at, at);
            while (first > 0 && pieces[first - 1].Style.SmallCaps && pieces[first - 1].Style.Font == pieces[at].Style.Font)
                first--;
            while (last + 1 < pieces.Count && pieces[last + 1].Style.SmallCaps && pieces[last + 1].Style.Font == pieces[at].Style.Font)
                last++;
            return Enumerable.Range(first, last - first + 1).Max(i => pieces[i].Style.Size);
        }
        static double Lift(Piece piece) => piece.Style.Raise + piece.Shift;
        (double From, double To) Reach(Piece piece) => (left + piece.X, Math.Min(left + piece.X + piece.Width + piece.Trail, contentEnd));

        for (var i = 0; i < pieces.Count && !above; i++)
        {
            if (pieces[i].Style.Underline is not { } kind || !Ruled(pieces[i]))
                continue;
            var j = i;
            while (j + 1 < pieces.Count && pieces[j + 1].Style.Underline == kind && Ruled(pieces[j + 1]) && Math.Abs(pieces[j + 1].X - pieces[j].X - pieces[j].Width) < 0.01)
                j++;
            var all = Enumerable.Range(i, j - i + 1).ToList();
            i = j;
            var level = all.Where(k => Math.Abs(Lift(pieces[k])) < 0.01).ToList();
            foreach (var own in all.Where(k => level.Count == 0 || Lift(pieces[k]) < -0.01).GroupBy(k => Math.Round(Lift(pieces[k]), 2)))
                Under([.. own], [.. own], own.Key);
            if (level.Count > 0)
                Under(level, all.Where(k => Lift(pieces[k]) > -0.01).ToList(), 0);

            // One line under some pieces, by the sizes of those of them that stand on the baseline.
            void Under(List<int> on, List<int> under, double lift)
            {
                var (middle, thick) = OpenRules.Under(pieces[on[0]].Style.Font.Data, kind.StartsWith("wav", StringComparison.Ordinal));
                var width = on.Sum(k => pieces[k].Width);
                var size = on.Sum(k => SizeOf(k) * pieces[k].Width) / width;
                var spans = new List<(double From, double To, RgbColor Color)>();
                foreach (var k in under)
                    Add(spans, pieces[k], kind, pieces[k].Style.UnderlineColor ?? pieces[k].Style.Color);
                Rule(kind, spans, baseline - lift - middle * size, thick * size, items);
            }
        }
        for (var i = 0; i < pieces.Count; i++)
        {
            var (piece, style) = (pieces[i], pieces[i].Style);
            var over = style.Overline != null;
            var struck = !above && (style.Strike || style.DoubleStrike);
            if (!over && !struck || !Ruled(piece))
                continue;
            var size = SizeOf(i);
            if (struck)
            {
                var (middle, thick) = OpenRules.Through(style.Font.Data);
                if (Reach(piece) is var (from, to) && to > from)
                    Rule(style.DoubleStrike ? "double" : "single", [(from, to, style.Color)], baseline - Lift(piece) - middle * size, thick * size, items);
            }
            if (over)
            {
                var (middle, thick) = OpenRules.Above(style.Font.Data);
                var spans = new List<(double From, double To, RgbColor Color)>();
                Add(spans, piece, style.Overline!, style.OverlineColor ?? style.Color);
                Rule(style.Overline!, spans, baseline - Lift(piece) - middle * size, thick * size, items);
            }
        }

        // The stretches of a piece that have the line: all of it, or only its words.
        void Add(List<(double From, double To, RgbColor Color)> spans, Piece piece, string kind, RgbColor color)
        {
            var (from, to) = Reach(piece);
            if (kind != "words")
                Join(from, to);
            else if (!piece.IsTab)
            {
                var positions = Positions(piece, device);
                for (var k = 0; k < piece.Text.Length; k++)
                {
                    var start = k;
                    while (k < piece.Text.Length && !char.IsWhiteSpace(piece.Text[k]))
                        k++;
                    if (k > start)
                        Join(from + positions[start], Math.Min(to, from + positions[k]));
                }
            }

            void Join(double start, double end)
            {
                if (end - start < 1e-6)
                    return;
                if (spans.Count > 0 && spans[^1].Color == color && Math.Abs(spans[^1].To - start) < 0.01)
                    spans[^1] = (spans[^1].From, end, color);
                else
                    spans.Add((start, end, color));
            }
        }
    }

    /// <summary>
    /// A line of a kind drawn: heavy ones are twice as thick, the two of a double line two thirds as thick, the first of them as much above the middle, the second
    /// twice that below it; waves swing the line's thickness to both sides, a half wave four times as long as that. LibreOffice draws waves as thin as the paper can show
    /// them; here they are as thin as pictures can.
    /// </summary>
    static void Rule(string kind, IReadOnlyList<(double From, double To, RgbColor Color)> spans, double middle, double thick, List<SceneItem> items)
    {
        foreach (var (from, to, color) in spans)
        {
            void Bar(double start, double end, double at, double height) => items.Add(new RectItem(start, at - height / 2, end - start, height, color));
            void Wave(double at, double by, double width)
            {
                var curves = new List<((double X, double Y) First, (double X, double Y) Second, (double X, double Y) End)>();
                for (var (x, up) = (from, true); x < to - 1e-6 && by > 0.01; x += 4 * by, up = !up)
                    curves.Add(((x, at), (x + 2 * by, at + (up ? -2 : 2) * by), (x + 4 * by, at)));
                if (curves.Count > 0)
                    items.Add(new CurveItem((from, at), curves, width, color));
            }
            switch (kind)
            {
                case "double":
                    Bar(from, to, middle - thick * 2 / 3, thick * 2 / 3);
                    Bar(from, to, middle + thick * 4 / 3, thick * 2 / 3);
                    break;
                case "wave" or "wavyHeavy":
                    Wave(middle, thick, kind == "wave" ? 0.25 : 0.5);
                    break;
                case "wavyDouble":
                    Wave(middle + thick / 3, thick * 2 / 3, 0.25);
                    Wave(middle + thick * 1.05, thick * 2 / 3, 0.25);
                    break;
                default:
                    var height = kind == "thick" || kind.EndsWith("Heavy", StringComparison.Ordinal) ? 2 * thick : thick;
                    if (OpenRules.Pattern(kind) is not { } pattern || height <= 0.01)
                        Bar(from, to, middle, height);
                    else
                        for (var (at, k) = (from, 0); at < to - 1e-6; at += pattern[k] * height, k = (k + 1) % pattern.Length)
                            if (k % 2 == 0)
                                Bar(at, Math.Min(to, at + pattern[k] * height), middle, height);
                    break;
            }
        }
    }
}
