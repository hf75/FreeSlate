using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Texts that do not simply go from left to right (see <see cref="ReadingOrder"/>): their lines taken apart into parts
/// that go one way each, which are drawn in the order they are seen in.
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// Which way a text reads: whether each character stands right of the one before it, whether its lines go from right to
    /// left, whether it begins so that they would by its context, whether its first letter goes from right to left, and
    /// whether any of its letters does.
    /// </summary>
    readonly record struct Reading(bool Plain, bool FromRight, bool RightFirst, bool RightLetter, bool Mixed)
    {
        public static readonly Reading Simple = new(true, false, false, false, false);

        public static Reading Of(string text, CellAlignment alignment)
        {
            if (alignment.ReadingOrder != 2 && !text.AsSpan().ContainsAnyInRange('\u0590', '\uFFFF'))
                return Simple;
            var letter = ReadingOrder.First(text, true);
            var first = ReadingOrder.Scans(alignment) ? letter : ReadingOrder.First(text, false);
            var fromRight = alignment.ReadingOrder == 2 || alignment.ReadingOrder == 0 && first;
            return new(!fromRight && !ReadingOrder.Shapes(text), fromRight, first, letter, letter || first || Bidi.HasRightToLeft(text));
        }
    }

    /// <summary>
    /// A part of a line that goes one way: the text of a run it shows and how wide each of its characters is, whether it
    /// reads from right to left, and what is left free before and after it.
    /// </summary>
    protected sealed record Part(Laid Run, string Text, int[] Widths, bool FromRight, int Before, int After)
    {
        public int Width { get; } = Widths.Sum();
    }

    /// <summary>
    /// The parts of a line, which holds so many characters of some runs, from left to right as they are seen; where
    /// characters are followed by more room than they have themselves (<paramref name="more"/>), a part ends.
    /// </summary>
    static List<Part> Parts(IReadOnlyList<(Laid Run, int Start, int Length)> line, bool fromRight, int[]? more = null)
    {
        var text = string.Concat(line.Select(p => p.Run.Run.Text.Substring(p.Start, p.Length)));
        var levels = ReadingOrder.Levels(text, fromRight);
        var parts = new List<Part>();
        var order = new List<byte>();
        var at = 0;
        foreach (var (run, start, length) in line)
        {
            for (var from = 0; from < length;)
            {
                var to = from + 1;
                while (to < length && levels[at + to] == levels[at + from] && (more == null || more[at + to - 1] == 0))
                    to++;
                var (level, free) = (levels[at + from], more?[at + to - 1] ?? 0);
                parts.Add(new Part(run, text[(at + from)..(at + to)], run.WidthsOf(start + from, to - from), level % 2 == 1, level % 2 == 1 ? free : 0, level % 2 == 1 ? 0 : free));
                order.Add(level);
                from = to;
            }
            at += length;
        }
        var seen = Bidi.Reorder(order).Select(k => parts[k]).ToList();
        // A slanted font's lean lies at the right end of what is seen of its run.
        for (var k = 0; k < seen.Count; k++)
        {
            if (seen[k].Run.Lean > 0 && (k + 1 == seen.Count || !ReferenceEquals(seen[k + 1].Run, seen[k].Run)))
                seen[k] = seen[k] with { After = seen[k].After + seen[k].Run.Lean };
        }
        return seen;
    }

    /// <summary>Draws parts of a line from a point on.</summary>
    void Draw(List<Part> parts, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn)
    {
        foreach (var part in parts)
        {
            x += part.Before;
            Draw(part.Run, part.Text, x, baseline, across, drawn, part);
            x += part.Width + part.After;
        }
    }

    /// <summary>A part of a text as an item of the scene, its characters as wide as they are in it.</summary>
    TextItem Item(Part part, double x, double baseline, int pixels, RgbColor color, bool bold, bool italic)
    {
        var positions = new double[part.Widths.Length + 1];
        var at = 0;
        for (var k = 0; k < part.Widths.Length; k++)
        {
            at += part.Widths[k];
            positions[k] = (part.FromRight ? part.Width - at : at - part.Widths[k]) * Pt;
        }
        positions[^1] = part.FromRight ? 0 : at * Pt;
        return new TextItem(part.Text, x * Pt, positions, baseline * Pt, part.Run.Resolved.Data, pixels * Pt, color)
        {
            Bold = bold,
            Italic = italic,
            Width = part.Width * Pt,
            Features = Plain,
            RightToLeft = part.FromRight,
            Placed = true,
        };
    }

    /// <summary>
    /// Draws a line of a text that wraps, stretched over so much room or not. Justified, the spaces between its words
    /// widen. Distributed, a text that begins with a letter from right to left has every character widened but the last,
    /// or where Arabic letters join, each word lengthened once there; any other its spaces (r-orderwrap).
    /// </summary>
    void Ordered(TextLine line, List<Laid> laid, Reading reading, double x, double room, bool stretch, bool letters, double baseline, List<SceneItem> drawn)
    {
        var pieces = line.Pieces.ConvertAll(p => (Run: laid[p.Run], p.Start, p.Length));
        int[]? more = null;
        if (stretch && room > line.Width)
        {
            var text = string.Concat(pieces.Select(p => p.Run.Run.Text.Substring(p.Start, p.Length)));
            var body = text.AsSpan().TrimEnd(' ').Length;
            var extra = (int)room - line.Width;
            more = new int[text.Length];
            var places = letters ? Joints(text, body) : [];
            if (places.Count > 0)
            {
                pieces = Lengthened(pieces, places, extra);
                more = null;
            }
            else
            {
                for (var k = 0; k < body; k++)
                {
                    if (letters ? k + 1 < body && !Bound(text, k + 1) : text[k] == ' ')
                        places.Add(k);
                }
                for (var k = 0; k < places.Count; k++)
                    more[places[k]] = Share(k + 1, places.Count, extra) - Share(k, places.Count, extra);
            }
        }
        // Stretched, the spaces a line breaks after lie beyond its end.
        Draw(Parts(pieces, reading.FromRight, more), reading.FromRight && stretch ? x - line.After : x, baseline, null, drawn);
    }

    /// <summary>The letters of a line of Arabic that something may be put before to lengthen their word, one of each word that has one.</summary>
    static List<int> Joints(string text, int body)
    {
        var places = new List<int>();
        for (var from = 0; from < body;)
        {
            var to = text.IndexOf(' ', from);
            to = to < 0 || to > body ? body : to;
            if (Docx.Layout.ParagraphLayout.KashidaPlace(text, from, to) is var place and > 0)
                places.Add(place);
            from = to + 1;
        }
        return places;
    }

    /// <summary>The pieces of a line of Arabic lengthened by so many pixels, each place taking its share: the stroke that joins two letters, as often as it takes.</summary>
    List<(Laid Run, int Start, int Length)> Lengthened(List<(Laid Run, int Start, int Length)> pieces, List<int> places, int extra)
    {
        const char stroke = '\u0640';
        var (at, k) = (0, 0);
        return pieces.ConvertAll(piece =>
        {
            var (run, start, length) = piece;
            var own = run.WidthsOf(start, length);
            var (text, widths) = (new System.Text.StringBuilder(), new List<int>());
            for (var c = 0; c < length; c++)
            {
                if (k < places.Count && places[k] == at + c)
                {
                    var share = Share(k + 1, places.Count, extra) - Share(k, places.Count, extra);
                    var wide = Math.Max(1, ShapedWidths.Of("\u0640", run.Resolved.Data, run.Widths, run.Pixels)?.Sum() ?? run.Widths.Width(stroke));
                    var strokes = (share + wide - 1) / wide;
                    for (var n = 0; n < strokes; n++)
                        widths.Add(Share(n + 1, strokes, share) - Share(n, strokes, share));
                    text.Append(stroke, strokes);
                    k++;
                }
                text.Append(run.Run.Text[start + c]);
                widths.Add(own[c]);
            }
            at += length;
            return (run with { Run = run.Run with { Text = text.ToString() }, Advances = [.. widths], Advance = widths.Sum() }, 0, text.Length);
        });
    }

    /// <summary>Whether a character belongs to the one before it: a mark, or the second half of one beyond the first 65536.</summary>
    static bool Bound(string text, int at) => char.IsLowSurrogate(text[at])
        || CharUnicodeInfo.GetUnicodeCategory(text[at]) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark;
}
