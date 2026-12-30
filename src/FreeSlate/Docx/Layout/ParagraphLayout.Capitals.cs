using System.Text;
using FreeSlate.Text;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// Letters over several lines a paragraph of an OpenDocument text begins with (style:drop-cap): LibreOffice sets them within the paragraph's
/// lines, as large as these are high, where Word has a frame beside them.
/// </summary>
/// <remarks>
/// Measured with LibreOffice: 132 paragraphs with one to twelve letters of nine fonts over two to nine lines, in text of 8 to 24 pt with every
/// kind of line spacing, indented, in the middle and at the right, in boxes, cells, frames and lists, beside frames and at the ends of pages.
/// </remarks>
public sealed partial class ParagraphLayout
{
    /// <summary>
    /// The room of the large letters beside the lines being laid out, and how many lines those are (see <see cref="WithCapital"/>); how far they
    /// are set apart, which the last of them is only from the first line.
    /// </summary>
    (int Lines, double Width, double Spaced) capital;

    /// <summary>How many characters of the text laid out last are its label's, with what follows it.</summary>
    int labelled;

    /// <summary>
    /// The lines of a paragraph with the large letters it begins with (see <see cref="ParagraphBlock.Capital"/>): these reach from the top of
    /// the first line's letters to the baseline of the last one beside them, of which there are no more than the paragraph has. Letters of a single line
    /// are text like any other.
    /// </summary>
    List<Line> WithCapital(ParagraphBlock paragraph, ParagraphBlock letters, double width, PageFields? fields, Func<LineSlot, LineRoom>? room, bool unhyphenated)
    {
        var place = letters.Format.Frame!;
        var count = (int)Math.Clamp(place.Number("lines") ?? 1, 1, 10);
        var distance = place.Twips("hSpace") ?? 0;
        var mark = styles.Mark(paragraph.MarkFormat);
        var (top, bottom) = Ink(letters);
        // By what their ink reaches below the baseline they are smaller and stand higher where the text says so, else they stand on it.
        if (top <= bottom)
            count = 1;
        else if (!context.Profile.CapitalsReach && place.Attribute(Wml.Own + "foot") == null)
            (top, bottom) = (top + 1.0 / 64, 0);
        var high = (count - 1) * (mark.Metrics.Above + mark.Metrics.Below) + mark.Metrics.Above;
        for (var round = 0; count > 1; round++)
        {
            var size = high / (top - bottom);
            var large = Large(letters, size);
            var wide = large.Sum(p => p.Width) + distance;
            // Where nothing has room beside them they are letters like the others.
            if (wide + mark.Size / 2 > width - (paragraph.Format.Left ?? 0) - (paragraph.Format.Right ?? 0))
                break;
            List<Line> lines;
            capital = (count, wide, large.LastOrDefault()?.Style.Spacing ?? 0);
            try
            {
                lines = LayoutLines(paragraph, width, fields, room, 0, unhyphenated);
            }
            finally
            {
                capital = default;
            }
            if (lines.Count < count)
            {
                count = lines.Count;
                high = Foot(lines, count);
                continue;
            }
            var reached = Foot(lines, count);
            if (round < 6 && Math.Abs(reached - high) > 0.01)
            {
                high = reached;
                continue;
            }
            // They stand before the first letters of the first line, on the last line's baseline.
            var first = lines[0];
            var backwards = paragraph.Format.Bidi == true;
            double? Begins(Line line, int from) => line.Pieces.Where(p => p.Start >= from && p.Text.Trim(' ').Length > 0).ToList() is { Count: > 0 } text ? backwards ? text.Max(p => p.X + p.Width) : text.Min(p => p.X) : null;
            var start = Begins(first, labelled) ?? first.Start ?? 0;
            // Where the lines are centered or aligned at their end, the first begins with the outermost of them, not to part them from the letters.
            if (paragraph.Format.Justification is "center" or "right" or "end" && lines.Skip(1).Take(count - 1).Select(l => Begins(l, 0)).OfType<double>().ToList() is { Count: > 0 } others
                && (backwards ? others.Max() - start : start - others.Min()) is > 0.01 and var apart)
            {
                apart = backwards ? apart : -apart;
                foreach (var piece in first.Pieces)
                    piece.X += apart;
                (start, first.Alignment, first.Mirrored) = (start + apart, null, null);
            }
            var x = backwards ? start + distance : start - wide;
            foreach (var piece in large)
            {
                piece.X += x;
                piece.Shift = first.Baseline - reached - bottom * size;
            }
            var behind = Math.Max(0, first.Pieces.FindIndex(p => p.Start >= labelled));
            first.Pieces.InsertRange(behind, large);
            // A line that begins with them is aligned from them on.
            if (behind == 0 && first.Alignment is { } aligned)
                first.Alignment = aligned with { Left = aligned.Left - wide, Width = aligned.Width + wide };
            if (behind == 0 && first.Mirrored is { } mirrored)
                first.Mirrored = mirrored with { Right = mirrored.Right + wide, Width = mirrored.Width + wide };
            first.Together = count;
            return lines;
        }
        var laid = LayoutLines(Joined(paragraph, letters), width, fields, room, 0, unhyphenated);
        laid[0].Large = (labelled, letters.Content.Sum(ParagraphText.Length));
        return laid;
    }

    /// <summary>How far the baseline of one of a paragraph's first lines lies below the top of the letters of its first.</summary>
    static double Foot(List<Line> lines, int count) => count < 1 ? 0 : lines.Take(count - 1).Sum(l => l.Height) + lines.Skip(1).Take(count - 1).Sum(l => l.Skip) + lines[count - 1].Baseline;

    /// <summary>The highest and lowest ink of letters above their baseline, as shares of their size: of those written, before they become capitals.</summary>
    (double Top, double Bottom) Ink(ParagraphBlock letters)
    {
        var (top, bottom, any) = (0.0, 0.0, false);
        foreach (var text in letters.Content.OfType<TextInline>())
        {
            foreach (var rune in text.Text.EnumerateRunes())
            {
                var font = styles.Character(text.Format, rune.Value, false, null).Font.Data;
                var (low, up) = font.GlyphBounds(font.GlyphFor(rune.Value));
                if (up <= low)
                    continue;
                (top, bottom) = any ? (Math.Max(top, up / (double)font.UnitsPerEm), Math.Min(bottom, low / (double)font.UnitsPerEm)) : (up / (double)font.UnitsPerEm, low / (double)font.UnitsPerEm);
                any = true;
            }
        }
        return (top, bottom);
    }

    /// <summary>The large letters set beside each other at one size, whatever theirs are.</summary>
    List<Piece> Large(ParagraphBlock letters, double size)
    {
        var sources = laidSources;
        var line = LayoutLines(letters with { Format = new ParagraphFormat(), Label = null, Content = Sized(letters.Content, size, size) }, 100_000, null, null)[0];
        var own = laidSources;
        laidSources = sources;
        return [.. line.Pieces.Select(p => new Piece
        {
            Text = p.Text, Style = p.Style, X = p.X, Advances = p.Advances, JoinsBefore = p.JoinsBefore, JoinsAfter = p.JoinsAfter, Lead = p.Lead, Level = p.Level, Link = p.Link,
            Start = p.Start < 0 ? -1 : -2 - own![p.Start],
        })];
    }

    /// <summary>A paragraph with the letters it begins with as those of its text.</summary>
    static ParagraphBlock Joined(ParagraphBlock paragraph, ParagraphBlock letters) => paragraph with
    {
        Content = [.. Sized(letters.Content, letters.MarkFormat.Size, letters.MarkFormat.SizeComplex), .. paragraph.Content],
        TextOffset = paragraph.TextOffset - letters.Content.Sum(ParagraphText.Length),
    };

    static List<Inline> Sized(List<Inline> content, double? size, double? complex) => content.ConvertAll(inline =>
    {
        if (inline is not TextInline text)
            return inline;
        var format = text.Format.Clone();
        (format.Size, format.SizeComplex, format.Position, format.Lift) = (size, complex, null, null);
        return text with { Format = format };
    });
}
