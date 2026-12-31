using System.Text;
using FreeSlate.Text;

namespace FreeSlate.Docx.Layout;

/// <summary>A ruby of an OpenDocument text, over the letters of a line, under or beside them.</summary>
/// <param name="End">The place in the paragraph's text behind the last letter it stands over.</param>
/// <param name="Texts">Its own letters, in the fonts of their scripts.</param>
/// <param name="Width">How wide these are together.</param>
/// <param name="Align">Where the narrower of both stands: left, right, center, distributeLetter or distributeSpace.</param>
/// <param name="Below">Whether it stands under the letters.</param>
public sealed record RubyOver(int End, IReadOnlyList<(string Text, RunStyle Style)> Texts, double Width, string Align, bool Below)
{
    /// <summary>The room behind the letters it runs down in, null for one that stands over or under them.</summary>
    public double? Beside { get; init; }

    /// <summary>Where so many letters begin in a room that is wider than they are, from its left, and how far they are set apart there.</summary>
    public static (double Start, double Gap) Spread(string align, int letters, double free) => free <= 0.01 || letters == 0 ? (0, 0) : align switch
    {
        "left" => (0, 0),
        "right" => (free, 0),
        "distributeLetter" when letters > 1 => (0, free / (letters - 1)),
        "distributeSpace" => (free / letters / 2, free / letters),
        _ => (free / 2, 0),
    };
}

/// <summary>
/// Rubies of OpenDocument texts: what they stand over are letters of the line like all others. They go to the next line as a whole, and break
/// between their words where one line is too short for them; the ruby then stands over the first line's.
/// </summary>
/// <remarks>
/// Measured with LibreOffice: 120 rubies over, under and beside Latin and Asian letters of one and of several sizes, narrower and wider than these, with
/// all five kinds of alignment, and thirteen near the ends of lines.
/// </remarks>
public sealed partial class ParagraphLayout
{
    /// <summary>The rubies of the text being laid out, by the place where what they stand over begins.</summary>
    readonly SortedDictionary<int, RubyOver> over = [];

    /// <summary>The places within what rubies stand over behind which a line may end that is too short for all of it.</summary>
    readonly HashSet<int> parted = [];

    /// <summary>The letters of a ruby in the fonts of their scripts.</summary>
    List<(string Text, RunStyle Style)> Lettered(List<TextInline> texts)
    {
        var parts = new List<(string Text, RunStyle Style)>();
        foreach (var text in texts)
        {
            var before = 0;
            foreach (var rune in text.Text.EnumerateRunes())
            {
                var style = styles.Character(text.Format, rune.Value, before: before);
                if (!style.Font.Data.HasGlyph(rune.Value) && styles.Fallback(style, rune.Value, false) is { } other)
                    style = other;
                if (Rune.IsLetterOrDigit(rune))
                    before = rune.Value;
                if (parts.Count > 0 && ReferenceEquals(parts[^1].Style, style))
                    parts[^1] = (parts[^1].Text + rune, style);
                else
                    parts.Add((rune.ToString(), style));
            }
        }
        return parts;
    }

    /// <summary>Takes a ruby in that stands over the letters from a place to the end of the text so far.</summary>
    void PutOver(int start, int end, RubyInline ruby)
    {
        if (end <= start)
            return;
        var texts = Lettered(ruby.Ruby);
        if (texts.Count == 0)
            return;
        var (up, down) = Highest(texts.Select(t => t.Style));
        over[start] = new RubyOver(end, texts, texts.Sum(t => Measure(t.Text, t.Style).Sum()), ruby.Align, ruby.Below) { Beside = ruby.Align == "rightVertical" ? up + down : null };
    }

    /// <summary>How far the highest and the deepest of some letters reach.</summary>
    (double Above, double Below) Highest(IEnumerable<RunStyle> letters)
    {
        double above = 0, below = 0;
        foreach (var style in letters)
        {
            var (a, b) = Metrics(style, settings.Vertical);
            (above, below) = (Math.Max(above, a), Math.Max(below, b));
        }
        return (above, below);
    }

    /// <summary>Sets letters apart that are narrower than the ruby over them.</summary>
    void SpreadUnderRubies(string text, double[] advances)
    {
        foreach (var (start, ruby) in over)
        {
            advances[ruby.End - 1] += ruby.Beside ?? 0;
            var free = ruby.Beside == null ? ruby.Width - advances[start..ruby.End].Sum() : 0;
            if (free <= 0.01)
                continue;
            var letters = text[start..ruby.End].EnumerateRunes().Count();
            var (before, gap) = RubyOver.Spread(ruby.Align, letters, free);
            for (var i = start; gap > 0 && i < ruby.End - (char.IsLowSurrogate(text[ruby.End - 1]) ? 2 : 1); i++)
                advances[i] += char.IsHighSurrogate(text[i]) ? 0 : gap;
            leads[start] = leads.GetValueOrDefault(start) + before;
            advances[start] += before;
            advances[ruby.End - 1] += free - before - gap * (letters - 1);
        }
    }

    /// <summary>Keeps the letters under a ruby together, but for a line that is too short for them.</summary>
    void KeepUnderRubies(bool[] breaks)
    {
        parted.Clear();
        foreach (var (start, ruby) in over)
        {
            for (var i = start; i < ruby.End - 1; i++)
            {
                if (breaks[i])
                    parted.Add(i);
                breaks[i] = false;
            }
        }
    }

    /// <summary>
    /// How far a ruby's letters stand above those it is over (below them where negative), and the room it takes above and below their line: it
    /// stands on the highest of these letters, or hangs from the lowest. One beside them begins at their top, or runs down in their middle where
    /// it is shorter, and takes no room.
    /// </summary>
    (double Raise, double Above, double Below) RubyRoom(Line line, Piece first, RubyOver ruby)
    {
        var (above, below) = Highest(line.Pieces.Where(p => p.Start >= first.Start && p.Start < ruby.End && !p.IsTab).Select(p => p.Style));
        var (up, down) = Highest(ruby.Texts.Select(t => t.Style));
        return ruby.Beside != null ? (above - Math.Max(0, (above + below - ruby.Width) / 2), 0, 0) : ruby.Below ? (-below - up, 0, below + up + down) : (above + down, above + down + up, 0);
    }
}
