namespace FreeSlate.Xlsx;

/// <summary>
/// A piece of a cell's text in one font: the widths of its characters, one by one where they join or combine, and what a
/// slanted font takes more at its end.
/// </summary>
readonly record struct TextSpan(string Text, FontWidths Widths, int Lean, int[]? Advances = null)
{
    public int Width => Advances?.Sum() ?? Widths.Width(Text);

    /// <summary>The widths of its characters one by one, where they are not simply those of the font's characters.</summary>
    public int[]? Own => Advances ?? (Widths as Printing.SaidWidths)?.Each(Text);

    /// <summary>How wide each of some of its characters is.</summary>
    public int[] WidthsOf(int start, int length)
    {
        if (Own is { } own)
            return own[start..(start + length)];
        var widths = new int[length];
        for (var k = 0; k < length; k++)
        {
            if (char.IsHighSurrogate(Text[start + k]) && k + 1 < length && char.IsLowSurrogate(Text[start + k + 1]))
                widths[k++] = Widths.Width(char.ConvertToUtf32(Text[start + k - 1], Text[start + k]));
            else
                widths[k] = Widths.Width(Text[start + k]);
        }
        return widths;
    }
}

/// <summary>A piece of a line of wrapped text: a part of one run's text and where it stands from the line's start.</summary>
readonly record struct Piece(int Run, int Start, int Length, int X);

/// <summary>
/// A line of wrapped text: its pieces, its width without the spaces at its end and what they take, its spaces between
/// words, whether a paragraph ends with it, and the run its line feed belongs to (-1 for a line that ends otherwise).
/// </summary>
sealed record TextLine(List<Piece> Pieces, int Width, int After, int Spaces, bool Last, int Feed);

/// <summary>Breaks the texts of cells into lines.</summary>
static class TextLines
{
    /// <summary>
    /// The runs whose fonts make a line as high as it is: those of its pieces and of its line feed; for an empty last line
    /// that of the line feed before it.
    /// </summary>
    public static IEnumerable<int> Runs(IReadOnlyList<TextLine> lines, int k)
    {
        var line = lines[k];
        if (line.Pieces.Count == 0 && line.Feed < 0)
            return [Math.Max(0, k > 0 ? lines[k - 1].Feed : 0)];
        var runs = line.Pieces.Select(p => p.Run);
        return line.Feed >= 0 ? runs.Append(line.Feed) : runs;
    }

    /// <summary>
    /// A text broken into lines no wider than the room: at its line feeds, after the spaces or the hyphen before what would
    /// not fit (the spaces staying at the line's end), inside a word that does not fit on a line of its own. No other
    /// character lets a line end after it, neither a slash nor a dash nor a soft hyphen (measured with Excel 16).
    /// </summary>
    /// <param name="whole">Whether the spaces at a line's end have to fit too, as they have on a sheet from right to left.</param>
    public static List<TextLine> Break(IReadOnlyList<TextSpan> laid, int room, bool whole = false)
    {
        // The characters with their runs and widths, a surrogate pair's width on its first half.
        var chars = new List<(char C, int Run, int Index, int Width)>();
        for (var r = 0; r < laid.Count; r++)
        {
            var text = laid[r].Text;
            var own = laid[r].Own;
            for (var k = 0; k < text.Length; k++)
            {
                var c = text[k];
                if (c == '\r')
                    continue;
                var width = c == '\n' ? 0 : own != null ? own[k]
                    : char.IsHighSurrogate(c) && k + 1 < text.Length ? laid[r].Widths.Width(char.ConvertToUtf32(c, text[k + 1]))
                    : char.IsLowSurrogate(c) ? 0 : laid[r].Widths.Width(c);
                chars.Add((c, r, k, width));
            }
        }
        var lines = new List<(int From, int To, bool Last)>();
        var start = 0;
        while (start < chars.Count)
        {
            var (used, end, breakAt) = (0, start, -1);
            var last = true;
            while (end < chars.Count)
            {
                var c = chars[end];
                if (c.C == '\n')
                    break;
                if (c.C != ' ' || whole)
                {
                    if (end > start && chars[end - 1].C is ' ' or '-')
                        breakAt = end;
                    if (used + c.Width > room && end > start && !char.IsLowSurrogate(c.C))
                    {
                        // Back to the last space or hyphen, else within the word; the spaces after a line stay on it.
                        if (breakAt > start)
                            end = breakAt;
                        last = false;
                        break;
                    }
                }
                used += c.Width;
                end++;
            }
            lines.Add((start, end, last));
            if (end < chars.Count && chars[end].C == '\n')
            {
                end++;
                // A line feed at the very end leaves an empty last line.
                if (end == chars.Count)
                    lines.Add((end, end, true));
            }
            start = end;
        }
        var result = new List<TextLine>();
        foreach (var (from, to, last) in lines)
        {
            var pieces = new List<Piece>();
            var (x, width, spaces) = (0, 0, 0);
            var body = to;
            while (body > from && chars[body - 1].C == ' ')
                body--;
            for (var k = from; k < to; k++)
            {
                var c = chars[k];
                if (c.C == '\n')
                    continue;
                if (pieces.Count == 0 || pieces[^1].Run != c.Run || pieces[^1].Start + pieces[^1].Length != c.Index)
                {
                    // A slanted font's lean parts its run from the next (rich).
                    if (pieces.Count > 0 && pieces[^1].Run != c.Run)
                        x += laid[pieces[^1].Run].Lean;
                    pieces.Add(new Piece(c.Run, c.Index, 0, x));
                }
                pieces[^1] = pieces[^1] with { Length = pieces[^1].Length + 1 };
                x += c.Width;
                if (k < body)
                {
                    width = x;
                    if (c.C == ' ')
                        spaces++;
                }
            }
            // A slanted font's lean after the line's last character.
            if (body > from)
                width += laid[chars[body - 1].Run].Lean;
            result.Add(new TextLine(pieces, width, x - (body > from ? width - laid[chars[body - 1].Run].Lean : 0), spaces, last, to < chars.Count && chars[to].C == '\n' ? chars[to].Run : -1));
        }
        return result;
    }
}
