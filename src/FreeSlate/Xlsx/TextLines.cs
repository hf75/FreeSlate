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
        var chars = Characters(laid);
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
        return Lines(laid, chars, lines);
    }

    /// <summary>
    /// The same as LibreOffice breaks the texts of its cells (measured with version 26.8): a line ends where its rules for all texts let it, as soon as what
    /// stands on it is wider than the room by any fraction of a pixel. Of the blanks a line ends with one may reach beyond the room; what follows
    /// that begins the next line, also further blanks. A tab reaches to the next of the stops, which stand as far apart as <paramref name="stops"/>, counted
    /// from the line's beginning; it takes nothing and shows nothing where the text is of one paragraph and one look and has room on one line.
    /// </summary>
    public static List<TextLine> Break(IReadOnlyList<TextSpan> laid, double room, double stops)
    {
        var chars = Characters(laid);
        var breaks = new bool[chars.Count];
        var text = string.Concat(chars.Select(c => c.C));
        var tabs = text.Contains('\t') && (laid.Count > 1 || text.Contains('\n') || Enumerable.Range(0, chars.Count).Sum(k => chars[k].C == '\t' ? 0 : Width(k)) > room + 1e-6);
        for (var from = 0; from < text.Length;)
        {
            var to = text.IndexOf('\n', from) is >= 0 and var feed ? feed : text.Length;
            var paragraph = text[from..to];
            var ends = Text.LineBreaker.Opportunities(paragraph);
            Text.LineBreaker.OpenDocument(paragraph, ends);
            ends.CopyTo(breaks, from);
            from = to + 1;
        }
        double Width(int k) => laid[chars[k].Run] is { Advances: null, Widths: Printing.SaidWidths exact } && !char.IsSurrogate(chars[k].C) ? exact.Exact(chars[k].C) : chars[k].Width;

        var lines = new List<(int From, int To, bool Last)>();
        for (var start = 0; start < chars.Count;)
        {
            var (used, end, breakAt, last) = (0.0, start, -1, true);
            for (; end < chars.Count && chars[end].C != '\n'; end++)
            {
                if (end > start && breaks[end - 1])
                    breakAt = end;
                if (chars[end].C == '\t')
                    chars[end] = chars[end] with { Width = tabs ? (int)Math.Round(Stop(used, stops) - used) : 0 };
                used = chars[end].C != '\t' ? used + Width(end) : tabs ? Stop(used, stops) : used;
                if (used <= room + 1e-6 || end == start || char.IsLowSurrogate(chars[end].C))
                    continue;
                // Behind a letter that has no room itself no blank stays either.
                if (chars[end].C == ' ' && used - Width(end) <= room + 1e-6)
                    end++;
                else if (breakAt > start)
                    end = breakAt;
                last = end == chars.Count || chars[end].C == '\n';
                break;
            }
            lines.Add((start, end, last));
            if (end < chars.Count && chars[end].C == '\n' && ++end == chars.Count)
                lines.Add((end, end, true));
            start = end;
        }
        return Lines(laid, chars, lines, tabs: true);
    }

    /// <summary>The next of stops that stand so far apart.</summary>
    static double Stop(double at, double stops) => (Math.Floor(at / stops + 1e-9) + 1) * stops;

    /// <summary>How wide a line with tabs is.</summary>
    /// <param name="width">How wide a text without tabs is.</param>
    public static double Width(string line, Func<string, double> width, double stops)
    {
        var parts = line.Split('\t');
        var at = width(parts[0]);
        for (var k = 1; k < parts.Length; k++)
            at = Stop(at, stops) + width(parts[k]);
        return at;
    }

    /// <summary>The characters with their runs and widths, a surrogate pair's width on its first half.</summary>
    static List<(char C, int Run, int Index, int Width)> Characters(IReadOnlyList<TextSpan> laid)
    {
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
        return chars;
    }

    static List<TextLine> Lines(IReadOnlyList<TextSpan> laid, List<(char C, int Run, int Index, int Width)> chars, List<(int From, int To, bool Last)> lines, bool tabs = false)
    {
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
                if (tabs && c.C == '\t')
                {
                    x += c.Width;
                    if (k < body)
                        width = x;
                    continue;
                }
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
