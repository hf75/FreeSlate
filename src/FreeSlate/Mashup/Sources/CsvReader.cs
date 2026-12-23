using System.Buffers;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>How the cells of a text are divided.</summary>
/// <param name="Delimiter">What stands between two of them; empty for any run of white space.</param>
/// <param name="Always">Whether a quote counts wherever it stands, and not only as the first character of a cell (<c>CsvStyle.Type</c>).</param>
/// <param name="Breaks">Whether the end of a line in quotes belongs to the cell (<c>QuoteStyle.Type</c>).</param>
/// <param name="Positions">The places at which the lines are cut instead; quotes stay as they are then.</param>
sealed record CsvForm(string Delimiter, bool Always, bool Breaks, int[]? Positions = null);

/// <summary>
/// Reads the rows of a text one after the other, holding no more of it than the cell it is at. A row ends where a line does
/// (CR, LF or both, no other characters do it), and an end of a line at the end of the text begins no other row.
/// </summary>
sealed class CsvReader
{
    readonly Characters source;
    readonly CsvForm form;
    readonly SearchValues<char> plain, quoted;
    readonly StringBuilder made = new();
    readonly List<MText> before = [];

    // What is read ahead: the characters from "at" to "end".
    char[] buffer = new char[1 << 12];
    int at, end;
    bool ended;

    public CsvReader(Characters source, CsvForm form)
    {
        (this.source, this.form) = (source, form);
        plain = SearchValues.Create(form.Positions != null ? "\r\n\"" : form.Delimiter.Length == 0 ? "\r\n\"" + Whites : "\r\n\"" + form.Delimiter[0]);
        quoted = SearchValues.Create(form.Breaks ? "\"" : "\"\r\n");
    }

    /// <summary>All that counts as white space between cells.</summary>
    static readonly string Whites = string.Concat(Enumerable.Range(0, 0x3001).Select(c => (char)c).Where(char.IsWhiteSpace));

    /// <summary>Reads the next row; false where there is none.</summary>
    /// <param name="cells">Gets its cells.</param>
    /// <param name="wanted">Which of them are wanted, null for all; the others are given as null.</param>
    public bool Read(List<MText?> cells, bool[]? wanted = null)
    {
        cells.Clear();
        var from = at;
        if (at == end && !More(ref from))
            return false;
        while (true)
        {
            var more = Cell(cells.Count, wanted == null || cells.Count < wanted.Length && wanted[cells.Count] || form.Positions != null, out var text);
            if (form.Positions is { } positions)
            {
                Cut(text!.Text, positions, cells);
                return true;
            }
            cells.Add(text);
            if (!more)
                return true;
        }
    }

    /// <summary>Whether another cell follows in the same row.</summary>
    bool Cell(int column, bool wanted, out MText? text)
    {
        // Where the characters begin that are not taken out of the buffer yet, and whether some of the cell were.
        var (from, isQuoted, isMade) = (at, false, false);
        // Whether a quote would count here; where lines are cut at places it only keeps their ends.
        var (counts, isCut) = (true, form.Positions != null);
        // Where the quote itself is what divides the cells, it does nothing else (measured: a"b"c are three of them then).
        var isDelimiter = form.Delimiter is ['"', ..];
        while (true)
        {
            var next = buffer.AsSpan(at, end - at).IndexOfAny(isQuoted ? quoted : plain);
            if (!form.Always && !isQuoted && (next > 0 || next < 0 && at < end))
                counts = false;
            if (next < 0)
            {
                at = end;
                if (More(ref from))
                    continue;
                text = Taken(column, wanted, from, isMade);
                return false;
            }
            at += next;
            var c = buffer[at];
            if (c == '"' && isCut)
            {
                isQuoted = !isQuoted;
                at++;
            }
            else if (c == '"' && (isQuoted || counts) && !isDelimiter)
            {
                made.Append(buffer, from, at - from);
                isMade = true;
                if (isQuoted && Next(ref from) == '"')
                {
                    from = at + 1;
                    at += 2;
                    continue;
                }
                from = ++at;
                isQuoted = !isQuoted;
                // Behind the closing quote all others are characters like any, unless they count everywhere.
                counts = form.Always;
            }
            else if (c is '\r' or '\n')
            {
                var length = c == '\r' && Next(ref from) == '\n' ? 2 : 1;
                text = Taken(column, wanted, from, isMade);
                at += length;
                return false;
            }
            else if ((c != '"' || isDelimiter) && Fits(ref from) is var fits and > 0)
            {
                text = Taken(column, wanted, from, isMade);
                at += fits;
                return true;
            }
            else
            {
                counts = form.Always;
                at++;
            }
        }
    }

    /// <summary>The length of the delimiter that stands here; 0 for none.</summary>
    int Fits(ref int from)
    {
        var length = form.Delimiter.Length;
        if (length > 0)
        {
            while (end - at < length && More(ref from))
            {
            }
            return buffer.AsSpan(at, end - at).StartsWith(form.Delimiter) ? length : 0;
        }
        while (at + length < end || More(ref from))
        {
            var c = buffer[at + length];
            if (c is '\r' or '\n' || !char.IsWhiteSpace(c))
                break;
            length++;
        }
        return length;
    }

    char Next(ref int from) => at + 1 < end || More(ref from) ? buffer[at + 1] : '\0';

    MText? Taken(int column, bool wanted, int from, bool isMade)
    {
        var rest = buffer.AsSpan(from, at - from);
        if (!isMade)
            return wanted ? Text(column, rest) : null;
        made.Append(rest);
        var text = wanted ? MText.Of(made.ToString()) : null;
        made.Clear();
        return text;
    }

    /// <summary>Columns often hold the same text many times: that of the row before is taken again.</summary>
    MText Text(int column, ReadOnlySpan<char> text)
    {
        if (text.IsEmpty)
            return MText.Empty;
        if (column >= 1 << 10)
            return MText.Of(text.ToString());
        while (before.Count <= column)
            before.Add(MText.Empty);
        return text.SequenceEqual(before[column].Text) ? before[column] : before[column] = MText.Of(text.ToString());
    }

    /// <summary>Reads on, keeping what is needed from a place on; false at the end of the text.</summary>
    bool More(ref int from)
    {
        if (ended)
            return false;
        if (from > 0)
        {
            buffer.AsSpan(from, end - from).CopyTo(buffer);
            at -= from;
            end -= from;
            from = 0;
        }
        else if (end == buffer.Length)
        {
            Array.Resize(ref buffer, buffer.Length * 2);
        }
        var count = source.Read(buffer.AsSpan(end));
        ended = count == 0;
        end += count;
        return !ended;
    }

    /// <summary>A line cut at places; a piece that begins behind its end is empty.</summary>
    static void Cut(string line, int[] positions, List<MText?> cells)
    {
        for (var i = 0; i < positions.Length; i++)
        {
            var from = Math.Min(positions[i], line.Length);
            var to = i + 1 < positions.Length ? Math.Min(positions[i + 1], line.Length) : line.Length;
            cells.Add(MText.Of(line[from..to]));
        }
    }
}
