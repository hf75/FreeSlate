using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// What bytes are, as far as their beginning tells (<c>Binary.InferContentType</c>). Excel tells text from all else and
/// takes every text for one with delimiters, be it XML, JSON or the head of a PDF (measured); so all there is to find is
/// the code of the text and what each delimiter would make of it.
/// </summary>
static class ContentKind
{
    /// <summary>How many bytes are looked at. Where there are as many the last line is not counted, as it may go on (measured with exactly so many).</summary>
    const int Window = 65536;

    /// <summary>The number Excel gives text whose characters have two bytes, the higher one first, and no mark: that of UTF-32, and as such it is read (measured: "a;b" has one column then).</summary>
    const int Unmarked = 12001;

    /// <summary>The delimiters that are tried, in the order they are told; W stands for blanks.</summary>
    static readonly string[] Delimiters = [",", "\t", ";", ":", "|", "\u0001", "W"];

    static readonly MTableType Layout = MTableType.OfAny(MKeys.Of("PotentialDelimiter", "QuoteStyle", "MaxColumns", "NonEmptyColumns", "MaxRows", "NonEmptyRows"));

    /// <param name="bytes">The bytes.</param>
    /// <param name="said">What the source says they are, which counts more (measured with an answer of the web).</param>
    public static MRecord Of(byte[] bytes, MText? said = null)
    {
        var whole = bytes.Length < Window;
        var beginning = bytes.AsSpan(0, Math.Min(bytes.Length, Window));
        var (page, start) = CodeOf(beginning);
        var text = (page switch
        {
            0 => Encoding.Latin1,
            Unmarked => new UTF32Encoding(true, false),
            Unmarked - 1 => new UTF32Encoding(false, false),
            _ => TextCode.Of(page)!,
        }).GetString(beginning[start..]);
        var fields = new List<(string, MReference)> { ("Content.Type", said ?? (MReference)MNull.Value) };
        // What texts have none of tells that it is none, whatever its beginning says.
        if (text.AsSpan().ContainsAnyInRange('\0', '\x1F') && text.AsSpan().IndexOfAny(Controls) >= 0)
            return new MRecord([.. fields]);
        if (page > 0)
            fields.Add(("Content.Encoding", MNumber.Of(page)));
        List<string>[] lines = [Lines(text, false, whole), Lines(text, true, whole)];
        if (lines[0].Count > 0)
        {
            fields[0] = ("Content.Type", said ?? MText.Of("text/csv"));
            fields.Add(("Csv.PotentialDelimiters", Tried(lines)));
        }
        return new MRecord([.. fields]);
    }

    /// <summary>The characters below the blank that no text has (measured with each of the 32: a text may have 1, tabs, line ends and 11, but no 12 and no 27).</summary>
    static readonly System.Buffers.SearchValues<char> Controls = System.Buffers.SearchValues.Create([.. Enumerable.Range(0, 32).Except([1, 9, 10, 11, 13]).Select(c => (char)c)]);

    /// <summary>
    /// The number of the code the bytes are text in, 0 where nothing tells it, and where the text begins. All measured:
    /// without a mark the bytes that are 0 tell it, where they are more than half of the higher or of the lower ones of
    /// the characters (one in three bytes, not one in four). UTF-8 is told by a character of several bytes, as long as none
    /// before the last three bytes is broken: "ää" is, "aaaaä" is not. In both the text begins as many bytes on as a mark
    /// had, though there is none: {65, 0} is an empty text in UTF-16, and "ä;ö;ü" has two columns.
    /// </summary>
    static (int Page, int Start) CodeOf(ReadOnlySpan<byte> bytes)
    {
        switch (bytes)
        {
            case [0xFF, 0xFE, 0, 0, ..]:
                return (Unmarked - 1, 4);
            case [0, 0, 0xFE, 0xFF, ..]:
                return (Unmarked, 4);
            case [0xFF, 0xFE, ..]:
                return (TextCode.Utf16, 2);
            case [0xFE, 0xFF, ..]:
                return (TextCode.BigEndian, 2);
            case [0xEF, 0xBB, 0xBF, ..]:
                return (TextCode.Utf8, 3);
        }
        var (even, odd) = (0, 0);
        for (var i = 0; i < bytes.Length; i++)
        {
            if (bytes[i] == 0)
                _ = (i & 1) == 0 ? even++ : odd++;
        }
        if (even * 4L > bytes.Length)
            return (Unmarked, 0);
        if (odd * 4L > bytes.Length)
            return (TextCode.Utf16, 2);
        var told = false;
        for (var i = 0; i + 4 <= bytes.Length;)
        {
            if (Rune.DecodeFromUtf8(bytes[i..], out _, out var length) != System.Buffers.OperationStatus.Done)
                return (0, 0);
            told |= length > 1;
            i += length;
        }
        return told ? (TextCode.Utf8, 3) : (0, 0);
    }

    /// <summary>The lines of a text that are not empty, the last only where nothing can follow it.</summary>
    static List<string> Lines(string text, bool quoting, bool whole)
    {
        var all = BinaryLibrary.Cut(text, quoting, false);
        if (!whole && all.Count > 0)
            all.RemoveAt(all.Count - 1);
        return all.FindAll(line => line.Length > 0);
    }

    /// <summary>
    /// What each delimiter makes of a text, with lines that end inside of quotes and with such that go on (QuoteStyle):
    /// the largest number of columns, the number most lines have, the lines that are not empty, and how many of them have
    /// that number (measured: "a;b" and "1;2;3" give 3, 2, 2 and 1).
    /// </summary>
    static MTable Tried(List<string>[] lines)
    {
        var rows = new List<MRecord>();
        foreach (var delimiter in Delimiters)
        {
            for (var style = 0; style < 2; style++)
            {
                var columns = lines[style].ConvertAll(line => TextFunctionLibrary.Split(line, true, true, (place, _) => delimiter == "W" ? Blanks(line, place) : line[place] == delimiter[0] ? 1 : 0).Count);
                var usual = columns.GroupBy(n => n).MaxBy(g => g.Count());
                rows.Add(new MRecord(Layout.Columns, MText.Of(delimiter), MNumber.Of(style), MNumber.Of(columns.DefaultIfEmpty().Max()), MNumber.Of(usual?.Key ?? 0), MNumber.Of(columns.Count), MNumber.Of(usual?.Count() ?? 0)));
            }
        }
        return MTable.Of(Layout, rows);

        static int Blanks(string line, int place)
        {
            var end = place;
            while (end < line.Length && line[end] is ' ' or '\t')
                end++;
            return end - place;
        }
    }
}
