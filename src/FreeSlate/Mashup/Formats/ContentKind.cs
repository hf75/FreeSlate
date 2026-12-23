using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// What bytes are, as far as their beginning tells (<c>Binary.InferContentType</c>). Excel tells text from all else and
/// takes every text for one with delimiters, be it XML, JSON or the head of a PDF (measured); so all there is to find is
/// the code of the text and what each delimiter would make of it.
/// </summary>
static class ContentKind
{
    /// <summary>How many bytes are looked at. Where there are more the last line is not counted: it may go on.</summary>
    const int Window = 65536;

    /// <summary>The number Excel gives text whose characters have two bytes, the higher one first, and no mark (that of UTF-32 with the higher ones first).</summary>
    const int Unmarked = 12001;

    /// <summary>The delimiters that are tried, in the order they are told; W stands for blanks.</summary>
    static readonly string[] Delimiters = [",", "\t", ";", ":", "|", "\u0001", "W"];

    static readonly MTableType Layout = MTableType.OfAny(MKeys.Of("PotentialDelimiter", "QuoteStyle", "MaxColumns", "NonEmptyColumns", "MaxRows", "NonEmptyRows"));

    public static MRecord Of(byte[] bytes)
    {
        var whole = bytes.Length <= Window;
        var (page, start) = CodeOf(bytes);
        var fields = new List<(string, MReference)> { ("Content.Type", MNull.Value) };
        if (page > 0)
            fields.Add(("Content.Encoding", MNumber.Of(page)));
        var piece = bytes.AsSpan(start, Math.Min(bytes.Length, Window) - start);
        if (page >= 0 && !piece.IsEmpty)
        {
            var code = page switch { 0 => Encoding.Latin1, Unmarked => new UTF32Encoding(true, false), _ => TextCode.Of(page)! };
            var text = code.GetString(piece);
            if (text.AsSpan().ContainsAnyExcept('\r', '\n'))
            {
                fields[0] = ("Content.Type", MText.Of("text/csv"));
                fields.Add(("Csv.PotentialDelimiters", Tried(text, whole)));
            }
        }
        return new MRecord([.. fields]);
    }

    /// <summary>The number of the code the bytes are text in, 0 where nothing tells it, less where they are no text; and where the text begins.</summary>
    static (int Page, int Start) CodeOf(ReadOnlySpan<byte> bytes)
    {
        switch (bytes)
        {
            case [0xFF, 0xFE, ..]:
                return (TextCode.Utf16, 2);
            case [0xFE, 0xFF, ..]:
                return (TextCode.BigEndian, 2);
            case [0xEF, 0xBB, 0xBF, ..]:
                return (TextCode.Utf8, 3);
        }
        if (bytes.Length > Window)
            bytes = bytes[..Window];
        // The first byte that is 0 tells which half of the characters is empty.
        switch (bytes.IndexOf((byte)0))
        {
            case 0:
                return bytes is [_, 0, ..] ? (-1, 0) : (Unmarked, 0);
            case 1:
                return (TextCode.Utf16, 0);
            case > 1:
                return (-1, 0);
        }
        foreach (var b in bytes)
        {
            if (b < ' ' && b is not ((byte)'\t' or (byte)'\r' or (byte)'\n'))
                return (-1, 0);
        }
        return bytes.IndexOfAnyInRange((byte)0x80, (byte)0xFF) >= 0 && System.Text.Unicode.Utf8.IsValid(bytes) ? (TextCode.Utf8, 0) : (0, 0);
    }

    /// <summary>
    /// What each delimiter makes of a text, with lines that end inside of quotes and with such that go on (QuoteStyle):
    /// the largest number of columns, the number most lines have, the lines that are not empty, and how many of them have
    /// that number (measured: "a;b" and "1;2;3" give 3, 2, 2 and 1).
    /// </summary>
    static MTable Tried(string text, bool whole)
    {
        var rows = new List<MRecord>();
        List<string>[] lines = [Lines(false), Lines(true)];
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

        List<string> Lines(bool quoting)
        {
            var all = BinaryLibrary.Cut(text, quoting, false);
            if (!whole && all.Count > 1)
                all.RemoveAt(all.Count - 1);
            return all.FindAll(line => line.Length > 0);
        }

        static int Blanks(string line, int place)
        {
            var end = place;
            while (end < line.Length && line[end] is ' ' or '\t')
                end++;
            return end - place;
        }
    }
}
