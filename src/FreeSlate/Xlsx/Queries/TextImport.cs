using System.Text;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The lines of a text file, taken apart as a connection's settings say (measured with QueryTables.Add("TEXT;…") over files with
/// tabs, semicolons, blanks and columns of fixed widths, XlsxCheck make 46). The file is cut into lines first, so that a text
/// between quotation marks ends with its line; an empty line stays an empty row; a value is taken as one typed by the user of
/// the workbook's language, numbers with the signs the settings name.
/// </summary>
sealed class TextImport : RangeSource
{
    readonly List<List<string>> lines;
    readonly List<TextColumnKind> kinds;
    readonly TextToColumnsOptions options;

    TextImport(List<List<string>> lines, List<TextColumnKind> kinds, TextToColumnsOptions options)
    {
        (this.lines, this.kinds, this.options) = (lines, kinds, options);
        Columns = Math.Max(lines.Max(l => l.Count), 1);
    }

    public override int Columns { get; }

    public override int Rows => lines.Count;

    /// <summary>Takes a file apart.</summary>
    /// <exception cref="InvalidOperationException">The file holds nothing, or no line where the settings have it begin.</exception>
    public static TextImport Read(byte[] bytes, TextSettings settings, CancellationToken cancel)
    {
        var text = Decode(bytes, settings.CodePage);
        var delimiters = new StringBuilder();
        foreach (var (used, sign) in new[] { (settings.Tab, '\t'), (settings.Space, ' '), (settings.Comma, ','), (settings.Semicolon, ';') })
        {
            if (used)
                delimiters.Append(sign);
        }
        if (settings.Other is { } other)
            delimiters.Append(other);
        var (types, widths, delimited) = (settings.Types, settings.Widths, settings.Delimited);
        var options = new TextToColumnsOptions
        {
            Delimiters = delimiters.ToString(), Consecutive = settings.Joined, Quote = settings.Quote, DecimalSeparator = Sign(settings.DecimalSeparator), ThousandsSeparator = Sign(settings.ThousandsSeparator),
            Read = true,
        };
        var starts = new List<int> { 0 };
        foreach (var width in widths)
            starts.Add(starts[^1] + width);
        TextColumnKind Kind(int field) => field < types.Count ? types[field] : TextColumnKind.General;

        var (lines, most) = (new List<List<string>>(), 0);
        var (at, number) = (0, 0);
        while (at < text.Length && lines.Count < Grid.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            var end = text.AsSpan(at).IndexOfAny('\r', '\n') is >= 0 and var length ? at + length : text.Length;
            if (++number >= settings.FirstRow)
            {
                var line = text[at..end];
                var fields = line.Length == 0 ? [] : delimited ? TextSplitter.Fields(line, options) : TextSplitter.Widths(line, starts);
                most = Math.Max(most, fields.Count);
                lines.Add([.. fields.Where((_, f) => Kind(f) != TextColumnKind.Skip).Take(Grid.Columns)]);
            }
            at = end + (end + 1 < text.Length && text[end] == '\r' && text[end + 1] == '\n' ? 2 : 1);
        }
        if (lines.Count == 0)
            throw new InvalidOperationException("The text file is empty.");
        return new TextImport(lines, [.. Enumerable.Range(0, most).Select(Kind).Where(k => k != TextColumnKind.Skip)], options);
    }

    static char? Sign(string text) => text.Length > 0 ? text[0] : null;

    /// <summary>
    /// The text of a file by the number of its characters' set. The mark of UTF-16 at its beginning is known without one; that
    /// of UTF-8 is left out, but says nothing of the rest, which is read as the settings have it (both measured).
    /// </summary>
    static string Decode(byte[] bytes, int page)
    {
        var from = bytes.AsSpan();
        if (from.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]))
            from = from[3..];
        else if (from.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]))
        {
            from = from[2..];
            page = 1200;
        }
        var text = page switch
        {
            1252 => Windows1252.Decode(from),
            65001 => Encoding.UTF8.GetString(from),
            1200 => Encoding.Unicode.GetString(from),
            1201 => Encoding.BigEndianUnicode.GetString(from),
            _ => CodePagesEncodingProvider.Instance.GetEncoding(page)?.GetString(from) ?? Windows1252.Decode(from),
        };
        return text.Contains('\0') ? text.Replace("\0", "", StringComparison.Ordinal) : text;
    }

    public override void Write(Worksheet sheet, int row, int column, int rows)
    {
        // Years of two digits are those from 1950 to 2049 in a file, whatever a column is taken for (measured).
        var before = Culture.EarliestYear;
        Culture.EarliestYear = 1950;
        try
        {
            for (var r = 0; r < rows; r++)
            {
                for (var f = 0; f < lines[r].Count; f++)
                {
                    if (lines[r][f].Length > 0)
                        TextSplitter.Enter(sheet, row + r, column + f, lines[r][f], kinds[f], options);
                }
            }
        }
        finally
        {
            Culture.EarliestYear = before;
        }
    }
}
