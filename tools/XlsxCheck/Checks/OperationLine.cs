namespace XlsxCheck.Checks;

/// <summary>
/// A line that does something to a range (or a table) that is no value, format or sort: its operation and the words
/// after it.
/// <code>
/// A1:A3 op fill A1:A12 series      the range's cells filled over the range named (Excel's fill handle): default, copy,
///                                  series, formats, values, days, weekdays, months, years, linear or growth
/// A1:A12 op filldown               its first line copied to the others (filldown, fillup, fillleft, fillright)
/// A1:A12 op series columns growth step 2 stop 100      a series of its first cells (rows or columns; linear, growth,
///                                  days, weekdays, months, years, autofill; step, stop and trend where given)
/// A1:C9 op replace "x" "y" whole case                  every "x" in the cells becomes "y"
/// A1:C9 op dedupe 1,2 header       rows alike in the columns named taken out, but for the first
/// A1:A9 op split D1 ";" ...        the texts of a column split into columns from D1 on
/// A1:D9 op subtotal 1 sum 3,4 ...  a subtotal of columns 3 and 4 behind each change in column 1
/// Sales op resize A1:D9            a table takes another range (unlist, delete, rename Name; totals on, headers off;
///                                  total 2 sum: what the totals row says of its second column; addrow, delrow,
///                                  addcolumn and delcolumn with the place counted from one, none for the end)
/// A9 op type "x"                   a text typed into a cell
/// </code>
/// </summary>
public sealed record OperationLine(string Name, List<string> Words)
{
    static readonly HashSet<string> Known =
    [
        "fill", "filldown", "fillup", "fillleft", "fillright", "series", "replace", "dedupe", "split", "subtotal", "unsubtotal",
        "resize", "unlist", "totals", "total", "headers", "rename", "delete", "addrow", "delrow", "addcolumn", "delcolumn", "type", "enter",
    ];

    public static OperationLine Parse(string text, int line)
    {
        var words = Questions.Words(text, line);
        if (words.Count == 0 || !Known.Contains(words[0]))
            throw new FormatException($"Line {line}: no operation '{text}'.");
        return new OperationLine(words[0], [.. words.Skip(1).Where(w => w != ",").Select(w => w[0] == '"' ? Questions.Text(w, line) : w)]);
    }

    /// <summary>Whether one of the words stands in the line.</summary>
    public bool Has(string word) => Words.Contains(word);

    /// <summary>The number after a word; null where the word is not there.</summary>
    public double? After(string word) =>
        Words.IndexOf(word) is >= 0 and var at && at + 1 < Words.Count
            ? double.Parse(Words[at + 1], System.Globalization.CultureInfo.InvariantCulture) : null;
}
