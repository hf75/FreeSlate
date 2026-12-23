namespace FreeSlate.Xlsx;

// Which words Excel takes for names, in a formula and where one is defined.
public sealed partial class Culture
{
    /// <summary>
    /// Whether a word cannot be a name because it reads as rows and columns by numbers, in English or in the culture's
    /// letters (measured in a German Excel, questions/r1c1/names): R, C, RC, R1C, Z, ZS, Z1S1, and whatever begins as a
    /// row or a column with its number: R1x, C1R1, R1S1, Z1S1_, R1C16385. Names are RCx, CR, RS, R0, RC0, R1048577C1,
    /// and R1.5 and RC1.5, where a point follows the first number (not R1C.x: =IFERROR(z1s.x,5) is shown with 'z1s.x').
    /// </summary>
    internal bool IsByNumbers(ReadOnlySpan<char> word) => IsByNumbers(word, 'R', 'C') || ReadsByNumbers(word);

    /// <summary>The same in the culture's letters alone: what stands between apostrophes where a formula is shown.</summary>
    internal bool ReadsByNumbers(ReadOnlySpan<char> word) => IsByNumbers(word, RowLetter, ColumnLetter);

    /// <summary>
    /// Whether a word that is a sheet's name reads as something else before an exclamation mark, or as the first of two
    /// sheets, where it is typed without quotes (measured in a German Excel): a logical value of the language (=TRUE!A1 in
    /// English, =WAHR!A1 in German), and what no name may be because it reads as rows and columns by numbers, but for
    /// those in the letters of the language and nothing else: German refuses =R!A1, =R1!A1, =R1C1!A1 and =R1x!A1 and
    /// takes =Z!A1 and =Z1S1!A1, English takes the first three and refuses =R1x!A1 (=Z1x!A1 in German is taken to be the same).
    /// </summary>
    internal bool HidesSheet(ReadOnlySpan<char> word) =>
        IsTrue(word) || IsFalse(word) || IsByNumbers(word) && !ByNumbers(word, RowLetter, ColumnLetter);

    /// <summary>What a word has of a row or a column: no letter, the letter alone, the letter with a number, or a number no row or column has.</summary>
    enum Line : byte { None, Own, Number, Beyond }

    static bool IsByNumbers(ReadOnlySpan<char> word, char rowLetter, char columnLetter)
    {
        var at = 0;
        var row = Read(word, ref at, rowLetter, Grid.Rows);
        if (row == Line.Beyond)
            return false;
        var column = Read(word, ref at, columnLetter, Grid.Columns);
        if (column == Line.Beyond)
            return row == Line.Number;
        if (row == Line.None && column == Line.None)
            return false;
        if (at == word.Length)
            return true;
        return (row == Line.Number || column == Line.Number) && (word[at] != '.' || row == Line.Number && column != Line.None);

        static Line Read(ReadOnlySpan<char> word, ref int at, char letter, int size)
        {
            if (at >= word.Length || char.ToUpperInvariant(word[at]) != letter)
                return Line.None;
            var start = ++at;
            var number = 0;
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                number = Math.Min(number * 10 + (word[at++] - '0'), Grid.Rows + 1);
            return at == start ? Line.Own : number >= 1 && number <= size ? Line.Number : Line.Beyond;
        }
    }
}
