namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The characters a formula is written with: files write formulas one way for every language (arguments separated by
/// commas, a point in numbers, the rows of an array constant separated by semicolons); Excel shows and reads them in
/// the user's language, in German with semicolons between arguments and a comma in numbers. Cells are named by the
/// letters of their columns (A1) or by numbers (R1C1, in German Z1S1), whatever the language.
/// </summary>
sealed class Syntax(char argument, char @decimal, char arrayRow, char arrayColumn, Culture? culture = null, bool byNumbers = false, bool points = false)
{
    /// <summary>What separates a function's arguments, and references in a union.</summary>
    public readonly char Argument = argument;

    public readonly char Decimal = @decimal;
    public readonly char ArrayRow = arrayRow;
    public readonly char ArrayColumn = arrayColumn;

    /// <summary>
    /// The culture whose words a formula typed by a user is in (functions, logical values, error values, the words of
    /// a table's parts): the parts read keep the file's English words. Null for a formula in the file's notation.
    /// </summary>
    public readonly Culture? Culture = culture;

    /// <summary>Whether cells are named by the numbers of their rows and columns, with the letters and brackets of the culture.</summary>
    public readonly bool ByNumbers = byNumbers;

    /// <summary>
    /// Whether two points between cells are the colon, as Excel takes them in A1 where a formula is typed or given by a
    /// program (A1..B2, how spreadsheets before it wrote areas).
    /// </summary>
    public readonly bool Points = points;

    /// <summary>
    /// Whether a dot behind a value names a field of it (A1.Population), as where a formula is typed or given by a program:
    /// files write a function for it.
    /// </summary>
    public bool Fields { get; init; } = culture != null;

    /// <summary>The culture whose letters and brackets name rows and columns by numbers.</summary>
    public Culture Letters => Culture ?? Culture.EnUS;

    /// <summary>Whether what Lotus 1-2-3 had is read too: @SUM(A1..A3), @PI, #AND#.</summary>
    public bool Lotus { get; init; }

    /// <summary>Whether a word is one the notation has, in capital or small letters (those of the culture's language).</summary>
    public bool Same(ReadOnlySpan<char> typed, string word) => Culture?.Language.Same(typed, word) ?? typed.Equals(word, StringComparison.OrdinalIgnoreCase);

    /// <summary>The notation of the file.</summary>
    public static readonly Syntax File = new(',', '.', ';', ',');

    /// <summary>The notation of the file as a program may write it: with points for the colon, and one before a field.</summary>
    public static readonly Syntax FileByPoints = new(',', '.', ';', ',', null, false, true) { Fields = true };

    /// <summary>The notation of the file with cells named by numbers, as a program writes it.</summary>
    public static readonly Syntax FileByNumbers = new(',', '.', ';', ',', null, true) { Fields = true };

    /// <summary>The notation a user of a culture types formulas in.</summary>
    public static Syntax Typed(Culture culture, bool byNumbers = false, bool lotus = false) =>
        new(culture.ListSeparator, culture.DecimalSeparator, culture.ArrayRowSeparator, culture.ArrayColumnSeparator, culture, byNumbers, !byNumbers) { Lotus = lotus };
}
