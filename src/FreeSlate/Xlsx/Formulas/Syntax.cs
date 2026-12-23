namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The characters a formula is written with: files write formulas one way for every language (arguments separated by
/// commas, a point in numbers, the rows of an array constant separated by semicolons); Excel shows and reads them in
/// the user's language, in German with semicolons between arguments and a comma in numbers. Cells are named by the
/// letters of their columns (A1) or by numbers (R1C1, in German Z1S1), whatever the language.
/// </summary>
sealed class Syntax(char argument, char @decimal, char arrayRow, char arrayColumn, Culture? culture = null, bool byNumbers = false)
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

    /// <summary>The culture whose letters and brackets name rows and columns by numbers.</summary>
    public Culture Letters => Culture ?? Culture.EnUS;

    /// <summary>The notation of the file.</summary>
    public static readonly Syntax File = new(',', '.', ';', ',');

    /// <summary>The notation of the file with cells named by numbers.</summary>
    public static readonly Syntax FileByNumbers = new(',', '.', ';', ',', null, true);

    /// <summary>The notation a user of a culture types formulas in.</summary>
    public static Syntax Typed(Culture culture, bool byNumbers = false) =>
        new(culture.ListSeparator, culture.DecimalSeparator, culture.ArrayRowSeparator, culture.ArrayColumnSeparator, culture, byNumbers);
}
