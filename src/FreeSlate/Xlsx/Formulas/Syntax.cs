namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The characters a formula is written with: files write formulas one way for every language (arguments separated by
/// commas, a point in numbers, the rows of an array constant separated by semicolons); Excel shows and reads them in
/// the user's language, in German with semicolons between arguments and a comma in numbers.
/// </summary>
sealed class Syntax(char argument, char @decimal, char arrayRow, char arrayColumn)
{
    /// <summary>What separates a function's arguments, and references in a union.</summary>
    public readonly char Argument = argument;

    public readonly char Decimal = @decimal;
    public readonly char ArrayRow = arrayRow;
    public readonly char ArrayColumn = arrayColumn;

    /// <summary>The notation of the file.</summary>
    public static readonly Syntax File = new(',', '.', ';', ',');
}
