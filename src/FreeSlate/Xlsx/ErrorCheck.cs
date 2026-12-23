namespace FreeSlate.Xlsx;

/// <summary>
/// What Excel looks for in cells while nobody types (File, Options, Formulas: background error checking) and marks with
/// a green corner. The names are those of Excel's object model; the check Excel numbers i there (XlErrorChecks) is the
/// bit 1 &lt;&lt; i - 1 here.
/// </summary>
[Flags]
public enum ErrorCheck
{
    None = 0,

    /// <summary>A formula whose result is an error.</summary>
    EvaluatesToError = 1 << 0,

    /// <summary>A text that reads as a date whose year has two digits, in the cell or in its formula.</summary>
    TextDate = 1 << 1,

    /// <summary>A number stored as a text: behind an apostrophe or in a cell of the text format.</summary>
    NumberAsText = 1 << 2,

    /// <summary>A formula unlike the ones on both sides of it, which are alike.</summary>
    InconsistentFormula = 1 << 3,

    /// <summary>A formula that leaves out cells beside the range it names.</summary>
    OmittedCells = 1 << 4,

    /// <summary>A formula in a cell that is not locked.</summary>
    UnlockedFormula = 1 << 5,

    /// <summary>A formula that names empty cells. Excel does not look for these unless it is told to.</summary>
    EmptyReference = 1 << 6,

    /// <summary>A value a table's validation does not allow.</summary>
    InvalidData = 1 << 7,

    /// <summary>A cell of a table's calculated column that holds something else than the column's formula.</summary>
    InconsistentColumnFormula = 1 << 8,

    /// <summary>A formula whose number format says something else than its result is.</summary>
    MisleadingFormat = 1 << 9,

    All = (1 << 10) - 1,

    /// <summary>The checks Excel makes unless it is told otherwise: all but the one for empty cells.</summary>
    Usual = All & ~EmptyReference,
}
