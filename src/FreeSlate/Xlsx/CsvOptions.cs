namespace FreeSlate.Xlsx;

/// <summary>
/// How a comma-separated file is read and written. The defaults are Excel's when code opens or saves a CSV file: values
/// in the American notation with commas between them. The user's culture gives the way Excel opens a file from the
/// Explorer and saves one from its menu: with <see cref="Culture.DeDE"/> semicolons between values, decimal commas,
/// German dates, logical values and names of errors.
/// </summary>
public sealed class CsvOptions
{
    /// <summary>The notation of numbers, dates, logical and error values and formulas.</summary>
    public Culture Culture { get; init; } = Culture.EnUS;

    /// <summary>
    /// The character between values; null for the culture's list separator, or a tab in a file of UTF-16. Reading
    /// without one given, a first line "sep=;" names it for the file it begins, as Excel takes it.
    /// </summary>
    public char? Separator { get; init; }

    /// <summary>
    /// Whether a file is written in UTF-8 with a byte order mark, as Excel's "CSV UTF-8", instead of the Windows code
    /// page of Western languages (1252) of Excel's "CSV", where a character it has no place for becomes a question mark.
    /// </summary>
    public bool Utf8 { get; init; }

    /// <summary>
    /// The workbook's clock (<see cref="Workbook.Clock"/>) for a file read: its year is the one of a date written
    /// without one ("1/2" is the second of January of this year); null for the computer's.
    /// </summary>
    public Func<DateTime>? Clock { get; init; }
}
