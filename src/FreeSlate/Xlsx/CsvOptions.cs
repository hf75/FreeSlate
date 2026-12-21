namespace FreeSlate.Xlsx;

/// <summary>
/// How a comma-separated file or a text file is read and written. The defaults are Excel's when code opens or saves a
/// CSV file: values in the American notation with commas between them. The user's culture gives the way Excel opens a
/// file from the Explorer and saves one from its menu: with <see cref="Culture.DeDE"/> semicolons between values,
/// decimal commas, German dates, logical values and names of errors. Excel's other kinds of text file are a separator
/// or an encoding away: "Text (Tab delimited)" has a tab as <see cref="Separator"/>, "Unicode Text" is
/// <see cref="CsvEncoding.Utf16"/>, "CSV UTF-8" <see cref="CsvEncoding.Utf8"/>.
/// </summary>
public sealed record CsvOptions
{
    /// <summary>The notation of numbers, dates, logical and error values and formulas.</summary>
    public Culture Culture { get; init; } = Culture.EnUS;

    /// <summary>
    /// The character between values; null for the culture's list separator, or a tab in a file of UTF-16. Reading
    /// without one given, a first line "sep=;" names it for the file it begins, as Excel takes it.
    /// </summary>
    public char? Separator { get; init; }

    /// <summary>
    /// Whether the file is one of Excel's text files, "Text (Tab delimited)", and not a CSV file: its values are
    /// separated by tabs, unless it is in UTF-8 with a byte order mark, which Excel reads with the culture's list
    /// separator as it reads a CSV file (measured); a first line "sep=;" names the separator all the same. Written,
    /// the values are separated by tabs. <see cref="Workbook.OpenCsv(string, CsvOptions?)"/> reads a file this way of
    /// itself where its name ends otherwise than in .csv (.txt, .tsv, .prn, .dat …), as Excel does.
    /// </summary>
    public bool TabDelimited { get; init; }

    /// <summary>
    /// The encoding a file is written in. Reading, the file's byte order mark says it, as Excel takes it: UTF-8,
    /// UTF-16, and without one the Windows code page of Western languages.
    /// </summary>
    public CsvEncoding Encoding { get; init; }

    /// <summary>
    /// The workbook's clock (<see cref="Workbook.Clock"/>) for a file read: its year is the one of a date written
    /// without one ("1/2" is the second of January of this year); null for the computer's.
    /// </summary>
    public Func<DateTime>? Clock { get; init; }
}

/// <summary>The encoding of a text file written, with the names of Excel's kinds of file that have it.</summary>
public enum CsvEncoding
{
    /// <summary>
    /// The Windows code page of Western languages (1252), of Excel's "CSV" and "Text (Tab delimited)": a character
    /// it has no place for becomes a question mark.
    /// </summary>
    Windows1252,

    /// <summary>UTF-8 with a byte order mark, of Excel's "CSV UTF-8".</summary>
    Utf8,

    /// <summary>UTF-16, little-endian with a byte order mark, of Excel's "Unicode Text", with tabs between values.</summary>
    Utf16,
}
