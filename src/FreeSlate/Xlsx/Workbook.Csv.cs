using FreeSlate.Xlsx;

namespace FreeSlate;

// Comma-separated files as Excel 16 opens them (measured, XlsxCheck csvtruth and tests/corpus/xlsx/csv).
public sealed partial class Workbook
{
    /// <summary>
    /// Opens a CSV file as Excel does: a workbook of one sheet named after the file (31 characters at most, square
    /// brackets made round), each value read as <see cref="OpenCsv(byte[], string, CsvOptions?)"/> describes.
    /// </summary>
    public static Workbook OpenCsv(string path, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenCsv(File.ReadAllBytes(path), SheetNameOfFile(path), options);
    }

    /// <summary>
    /// Reads a CSV file into a new workbook of one sheet, as Excel opens one. The bytes are UTF-8 after a byte order
    /// mark, UTF-16 after one (its values separated by tabs), else in the Windows code page of Western languages. Values
    /// are separated by the culture's list separator unless the options or a first line "sep=;" name another; a value
    /// between quotation marks may hold the separator, line breaks and quotation marks written twice. Each value goes
    /// into a cell as Excel takes it: a formula of the older kind where it begins with an equals sign and Excel takes
    /// it as one, or with a plus or minus sign and is no number, or with an at sign before a function's name; a number,
    /// a date or a time with the format its notation brings (two-digit years from 1950 to 2049); the culture's logical
    /// values and names of errors; else the text as it stands, an apostrophe in front and blanks around it included.
    /// A value longer than 32,759 characters goes on in a new row, as in Excel. The workbook is calculated.
    /// </summary>
    public static Workbook OpenCsv(byte[] bytes, string sheetName, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        options ??= new CsvOptions();
        var book = Create(sheetName);
        book.Culture = options.Culture;
        book.Clock = options.Clock;
        book.Sheets[0].ReadCsv(bytes, options);
        book.Calculate();
        return book;
    }

    /// <summary>The name Excel gives the sheet of a text file it opens: the file's name without its extension (measured).</summary>
    static string SheetNameOfFile(string path)
    {
        var name = Path.GetFileNameWithoutExtension(path).Replace('[', '(').Replace(']', ')');
        if (name.Length > 31)
            name = name[..31];
        try
        {
            CheckSheetName(name);
            return name;
        }
        catch (ArgumentException)
        {
            return "Sheet1";
        }
    }
}
