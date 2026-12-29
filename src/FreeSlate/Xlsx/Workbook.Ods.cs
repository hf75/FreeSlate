using FreeSlate.Fonts;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate;

// OpenDocument spreadsheets (.ods) as Excel 16 opens and saves them (measured, XlsxCheck ods).
public sealed partial class Workbook
{
    /// <summary>Opens an OpenDocument spreadsheet (.ods) as Excel does; see <see cref="OpenOds(byte[], FontLocator?)"/>.</summary>
    public static Workbook OpenOds(string path, FontLocator? fonts = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenOds(File.ReadAllBytes(path), fonts);
    }

    /// <summary>
    /// Opens an OpenDocument spreadsheet (.ods, ODF 1.3) as a workbook of Excel. The tables become sheets with their cells
    /// (numbers, percentages, currencies, dates, times, logical values, texts and the results of formulas, the formulas
    /// turned from OpenFormula into Excel's notation), the cells' styles formats (number formats from the data styles,
    /// fonts, fills, borders, alignment), columns and rows their widths, heights and formats; merged cells, array formulas,
    /// links, notes and defined names are kept, pivot tables on the cells the file has of them, shapes, pictures, charts,
    /// controls and sparklines, scenarios, the last consolidation, the arrows between cells and the history of changes, and
    /// the table in front, frozen panes, the zoom and the grid as the file's settings say. A file with a password is opened
    /// with <see cref="Open(byte[], string?, FontLocator?)"/>.
    /// </summary>
    /// <remarks>
    /// The values the file has of its formulas stand until something is changed or <see cref="Calculate"/> is called. A file
    /// that neither Excel nor this engine wrote is printed as LibreOffice prints it.
    /// </remarks>
    /// <param name="fonts">Where its fonts are, which its columns are measured in; the computer's when null (see <see cref="Fonts"/>).</param>
    /// <exception cref="PasswordException">The file needs a password.</exception>
    /// <exception cref="InvalidDataException">The file is damaged, or no spreadsheet.</exception>
    public static Workbook OpenOds(byte[] bytes, FontLocator? fonts = null) => OpenOds(bytes, null, fonts);

    static Workbook OpenOds(byte[] bytes, string? password, FontLocator? fonts)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        return Read(bytes, password, BookFonts.Of(fonts), null);
    }

    static Workbook Read(byte[] bytes, string? password, BookFonts faces, OdsMarks? marks) =>
        OdsReader.Open(bytes, password, faces, package => new Workbook(package) { Format = WorkbookFormat.OpenDocument, Faces = faces }, marks);

    /// <summary>The file of OpenDocument the workbook was read from, without its password; null where it was read from none.</summary>
    internal byte[]? Foreign { get; set; }

    /// <summary>What the file says of the sizes of columns and rows, in which the workbook prints; null where it prints as Excel prints it.</summary>
    internal Xlsx.Printing.SaidSizes? Said { get; set; }

    /// <summary>Where the last consolidation put its result: a workbook's file does not keep it, one of OpenDocument does.</summary>
    internal (Worksheet Sheet, CellRef At)? Consolidated { get; set; }

    /// <summary>The cells whose formulas named others by labels in the file of OpenDocument, whether these were found or not; null where none did.</summary>
    internal List<(Worksheet Sheet, int Row, int Column)>? Labelled { get; set; }

    /// <summary>
    /// The workbook as a spreadsheet of OpenDocument: where it was read from one, that file, in which only what was changed since is
    /// changed, so that also what this engine knows nothing of stays; else a new one.
    /// </summary>
    internal byte[] InOpenDocument(bool template, bool flat, string? password)
    {
        if (Foreign is { } file)
        {
            OdsWriter.Allow(this);
            if (Odf.OdfMerge.Save(file, (bytes, marks) => Read(bytes, null, Faces, marks), this, template, flat, password) is { } saved)
                return saved;
        }
        var whole = OdsWriter.Write(this, flat ? null : password, template);
        return flat ? Odf.OdfFlat.Write(whole) : whole;
    }

    /// <summary>Saves the workbook as an OpenDocument spreadsheet (.ods); see <see cref="ToOds"/>.</summary>
    public void SaveOds(string path) => File.WriteAllBytes(path, ToOds());

    /// <summary>
    /// The workbook as the bytes of an OpenDocument spreadsheet (.ods, ODF 1.3) that Excel and LibreOffice open: its
    /// cells with values, formulas (in OpenFormula) and formats, columns, rows and their outline, merged cells, links,
    /// notes, defined names, conditional formats, validations, filters, pictures, shapes, charts, controls and embedded
    /// files, sparklines, scenarios, the last consolidation, the arrows between cells, the history of changes, how the sheets
    /// print, how the window shows them, and pivot tables. What the format has no words
    /// for is left out: the formulas of LAMBDA functions and data tables (their values stay), pivot tables with calculated
    /// fields or records from outside the workbook (their cells stay), slicers, macros, queries and the data model; charts
    /// of the newer kinds become pictures, tables named ranges whose cells keep the look their table's style gave them.
    /// </summary>
    /// <remarks>
    /// A workbook that was opened from an OpenDocument spreadsheet is saved as that file again, in which only what was changed since is
    /// changed: what the engine has no words for stays in it to the letter.
    /// </remarks>
    /// <exception cref="InvalidOperationException">
    /// A sheet is protected with a password of which only the hash is known that Excel writes since 2013; the format cannot carry it over. The short hash of older files can be said in it,
    /// and so can a password that was given to <see cref="Worksheet.Protect"/> since the workbook was opened.
    /// </exception>
    public byte[] ToOds() => InOpenDocument(false, false, null);
}
