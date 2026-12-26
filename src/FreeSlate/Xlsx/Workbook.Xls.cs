using FreeSlate.Fonts;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xls;

namespace FreeSlate;

// Workbooks of Excel 2003 and older (.xls: BIFF8 and BIFF5 in a compound file, BIFF4, 3 and 2 as streams of records) as
// Excel 16 opens and saves them (measured, XlsxCheck xls and older).
public sealed partial class Workbook
{
    /// <summary>
    /// Opens a workbook of Excel 2003 or older (.xls) as <see cref="OpenXls(byte[], string?, FontLocator?)"/> describes; the sheet of a
    /// file that is a single sheet (Excel 2, 3 and 4) gets the file's name, as in Excel.
    /// </summary>
    public static Workbook OpenXls(string path, string? password = null, FontLocator? fonts = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenXls(File.ReadAllBytes(path), password, SheetNameOfFile(path), fonts);
    }

    /// <summary>
    /// Opens a workbook of Excel 2003 or older (.xls, [MS-XLS]): the stream of records read into the workbook Excel has
    /// when it opens the file, as Excel would save it as .xlsx: the sheets with their cells, formulas (shared and array
    /// formulas and data tables among them), rows and columns, merged cells, hyperlinks, notes, conditional formats,
    /// validations, window and printing, drawings and charts; the styles, names, external references and calculation
    /// settings of the workbook. What later versions add to files of Excel 97 to 2003 is read with them: tables, filters
    /// by color, scenarios, custom views, pivot tables with their caches, connections, maps of XML, properties and the
    /// project of macros. Files of Excel 97 to 2003, workbooks of Excel 5.0, 95 and 4 and the single sheets of Excel 2, 3
    /// and 4 are read alike, texts in the code page a file names. An encrypted workbook (RC4, RC4 CryptoAPI or the XOR
    /// obfuscation of Excel 95) opens with its password, or without one where Excel's default password opens it
    /// (workbooks whose structure a password protects).
    /// </summary>
    /// <param name="fonts">Where its fonts are, which its columns are measured in; the computer's when null (see <see cref="Fonts"/>).</param>
    /// <exception cref="InvalidDataException">The bytes are no .xls workbook, or the file is damaged.</exception>
    /// <exception cref="PasswordException">The workbook is encrypted and the password does not open it.</exception>
    public static Workbook OpenXls(byte[] bytes, string? password = null, FontLocator? fonts = null) => OpenXls(bytes, password, "Sheet1", fonts);

    static Workbook OpenXls(byte[] bytes, string? password, string sheetName, FontLocator? fonts)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        var book = XlsFile.Read(bytes, password, sheetName);
        var faces = BookFonts.Of(fonts);
        return new Workbook(OpcPackage.Open(XlsxParts.Write(book, faces)))
        {
            Faces = faces,
            Format = book.Version < 0x0600 ? WorkbookFormat.OlderExcel : WorkbookFormat.Excel97,
        };
    }
}
