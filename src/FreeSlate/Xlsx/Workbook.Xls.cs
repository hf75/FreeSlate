using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xls;

namespace FreeSlate;

// Excel 97-2003 workbooks (.xls, BIFF8 in a compound file) as Excel 16 opens and saves them (measured, XlsxCheck xls).
public sealed partial class Workbook
{
    /// <summary>
    /// Opens an Excel 97-2003 workbook (.xls) as <see cref="OpenXls(byte[], string?)"/> describes.
    /// </summary>
    public static Workbook OpenXls(string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenXls(File.ReadAllBytes(path), password);
    }

    /// <summary>
    /// Opens an Excel 97-2003 workbook (.xls, [MS-XLS]): the workbook stream of the compound file read into the workbook
    /// Excel has when it opens the file, as Excel would save it as .xlsx: the sheets with their cells, formulas (shared
    /// and array formulas and data tables among them), rows and columns, merged cells, hyperlinks, notes, conditional
    /// formats, validations, window and printing; the styles, names, external references and calculation settings of
    /// the workbook. An encrypted workbook (RC4 or RC4 CryptoAPI) opens with its password, or without one where Excel's
    /// default password opens it (workbooks whose structure a password protects).
    /// </summary>
    /// <exception cref="InvalidDataException">The bytes are no Excel 97-2003 workbook, or the file is damaged.</exception>
    /// <exception cref="PasswordException">The workbook is encrypted and the password does not open it.</exception>
    public static Workbook OpenXls(byte[] bytes, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        return new Workbook(OpcPackage.Open(XlsxParts.Write(XlsFile.Read(bytes, password)))) { Format = WorkbookFormat.Excel97 };
    }
}
