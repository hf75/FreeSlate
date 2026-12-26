using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// Opens an Excel binary workbook (.xlsb): its records are read into the parts an .xlsx file has, as Excel writes them
    /// when it saves the workbook as .xlsx, so that the workbook reads, calculates and saves as one opened from that file.
    /// Drawings, charts, pictures and macros come along as they are.
    /// </summary>
    /// <param name="fonts">Where its fonts are; the computer's when null (see <see cref="Fonts"/>).</param>
    /// <exception cref="InvalidDataException">The file is no binary workbook, or its records are damaged.</exception>
    public static Workbook OpenXlsb(string path, Fonts.FontLocator? fonts = null) => OpenXlsb(File.ReadAllBytes(path), fonts);

    /// <summary>Opens an Excel binary workbook (.xlsb) from the bytes of its file (see the overload for a path).</summary>
    /// <exception cref="InvalidDataException">The file is no binary workbook, or its records are damaged.</exception>
    public static Workbook OpenXlsb(byte[] bytes, Fonts.FontLocator? fonts = null) =>
        new(XlsbPackage.Open(bytes, new Diagnostics())) { Format = WorkbookFormat.Binary, Faces = BookFonts.Of(fonts) };
}
