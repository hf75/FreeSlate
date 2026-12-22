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
    /// <exception cref="InvalidDataException">The file is no binary workbook, or its records are damaged.</exception>
    public static Workbook OpenXlsb(string path) => OpenXlsb(File.ReadAllBytes(path));

    /// <summary>Opens an Excel binary workbook (.xlsb) from the bytes of its file (see the overload for a path).</summary>
    /// <exception cref="InvalidDataException">The file is no binary workbook, or its records are damaged.</exception>
    public static Workbook OpenXlsb(byte[] bytes) =>
        new(XlsbPackage.Open(bytes, new Diagnostics())) { Format = WorkbookFormat.Binary };

    /// <summary>Saves the workbook as an Excel binary workbook (.xlsb).</summary>
    public void SaveXlsb(string path) => File.WriteAllBytes(path, ToXlsb());

    /// <summary>
    /// The workbook as the bytes of an Excel binary workbook (.xlsb): the parts of its .xlsx file written as the records
    /// Excel writes for them, the other parts as they are.
    /// </summary>
    public byte[] ToXlsb() => XlsbWriter.Write(ToArray());
}
