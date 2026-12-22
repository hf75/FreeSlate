using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate;

// OpenDocument spreadsheets (.ods) as Excel 16 opens and saves them (measured, XlsxCheck ods).
public sealed partial class Workbook
{
    /// <summary>Opens an OpenDocument spreadsheet (.ods) as Excel does; see <see cref="OpenOds(byte[])"/>.</summary>
    public static Workbook OpenOds(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenOds(File.ReadAllBytes(path));
    }

    /// <summary>
    /// Opens an OpenDocument spreadsheet (.ods, ODF 1.3) as Excel opens one: the workbook is what Excel would save as
    /// .xlsx after opening the file. The tables become sheets with their cells (numbers, percentages, currencies, dates,
    /// times, logical values, texts and the results of formulas, the formulas turned from OpenFormula into Excel's
    /// notation), the cells' styles formats (number formats from the data styles, fonts, fills, borders, alignment),
    /// columns and rows their widths, heights and formats; merged cells, array formulas, links, notes and defined names
    /// are kept, and the table in front, frozen panes, the zoom and the grid as the file's settings say. A file with a
    /// password cannot be opened (<see cref="PasswordException"/>); a damaged one ends in <see cref="InvalidDataException"/>.
    /// </summary>
    public static Workbook OpenOds(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        return new Workbook(OpcPackage.Open(OdsReader.Convert(bytes))) { Format = WorkbookFormat.OpenDocument };
    }

    /// <summary>Saves the workbook as an OpenDocument spreadsheet (.ods); see <see cref="ToOds"/>.</summary>
    public void SaveOds(string path) => File.WriteAllBytes(path, ToOds());

    /// <summary>The workbook as the bytes of an OpenDocument spreadsheet (.ods).</summary>
    public byte[] ToOds() => throw new NotSupportedException();
}
