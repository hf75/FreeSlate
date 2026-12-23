using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// The pages the workbook prints as it is now, as they are drawn: for a preview, a printer or a PDF. Headers and
    /// footers name the file by <see cref="FileName"/>.
    /// </summary>
    /// <param name="sheet">The name of the one sheet to print, hidden or not; all visible sheets when null.</param>
    /// <param name="ignorePrintAreas">Whether sheets print what they hold whatever print areas they set.</param>
    /// <param name="printed">The time the workbook prints at, which the date and time of headers and footers show; now when null.</param>
    public List<PageScene> Pages(string? sheet = null, bool ignorePrintAreas = false, DateTime? printed = null) =>
        WorkbookPrint.Scenes(this, BookName(Culture) ?? "", Folder ?? "", printed ?? Clock?.Invoke() ?? DateTime.Now, sheet, ignorePrintAreas);

    /// <summary>What headers and footers say of the workbook in a window that shows its pages, of which there are so many.</summary>
    internal PrintJob PrintNow(int pages) => new(BookName(Culture) ?? "", Folder ?? "", Clock?.Invoke() ?? DateTime.Now, Culture) { Pages = pages };
}
