using FreeSlate.Html;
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
    public List<PageScene> Pages(string? sheet = null, bool ignorePrintAreas = false, DateTime? printed = null) => Pages(sheet, ignorePrintAreas, printed, tagged: false);

    /// <param name="tagged">Whether the pages say which cells and objects they draw, for the tags of a PDF (see PageScene.Tagged).</param>
    internal List<PageScene> Pages(string? sheet, bool ignorePrintAreas, DateTime? printed, bool tagged) =>
        WorkbookPrint.Scenes(this, BookName(Culture) ?? "", Folder ?? "", printed ?? Clock?.Invoke() ?? DateTime.Now, sheet, ignorePrintAreas, tagged);

    /// <summary>
    /// Whether Excel 2007 or an older program saved the workbook, whose charts mean other things by what they leave out (see
    /// PresentationContext.Office2007): one of its two versions says so, whatever the other does.
    /// </summary>
    internal bool Office2007 => office2007 ??= Pptx.PresentationContext.VersionOf(Package) < 13
        || markup.Root!.Element(markup.Root.Name.Namespace + "fileVersion") is { } version && (string?)version.Attribute("appName") == "xl" && (string?)version.Attribute("lastEdited") == "4";

    bool? office2007;

    /// <summary>The outlines of the large letters in the charts and shapes of all sheets, which their markup names (see <see cref="PageScene.Glyphs"/>).</summary>
    internal GlyphCache Glyphs { get; } = new();

    /// <summary>The families of the other letters there, which HTML may have to bring along.</summary>
    internal HashSet<string> DrawnFonts { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What headers and footers say of the workbook in a window that shows its pages, of which there are so many.</summary>
    internal PrintJob PrintNow(int pages) => new(BookName(Culture) ?? "", Folder ?? "", Clock?.Invoke() ?? DateTime.Now, Culture) { Pages = pages };
}
