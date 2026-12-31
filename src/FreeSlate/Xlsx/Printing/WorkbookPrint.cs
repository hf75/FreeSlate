using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The pages a workbook prints, sheet after sheet in the workbook's order (catalog: engine.pagination, engine.output):
/// the visible worksheets, each laid out by its own page setup (see SheetPrint) and drawn page by page (see
/// PagePainter). The pages are numbered on from sheet to sheet, from 1 or from the first page number a sheet sets, and
/// &amp;N counts them all (tests/corpus/xlsx/print/h-lines' P01).
/// </summary>
static class WorkbookPrint
{
    /// <summary>
    /// The sheets that print: the one asked for, hidden or not, else the visible ones but those that say they do not. LibreOffice
    /// prints them all where every one says so, and hidden sheets whose ranges to print are set (measured); so do the files of such programs.
    /// </summary>
    static List<Worksheet> Printed(Workbook book, string? name)
    {
        if (name != null)
            return [.. book.Sheets.Where(sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase))];
        var shown = book.Sheets.Where(sheet => sheet.Visibility == SheetVisibility.Visible || book.Said != null && PrintSettings.Read(sheet).Areas.Count > 0).ToList();
        return shown.FindAll(sheet => sheet.IsPrinted) is { Count: > 0 } printed ? printed : shown;
    }

    /// <param name="sheetName">The one sheet to print, hidden or not; all visible sheets when null.</param>
    /// <param name="ignorePrintAreas">Whether sheets print what they hold whatever print areas they set.</param>
    /// <param name="tagged">Whether the pages say which cells and objects they draw, for the tags of a PDF (see PageScene.Tagged).</param>
    public static List<PageScene> Scenes(Workbook book, string fileName, string folder, DateTime printed, string? sheetName, bool ignorePrintAreas, bool tagged = false)
    {
        var job = new PrintJob(fileName, folder, printed, book.Culture) { Tags = tagged ? new SheetTags(book) : null };
        var sheets = Printed(book, sheetName).Select(sheet => new SheetPrint(sheet, ignorePrintAreas)).ToList();
        var number = 1;
        foreach (var sheet in sheets)
        {
            if (sheet.Settings.FirstPageNumber is { } first)
                number = first;
            var index = 1;
            foreach (var page in sheet.Pages)
            {
                page.Index = index++;
                page.Number = number++;
            }
            job.Pages += sheet.Pages.Count;
        }
        // One named @page per paper size, as the other converters name them.
        var papers = new List<(int Width, int Height)>();
        var scenes = new List<PageScene>();
        foreach (var sheet in sheets)
        {
            var paper = papers.IndexOf((sheet.PageWidth, sheet.PageHeight));
            if (paper < 0)
            {
                papers.Add((sheet.PageWidth, sheet.PageHeight));
                paper = papers.Count - 1;
            }
            var before = scenes.Count;
            job.Tags?.Begin(sheet.Sheet);
            foreach (var page in sheet.Pages)
                scenes.Add(PagePainter.Paint(page, job, scenes.Count + 1, "paper" + paper));
            // The outline of a workbook are its sheets, of more than one of them.
            if (sheets.Count(s => s.Pages.Count > 0) > 1 && scenes.Count > before)
                scenes[before].Outline.Add(new OutlineEntry(sheet.Sheet.Name, 1, 0, 0));
        }
        LinkPlaces.Settle([.. sheets.SelectMany(s => s.Pages)], scenes, job);
        return scenes;
    }
}
