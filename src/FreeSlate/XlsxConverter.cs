using System.Globalization;
using System.Net;
using System.Text;
using FreeSlate.Fonts;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate;

/// <summary>
/// Converts a workbook into the pages Excel prints it on (catalog: engine.output and engine.pagination for xlsx): every
/// visible worksheet laid out by its page setup (sheet.pageSetup: paper, orientation, margins, scale or fitting to pages,
/// print area and titles, breaks, gridlines and headings, headers and footers), its cells drawn the way Excel prints
/// them at 600 pixels per inch, in the order Excel prints the sheets.
/// </summary>
public static class XlsxConverter
{
    const string Css = """
        *{box-sizing:border-box}
        html,body{margin:0;padding:0}
        body{background:#7f7f7f;font-family:system-ui,sans-serif}
        .page{position:relative;overflow:hidden;margin:16px auto;background:#fff}
        body:has(.page:target){background:#fff}
        body:has(.page:target) .page:not(:target){display:none}
        .page:target{margin:0}
        .page>svg,.page div>svg{position:absolute;left:0;top:0;overflow:visible}
        .page text,.rf text{white-space:pre;font-variant-ligatures:none}
        .page text.sel,.rf text.sel{fill-opacity:0}
        .sp,.grp{position:absolute;left:0;top:0;transform-origin:0 0}
        .glyphs{position:absolute;left:0;top:0}
        @media print{body{background:none}.page{margin:0;break-after:page}}
        """;

    /// <summary>The pages a workbook prints, as they are drawn (see PageScene), for backends other than HTML.</summary>
    /// <param name="password">The password of a workbook that needs one.</param>
    /// <param name="culture">
    /// The regional format numbers, dates and the logical values and errors are shown in, the system's
    /// (<see cref="CultureInfo.CurrentCulture"/>) as in Excel when null.
    /// </param>
    /// <param name="sheet">The name of the one sheet to print, hidden or not; all visible sheets when null.</param>
    /// <param name="ignorePrintAreas">Whether sheets print what they hold whatever print areas they set.</param>
    /// <param name="printed">The time the workbook prints at, which the date and time of headers and footers show; now when null.</param>
    /// <param name="fonts">Where fonts are found; <see cref="FontLocator.Default"/> when null.</param>
    /// <exception cref="PasswordException">The workbook needs a password, or the password is wrong.</exception>
    public static List<PageScene> ToScenes(string xlsxPath, string? password = null, CultureInfo? culture = null, string? sheet = null,
        bool ignorePrintAreas = false, DateTime? printed = null, FontLocator? fonts = null)
    {
        using var book = Opened(xlsxPath, password, culture, fonts);
        return Scenes(book, xlsxPath, sheet, ignorePrintAreas, printed);
    }

    internal static List<PageScene> Scenes(Workbook book, string path, string? sheet, bool ignorePrintAreas, DateTime? printed, bool tagged = false)
    {
        var full = Path.GetFullPath(path);
        return WorkbookPrint.Scenes(book, Path.GetFileName(full), (Path.GetDirectoryName(full) ?? "") + Path.DirectorySeparatorChar, printed ?? DateTime.Now,
            sheet, ignorePrintAreas, tagged);
    }

    /// <summary>The HTML document of a workbook's printed pages, one below the other at their size, a single page through #page-N.</summary>
    /// <param name="paperExtra">
    /// Points of paper added right of and below every page when it is printed (the fidelity tool prints wider paper than
    /// the page, because browsers round paper sizes, and cuts the page out again); 0 prints on the page's size.
    /// </param>
    /// <inheritdoc cref="ToScenes"/>
    public static string ToHtml(string xlsxPath, string? password = null, CultureInfo? culture = null, string? sheet = null,
        bool ignorePrintAreas = false, DateTime? printed = null, double paperExtra = 0, FontLocator? fonts = null)
    {
        using var book = Opened(xlsxPath, password, culture, fonts);
        return Html(book, Scenes(book, xlsxPath, sheet, ignorePrintAreas, printed), Path.GetFileNameWithoutExtension(xlsxPath), paperExtra);
    }

    /// <summary>The HTML document of the pages an open workbook prints, as it is now (see <see cref="Workbook.Pages"/>).</summary>
    public static string ToHtml(Workbook book, string? sheet = null, bool ignorePrintAreas = false, DateTime? printed = null) =>
        Html(book, book.Pages(sheet, ignorePrintAreas, printed), Path.GetFileNameWithoutExtension(book.FileName) is { Length: > 0 } name ? name : book.ActiveSheet.Name, 0);

    /// <summary>Writes the HTML document of a workbook's printed pages to a file.</summary>
    /// <inheritdoc cref="ToScenes"/>
    public static void ToFile(string xlsxPath, string htmlPath, string? password = null, CultureInfo? culture = null, string? sheet = null,
        bool ignorePrintAreas = false, DateTime? printed = null, FontLocator? fonts = null)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(htmlPath))!);
        File.WriteAllText(htmlPath, ToHtml(xlsxPath, password, culture, sheet, ignorePrintAreas, printed, fonts: fonts));
    }

    internal static Workbook Opened(string path, string? password, CultureInfo? culture, FontLocator? fonts)
    {
        var book = Workbook.Open(path, password, fonts);
        book.Culture = Culture.Get((culture ?? CultureInfo.CurrentCulture).Name);
        return book;
    }

    static string Html(Workbook book, List<PageScene> scenes, string title, double paperExtra)
    {
        var body = new StringBuilder();
        var papers = new SortedDictionary<string, (double Width, double Height)>(StringComparer.Ordinal);
        var families = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var scene in scenes)
        {
            body.Append(HtmlScene.Page(scene));
            papers.TryAdd(scene.Paper, (scene.Width, scene.Height));
            foreach (var item in scene.Items)
                Families(item, families);
        }
        families.UnionWith(book.DrawnFonts);
        var paperCss = new StringBuilder();
        foreach (var (name, (width, height)) in papers)
            paperCss.Append($"@page {name}{{size:{Units.Css(width + paperExtra)}pt {Units.Css(height + paperExtra)}pt;margin:0}}.{name}{{page:{name}}}\n");
        var html = new StringBuilder();
        html.Append("<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n");
        html.Append($"<title>{WebUtility.HtmlEncode(title)}</title>\n<meta name=\"generator\" content=\"FreeSlate\">\n");
        html.Append("<style>\n").Append(PptxConverter.FontFaces(families, book.Fonts)).Append(Css).Append('\n').Append(paperCss).Append("</style>\n</head>\n<body>\n");
        html.Append(book.Glyphs.Svg());
        html.Append("<main class=\"document\">\n").Append(body).Append("</main>\n</body>\n</html>\n");
        return html.ToString();
    }

    /// <summary>The families of the fonts a scene item and the items it holds set their text in.</summary>
    static void Families(SceneItem item, HashSet<string> families)
    {
        if (item is TextItem text)
            families.Add(text.Font.Family);
        if (item is IHoldsItems holder)
        {
            foreach (var inner in holder.Items)
                Families(inner, families);
        }
    }
}
