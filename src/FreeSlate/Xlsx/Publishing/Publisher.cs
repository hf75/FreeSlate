using System.Net;
using System.Text;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

/// <summary>
/// Pages of the web with parts of a workbook. A page holds each part in an element of its own, which says as Excel's does that it was published (programs look for
/// <c>align=center x:publishsource="Excel"</c>), with its title above and what it shows as a table, charts, shapes and pictures over it as they lie on the sheet.
/// </summary>
static class Publisher
{
    const string Start = "<div id=\"", End = "</div><!--published-->", Own = "\" align=center x:publishsource=\"Excel\">";

    /// <summary>What the drawings of a part need of a style sheet; the element brings it along, whatever page it stands in.</summary>
    const string Looks = ".fs-over svg{position:absolute;left:0;top:0;overflow:visible}.fs-over text{white-space:pre}.fs-over .sp,.fs-over .grp{position:absolute;left:0;top:0;transform-origin:0 0}";

    /// <summary>A page with a part, or one that is there already with what the part's element holds now.</summary>
    public static string Page(string? page, string id, string heading, string title, string content)
    {
        var part = $"{Start}{WebUtility.HtmlEncode(id)}{Own}\n{(heading.Length > 0 ? $"<h1 style=\"font-size:14pt\">{WebUtility.HtmlEncode(heading)}</h1>\n" : "")}{content}{End}\n";
        if (page == null)
            return Around(title, part);
        var from = page.IndexOf($"{Start}{WebUtility.HtmlEncode(id)}\"", StringComparison.Ordinal);
        if (from >= 0)
            return page[..from] + part.TrimEnd('\n') + page[Close(page, from)..];
        var end = page.LastIndexOf("</body>", StringComparison.OrdinalIgnoreCase);
        return end < 0 ? page + part : page[..end] + part + page[end..];
    }

    static string Around(string title, string body) =>
        "<html xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"generator\" content=\"FreeSlate\">\n"
        + $"<title>{WebUtility.HtmlEncode(title)}</title>\n</head>\n<body>\n{body}</body>\n</html>\n";

    /// <summary>Where the element that begins at a place ends, whoever wrote it.</summary>
    static int Close(string page, int from)
    {
        var (depth, at) = (0, from);
        while (at < page.Length)
        {
            var (open, close) = (page.IndexOf("<div", at, StringComparison.OrdinalIgnoreCase), page.IndexOf("</div>", at, StringComparison.OrdinalIgnoreCase));
            if (close < 0)
                return page.Length;
            if (open >= 0 && open < close)
            {
                (depth, at) = (depth + 1, open + 4);
                continue;
            }
            at = close + "</div>".Length;
            if (--depth == 0)
                return string.CompareOrdinal(page, close, End, 0, End.Length) == 0 ? close + End.Length : at;
        }
        return page.Length;
    }

    /// <summary>All visible sheets of a workbook.</summary>
    public static string Whole(Workbook book)
    {
        var body = new StringBuilder();
        foreach (var sheet in book.Sheets.Where(s => s.Visibility == SheetVisibility.Visible))
            body.Append($"{Start}{WebUtility.HtmlEncode(sheet.Name)}\">\n<h1 style=\"font-size:14pt\">{WebUtility.HtmlEncode(sheet.Name)}</h1>\n{Content(sheet, sheet.Kind == SheetKind.Chart ? PublishedKind.Chart : PublishedKind.Sheet, "")}</div>\n");
        return Around(Path.GetFileNameWithoutExtension(book.FileName) is { Length: > 0 } name ? name : book.ActiveSheet.Name, body.ToString());
    }

    /// <summary>What a part shows, without a page around it.</summary>
    public static string Content(Worksheet sheet, PublishedKind kind, string source)
    {
        if (sheet.Kind == SheetKind.Chart)
            return Chart(sheet);
        if (!sheet.HasCells)
            return "";
        IReadOnlyList<RangeRef> areas = kind switch
        {
            PublishedKind.PrintArea when sheet.PrintArea is { Count: > 0 } printed => printed,
            PublishedKind.AutoFilter => sheet.AutoFilterRange is { } filtered ? [filtered] : throw Missing("filter"),
            PublishedKind.Range => [RangeRef.Parse(source)],
            PublishedKind.PivotTable => sheet.PivotTable(source) is { } table ? [table.TableRange] : throw Missing("pivot table"),
            PublishedKind.Query => Query(sheet, source) is { } filled ? [filled] : throw Missing("query"),
            _ => Used(sheet) is { } used ? [used] : [],
        };
        return string.Concat(areas.Select(a => Cells(sheet, a)));
    }

    /// <summary>The cells a query of a name fills; null where the sheet has none.</summary>
    public static RangeRef? Query(Worksheet sheet, string name) =>
        sheet.Workbook.QueryTableParts.All.FirstOrDefault(q => q.Sheet == sheet && string.Equals(q.Name, name, StringComparison.OrdinalIgnoreCase))?.Range;

    /// <summary>The address of a range as "$A$1:$B$2".</summary>
    public static string Absolute(RangeRef range)
    {
        static string Of(CellRef cell) => $"${CellRef.ColumnName(cell.Column)}${cell.Row + 1}";
        return range.IsSingleCell ? Of(range.First) : $"{Of(range.First)}:{Of(range.Last)}";
    }

    static InvalidOperationException Missing(string what) => new($"The sheet has no such {what} to publish.");

    /// <summary>From the first cell to the last that holds something or lies under a drawing.</summary>
    static RangeRef? Used(Worksheet sheet)
    {
        var (row, column) = sheet.UsedRange is { } used ? (used.LastRow, used.LastColumn) : (-1, -1);
        foreach (var drawing in sheet.Drawings.Where(d => !d.Hidden))
            (row, column) = (Math.Max(row, drawing.Cells.LastRow), Math.Max(column, drawing.Cells.LastColumn));
        return row < 0 ? null : new RangeRef(0, 0, row, column);
    }

    /// <summary>The table of a range, and the drawings that lie over it.</summary>
    static string Cells(Worksheet sheet, RangeRef range)
    {
        var table = sheet.CopyHtml(range);
        if (sheet.Drawings.Count == 0)
            return table;
        var device = new ScreenDevice(sheet, 100, 96) { Nesting = new LiveNesting() };
        var rows = Track.Lay(range.Row, range.LastRow, 0, 1 << 20, 0, device.RowHeight, hidden: false);
        var columns = Track.Lay(range.Column, range.LastColumn, 0, 1 << 20, 0, device.ColumnWidth, hidden: false);
        if (rows.Lines.Length == 0 || columns.Lines.Length == 0)
            return table;
        var items = ScreenPainter.Objects(device, new Html.SvgPaint { FocusPoints = true }, new SheetFlow(sheet.View.RightToLeft, columns.At[^1]), rows, columns, out var keeps);
        if (items.Count == 0)
            return table;
        var drawn = Pictures.Resolved(HtmlScene.Markup(items));
        GC.KeepAlive(keeps);
        var (width, height) = (Units.Css(columns.At[^1]), Units.Css(rows.At[^1]));
        return $"<div style=\"position:relative;width:{width}px;text-align:left\">\n<style>{Looks}</style>\n{table}<div class=\"fs-over\" style=\"position:absolute;left:0;top:0;width:{width}px;height:{height}px;overflow:hidden\">{drawn}</div>\n</div>\n";
    }

    static string Chart(Worksheet sheet) => sheet.Drawings.FirstOrDefault(d => d.Chart != null) is null ? "" : string.Concat(sheet.Workbook.Pages(sheet.Name).Select(HtmlScene.Page));
}
