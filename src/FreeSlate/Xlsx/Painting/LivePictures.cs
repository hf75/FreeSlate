using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Painting;

/// <summary>How deep in pictures of cells a sheet is being painted, and how many more of them a picture of a window may take.</summary>
sealed class LiveNesting
{
    /// <summary>
    /// Excel paints a picture that shows itself with what it showed before, so that it holds one more of itself each time.
    /// Here it holds as many as Excel's window did after a few changes, and no more than so many pictures are painted in
    /// others for one on the sheet: some that show each other would double with each step.
    /// </summary>
    const int Deepest = 5, Most = 60;

    int depth, painted;

    public bool Enter()
    {
        if (depth == Deepest || painted == Most)
            return false;
        depth++;
        painted++;
        return true;
    }

    public void Leave() => depth--;
}

/// <summary>
/// Pictures of cells (Excel's camera; Picture.Formula): the picture shows a range as its window does at 100 percent, with
/// the objects over it, stretched into the picture's frame, on paper too. Measured in pictures of Excel's window: the
/// image takes in the line before the first column and row, so that one in the range's own size is a pixel narrower than
/// the cells; what has no fill is transparent; the gridlines are there where the window of the range's sheet shows them;
/// letters are stretched with the rest. The file keeps the picture Excel painted last (an EMF), which it shows until a
/// cell changes; here the cells are painted at once.
/// </summary>
static class LivePictures
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";

    /// <summary>A range that takes more pixels than this shows the picture the file keeps: whole columns, which nobody could make out.</summary>
    const int Largest = 20000;

    /// <summary>What says that a picture shows cells (a14:cameraTool, [MS-ODRAWXML] 2.3.1.1); null for an ordinary one.</summary>
    public static XElement? Camera(XElement picture) => picture.Name.LocalName != "pic" ? null
        : picture.Elements().FirstOrDefault(e => e.Name.LocalName == "nvPicPr")?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPicPr")?.Element(A + "extLst")?.Elements(A + "ext").Elements(A14 + "cameraTool").FirstOrDefault();

    /// <summary>The cells a picture shows, as its file names them; null for an ordinary picture.</summary>
    public static string? Reference(XElement picture) => (string?)Camera(picture)?.Attribute("cellRange") is { } text && text.Trim().TrimStart('=') is { Length: > 0 } reference ? reference : null;

    /// <summary>
    /// The items of a picture of cells in a frame in points; null where its cells cannot be found, or lie too deep in
    /// pictures of themselves: then the picture the file keeps is shown.
    /// </summary>
    /// <param name="cut">What is cut off the image at its left, top, right and bottom, as parts of its size.</param>
    /// <param name="keeps">Takes what keeps the pictures the items name.</param>
    public static List<SceneItem>? Draw(Worksheet home, string reference, ObjectFrame frame, (double Left, double Top, double Right, double Bottom) cut, SvgPaint paint, LiveNesting? within, List<object> keeps)
    {
        if (ControlCells.Find(home, reference) is not var (sheet, range))
            return null;
        var nesting = within ?? new LiveNesting();
        if (!nesting.Enter())
            return null;
        try
        {
            var device = new ScreenDevice(sheet, 100, 96) { Nesting = nesting };
            // The first cells begin behind the lines before them.
            var rows = Track.Lay(range.Row, range.LastRow, 1, Largest, 0, device.RowHeight, hidden: false);
            var columns = Track.Lay(range.Column, range.LastColumn, 1, Largest, 0, device.ColumnWidth, hidden: false);
            if (rows.At[^1] >= Largest || columns.At[^1] >= Largest)
                return null;
            if (rows.Lines.Length == 0 || columns.Lines.Length == 0)
                return [];
            var items = ScreenPainter.Paint(device, paint, new SheetWindowColors(), rows.Lines, columns.Lines, 1, 1, sheet.View.GridLines, out var cells);
            items.AddRange(ScreenPainter.Objects(device, paint, rows, columns, out var objects));
            foreach (var kept in (object?[])[cells, objects])
            {
                if (kept != null)
                    keeps.Add(kept);
            }
            var (width, height) = ((double)columns.At[^1], (double)rows.At[^1]);
            var (wide, high) = (width * (1 - cut.Left - cut.Right), height * (1 - cut.Top - cut.Bottom));
            if (!(wide > 0 && high > 0))
                return [];
            const double css = 96 / 72.0, pt = 0.75;
            var place = Matrix.Translate((frame.X + frame.Width / 2) * css, (frame.Y + frame.Height / 2) * css);
            if (frame.Turn != 0)
                place = place.Then(Matrix.Rotate(frame.Turn));
            place = place.Then(Matrix.Scale(frame.Width * css / wide * (frame.Across ? -1 : 1), frame.Height * css / high * (frame.Down ? -1 : 1)))
                .Then(Matrix.Translate(-cut.Left * width - wide / 2, -cut.Top * height - high / 2));
            return [new TransformItem(place, [new ClipItem(cut.Left * width * pt, cut.Top * height * pt, wide * pt, high * pt, items)])];
        }
        finally
        {
            nesting.Leave();
        }
    }

    /// <summary>What is cut off a picture (srcRect), as parts of its size.</summary>
    public static (double Left, double Top, double Right, double Bottom) Cut(XElement picture)
    {
        var cut = picture.Elements().FirstOrDefault(e => e.Name.LocalName == "blipFill")?.Element(A + "srcRect");
        double Side(string name) => SheetSections.Number(cut, name) is { } value && double.IsFinite(value) ? value / 100000 : 0;
        return (Side("l"), Side("t"), Side("r"), Side("b"));
    }
}
