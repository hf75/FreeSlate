using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Printing;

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

    /// <summary>Whether the page the pictures are on prints in black and white, and their cells with it.</summary>
    public bool BlackAndWhite { get; init; }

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
/// letters are stretched with the rest; the marks of notes and the buttons of filters are in it. On paper it shows the cells
/// as they print themselves, with the gridlines and headings the range's sheet prints. The file keeps the picture Excel
/// painted last (an EMF), which it shows until a cell changes; here the cells are painted at once.
/// </summary>
static class LivePictures
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";

    /// <summary>A range that takes more pixels than this shows the picture the file keeps: whole columns, which nobody could make out.</summary>
    public const int Largest = 20000;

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
    /// <param name="paper">Whether the picture prints.</param>
    public static List<SceneItem>? Draw(Worksheet home, string reference, ObjectFrame frame, (double Left, double Top, double Right, double Bottom) cut, SvgPaint paint, LiveNesting? within, List<object> keeps, bool paper)
    {
        if (Cells(home, reference, paint, within, keeps, paper) is not var (items, width, height))
            return null;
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

    /// <summary>The picture of cells a file keeps for programs that do not draw them, a metafile; null where they cannot be found or are none that are shown.</summary>
    public static byte[]? Image(Worksheet home, string reference, LiveNesting? within = null, bool paper = false)
    {
        var keeps = new List<object>();
        if (Cells(home, reference, new SvgPaint { CenteredCircles = paper, FocusPoints = paper }, within, keeps, paper) is not var (items, width, height) || width < 1 || height < 1)
            return null;
        var image = MetafileWriter.Write(items, width * 0.75, height * 0.75);
        GC.KeepAlive(keeps);
        return image;
    }

    /// <summary>
    /// A picture of cells to be drawn as any other picture, for one that has more of a look than a fill and a line: an
    /// outline that is no rectangle, a shadow (that of its letters and lines, where it has no fill), a recolored image. It
    /// names the metafile of its cells itself. Null for a plain one, and where its cells cannot be drawn.
    /// </summary>
    public static XElement? Dressed(Worksheet home, XElement picture, string reference, LiveNesting? within, bool paper)
    {
        var look = picture.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr");
        var plain = look == null || !look.Elements(A + "custGeom").Any() && (string?)look.Element(A + "prstGeom")?.Attribute("prst") is null or "rect"
            && !look.Elements().Any(e => e.Name.LocalName is "effectLst" or "effectDag" && e.HasElements || e.Name.LocalName is "scene3d" or "sp3d");
        var blip = picture.Elements().FirstOrDefault(e => e.Name.LocalName == "blipFill")?.Element(A + "blip");
        if (blip == null || plain && blip.Elements().All(e => e.Name.LocalName == "extLst") || Image(home, reference, within, paper) is not { } image)
            return null;
        var dressed = new XElement(picture);
        blip = dressed.Elements().First(e => e.Name.LocalName == "blipFill").Element(A + "blip")!;
        blip.Attributes().Remove();
        blip.Elements(A + "extLst").Remove();
        blip.SetAttributeValue((XNamespace)RangeEditor.RelationshipsNamespace + "embed", "data:image/x-emf;base64," + Convert.ToBase64String(image));
        return dressed;
    }

    /// <summary>
    /// The cells a picture shows as their window does, with the size they take there in pixels, the lines before the first of
    /// them included; or as they print.
    /// </summary>
    static (List<SceneItem> Items, double Width, double Height)? Cells(Worksheet home, string reference, SvgPaint paint, LiveNesting? within, List<object> keeps, bool paper)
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
                return ([], 0, 0);
            if (paper)
            {
                var printed = PagePainter.Picture(SheetPrint.ForPicture(sheet, nesting), paint, rows.Lines, columns.Lines, out var kept);
                if (kept != null)
                    keeps.Add(kept);
                // In the pixels of a window, which the frame counts in.
                return (printed.Items, printed.Width * Paper.Point / 0.75, printed.Height * Paper.Point / 0.75);
            }
            var colors = new SheetWindowColors();
            var flow = new SheetFlow(sheet.View.RightToLeft, columns.At[^1]);
            var (corners, buttons) = WindowPainter.CellMarks(device, colors, flow, rows, columns);
            var items = ScreenPainter.Paint(device, paint, colors, flow, rows.Lines, columns.Lines, 1, 1, sheet.View.GridLines, corners, out var cells);
            items.AddRange(buttons);
            items.AddRange(ScreenPainter.Objects(device, paint, flow, rows, columns, out var objects));
            foreach (var one in (object?[])[cells, objects])
            {
                if (one != null)
                    keeps.Add(one);
            }
            return (items, columns.At[^1], rows.At[^1]);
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
