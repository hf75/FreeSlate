using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

// The shapes drawn in a chart: an arrow to a column, a text box beside a line, a logo.
public sealed partial class Chart
{
    /// <summary>What the shapes in the chart stand on.</summary>
    internal Worksheet Canvas => ChartCanvas.Of(Drawing);

    /// <summary>
    /// The shapes drawn in the chart (Chart.Shapes), in the order they lie: the later over the earlier, all of them over the chart itself. They are objects as those on sheets are, but for their places, which
    /// are counted in points from the chart's corner: they stay within its edges and grow with it, or keep their size (<see cref="SheetDrawing.Placement"/>). The kinds of charts Excel 2016 brought have none.
    /// </summary>
    public IReadOnlyList<SheetDrawing> Shapes => Extended ? [] : Canvas.Drawings;

    /// <summary>Draws a shape in the chart, at a place in points from the chart's corner and in a size given in points.</summary>
    /// <param name="preset">The shape by the name files give it (ECMA-376 Part 1, 20.1.10.56): rect, roundRect, ellipse, rightArrow, star5 and so on.</param>
    /// <exception cref="InvalidOperationException">A chart of one of the kinds Excel 2016 brought, or on a protected sheet.</exception>
    public SheetDrawing AddShape(string preset, double left, double top, double width, double height, string? text = null) => Canvas.AddShape(preset, left, top, width, height, text);

    /// <summary>Puts a text box in the chart, at a place in points from the chart's corner and in a size given in points. As Excel's it has neither a fill nor a line there.</summary>
    /// <exception cref="InvalidOperationException">A chart of one of the kinds Excel 2016 brought, or on a protected sheet.</exception>
    public SheetDrawing AddTextBox(string text, double left, double top, double width, double height) => Canvas.AddTextBox(text, left, top, width, height);

    /// <summary>Draws a straight line in the chart from one place to another, in points from the chart's corner.</summary>
    /// <exception cref="InvalidOperationException">A chart of one of the kinds Excel 2016 brought, or on a protected sheet.</exception>
    public SheetDrawing AddLine(double fromLeft, double fromTop, double toLeft, double toTop) => Canvas.AddLine(fromLeft, fromTop, toLeft, toTop);

    /// <summary>Puts a picture in the chart: the bytes of a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file, at a place in points from the chart's corner.</summary>
    /// <param name="width">The width in points; without it that of the picture, or the one that goes with the height given.</param>
    /// <param name="height">The height in points; without it that of the picture, or the one that goes with the width given.</param>
    /// <exception cref="InvalidOperationException">A chart of one of the kinds Excel 2016 brought, or on a protected sheet.</exception>
    public SheetDrawing AddPicture(byte[] picture, double left, double top, double? width = null, double? height = null) => Canvas.AddPicture(picture, left, top, width, height);

    /// <summary>Makes a group of shapes in the chart, which moves, grows and turns as one, in the place of the uppermost of them.</summary>
    /// <exception cref="InvalidOperationException">Fewer than two shapes, or one of another chart, of a sheet or of another group.</exception>
    public SheetDrawing GroupShapes(params SheetDrawing[] shapes) => Canvas.Group(shapes);
}
