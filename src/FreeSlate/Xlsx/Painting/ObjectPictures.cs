using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>Objects of a sheet as one picture, as Excel gives them to fills and to other programs: a metafile that ends where they do.</summary>
static class ObjectPictures
{
    /// <summary>The file of a picture on a sheet, as it came there; null for other objects and for one that lies in a file of its own.</summary>
    public static byte[]? File(SheetDrawing drawing)
    {
        if (drawing.Kind != DrawingKind.Picture)
            return null;
        if (drawing.Sheet.DrawingPart is not { } part)
            return null;
        var package = drawing.Sheet.Workbook.Package;
        var id = drawing.Markup.Descendants().FirstOrDefault(e => e.Name.LocalName == "blip")?.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed")?.Value;
        return id != null && package.Relationship(part, id) is { External: false } link && package.Exists(link.Target) ? package.ReadBytes(link.Target) : null;
    }

    /// <summary>The picture with its size in points; null where nothing of them is drawn, as in the objects of a chart, which lie on no cells.</summary>
    public static (byte[] Image, double Width, double Height)? Of(Worksheet sheet, IReadOnlyList<SheetDrawing> drawings)
    {
        if (sheet.Canvas != null || drawings.Count == 0)
            return null;
        var device = new ScreenDevice(sheet, 100, 96) { Nesting = new LiveNesting() };
        var ids = drawings.Select(d => d.Number.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToHashSet(StringComparer.Ordinal);
        if (device.Drawings is not { } objects || objects.Anchors.RemoveAll(a => a.Shape.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("id")?.Value is not { } id || !ids.Contains(id)) < 0 || objects.Anchors.Count == 0)
            return null;
        var (cells, flow) = (drawings.Select(d => d.Cells).ToList(), new SheetFlow(false, 0));
        var rows = Track.Lay(cells.Min(c => c.Row), cells.Max(c => c.LastRow), 0, 1 << 20, 0, device.RowHeight, hidden: false);
        var columns = Track.Lay(cells.Min(c => c.Column), cells.Max(c => c.LastColumn), 0, 1 << 20, 0, device.ColumnWidth, hidden: false);
        if (rows.Lines.Length == 0 || columns.Lines.Length == 0)
            return null;
        var items = ScreenPainter.Objects(device, new SvgPaint { FocusPoints = true }, flow, rows, columns, out var keeps);
        var places = ScreenPainter.Placed(device, flow, rows, columns).Select(p => p.Anchor.Turn != 0 ? p.Anchor.Covers(p.Left, p.Top, p.Right, p.Bottom) : (p.Left, p.Top, p.Right, p.Bottom)).ToList();
        if (items.Count == 0 || places.Count == 0)
            return null;
        var (left, top, right, bottom) = (places.Min(p => p.Item1), places.Min(p => p.Item2), places.Max(p => p.Item3), places.Max(p => p.Item4));
        var (width, height) = (Math.Max(1, right - left) * 0.75, Math.Max(1, bottom - top) * 0.75);
        var image = MetafileWriter.Write([new TransformItem(Matrix.Translate(-left, -top), items)], width, height);
        GC.KeepAlive(keeps);
        return (image, width, height);
    }
}
