using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Ods;

// Pictures, charts and shapes: those that hang on a cell, measured from its corner, and those of the table itself.
sealed partial class OdsReader
{
    /// <summary>Whether Excel wrote the file (meta:generator).</summary>
    bool ByExcel => byExcel ??= By("MicrosoftOffice");

    /// <summary>Whether this engine wrote it.</summary>
    bool Ours => ours ??= By(OdfOutput.Generator);

    bool? byExcel, ours;

    bool By(string program) =>
        package.TryRead("meta.xml") is { } meta && System.Text.Encoding.UTF8.GetString(meta).Contains("<meta:generator>" + program, StringComparison.Ordinal);

    void Drawings(OdsSheet from, Worksheet sheet)
    {
        DrawingEdits.Geometry? geometry = null;
        var all = new List<(XElement Shape, double Left, double Top, bool Fastened)>();
        foreach (var row in from.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Shapes is not { } shapes)
                    continue;
                geometry ??= new DrawingEdits.Geometry(sheet);
                var (x, y) = geometry.Place((cell.First, 0, row.First, 0));
                foreach (var shape in shapes)
                {
                    var (across, down) = ByExcel || Ours ? default : Hung(sheet, row.First, cell.First, shape);
                    all.Add((shape, x / 12700.0 - across, y / 12700.0 - down, true));
                }
            }
        }
        all.AddRange((from.Shapes?.Elements() ?? []).Select(s => (s, 0.0, 0.0, false)));
        // They stand by their cells in the file, and say themselves which lies over which; those behind the cells lie beneath all others.
        static XElement? Bare(XElement shape) => shape.Name == OdsNs.XDraw + "a" ? shape.Elements().FirstOrDefault() : shape;
        static bool Before(XElement shape) => (string?)Bare(shape)?.Attribute(OdsNs.XTable + "table-background") != "true";
        static int Height(XElement shape) => Bare(shape)?.Attribute(OdsNs.XDraw + "z-index") is { } said
            && int.TryParse(said.Value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var height) ? height : int.MaxValue;
        if (all.Count == 0)
            return;
        // What many shapes say is written once.
        sheet.Measured = geometry ?? new DrawingEdits.Geometry(sheet);
        using (all.Count > 1 ? sheet.Workbook.Parts.Hold(sheet.MadeDrawing()) : null)
        {
            foreach (var (shape, left, top, fastened) in all.OrderBy(s => Before(s.Shape)).ThenBy(s => Height(s.Shape)))
                Draw(sheet, shape, left, top, fastened);
            if (numbers.Count > 0)
                Fasten(sheet);
        }
        (numbering, sheet.Measured) = (null, null);
    }

    /// <summary>
    /// How much nearer to its cell a drawing lies than it says, for hidden columns and rows between them: how far it is away is said as if all cells were shown. One that begins in a
    /// hidden column or row is hidden with it. So LibreOffice does it (measured with 26.8); Excel shows what reaches out of hidden cells.
    /// </summary>
    (double Across, double Down) Hung(Worksheet sheet, int row, int column, XElement shape)
    {
        var own = shape.Name == OdsNs.XDraw + "a" && shape.Elements().FirstOrDefault() is { } led ? led : shape;
        var (x, y) = Beginning(own);
        var across = Passed(column, Grid.Columns - 1, x, c => onPaper.WidthOf(sheet, c, sheet.OwnPixels(c)), sheet.IsColumnHidden);
        var down = Passed(row, Grid.Rows - 1, y, r => onPaper.HeightOf(sheet, r, sheet.Cells.Row(r) is { } line && !double.IsNaN(line.Height) ? line.Height : sheet.StandardHeight), sheet.IsRowHidden);
        // Of one that is turned only the place counts where its outline begins, of any other its own cell as well.
        if (across.Hidden || down.Hidden || own.Attribute(OdsNs.XDraw + "transform") == null && (sheet.IsRowHidden(row) || sheet.IsColumnHidden(column)))
            own.SetAttributeValue(OdfNs.DrawOoo + "display", "none");
        return (across.Unseen, down.Unseen);

        // Whether the cell is hidden that a place lies in, so far from the beginning of another one, and how much of hidden ones lies between them.
        static (bool Hidden, double Unseen) Passed(int at, int last, double into, Func<int, double> size, Func<int, bool> hidden)
        {
            var unseen = 0.0;
            // The very end of a cell is the beginning of the next one.
            for (; at < last && size(at) is var whole && into > whole - 0.02; at++)
                (into, unseen) = (into - whole, unseen + (hidden(at) ? whole : 0));
            while (at > 0 && into < -0.02)
            {
                var whole = size(--at);
                (into, unseen) = (into + whole, unseen - (hidden(at) ? whole : 0));
            }
            return (hidden(at), unseen);
        }
    }

    /// <summary>The first corner of a drawing's outline, seen from its cell's.</summary>
    static (double X, double Y) Beginning(XElement shape)
    {
        double? Said(string name) => OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + name));
        if (shape.Name == OdsNs.XDraw + "g")
        {
            var parts = shape.Elements().Where(e => e.Name == OdsNs.XDraw + "g" || e.Attribute(OdfNs.Svg + "width") != null || e.Attribute(OdfNs.Svg + "x1") != null).Select(Beginning).ToList();
            return parts.Count > 0 ? (parts.Min(p => p.X), parts.Min(p => p.Y)) : default;
        }
        if (Said("x1") is { } x1)
            return (Math.Min(x1, Said("x2") ?? x1), Math.Min(Said("y1") ?? 0, Said("y2") ?? 0));
        var (x, y, width, height) = (Said("x") ?? 0, Said("y") ?? 0, Said("width") ?? 0, Said("height") ?? 0);
        if ((string?)shape.Attribute(OdsNs.XDraw + "transform") is not { } turned)
            return (x, y);
        var turn = OdfMatrix.Parse(turned);
        (double X, double Y)[] corners = [turn.Apply(x, y), turn.Apply(x + width, y), turn.Apply(x, y + height), turn.Apply(x + width, y + height)];
        return (corners.Min(c => c.X), corners.Min(c => c.Y));
    }

    void Draw(Worksheet sheet, XElement element, double left, double top, bool fastened) => Try(() =>
    {
        var kind = element.Name.Namespace == OdsNs.XDraw || element.Name.Namespace == OdfNs.Dr3d ? element.Name.LocalName : "";
        switch (kind)
        {
            // A chart shows the sheet's cells, and can do so in no group: what is in one with it stands by itself.
            case "g" or "a" when element.Descendants(OdsNs.XDraw + "object").Any(Charted):
                foreach (var part in element.Elements())
                    Draw(sheet, part, left, top, fastened);
                break;
            case "control" when Controlled(sheet, element, left, top, fastened):
                numbering = null;
                break;
            default:
                Shaped(sheet, element, left, top, fastened);
                break;
        }
    });

    /// <summary>What becomes of an object when its cells move or grow: one that says where it ends does so with them.</summary>
    static DrawingPlacement Placement(XElement element, bool fastened) =>
        !fastened ? DrawingPlacement.Fixed : element.Attribute(OdsNs.XTable + "end-cell-address") != null ? DrawingPlacement.MoveAndSize : DrawingPlacement.Move;

    /// <summary>Whether an object is a chart.</summary>
    bool Charted(XElement held)
    {
        var folder = ((string?)held.Attribute(OdsNs.XLinkNs + "href") ?? "").TrimEnd('/');
        if (folder.StartsWith("./", StringComparison.Ordinal))
            folder = folder[2..];
        return folder.Length > 0 && package.TryRead(folder + "/content.xml") is { Length: > 0 } bytes
            && OdfPackage.Xml(bytes).Root?.Element(OdsNs.XOffice + "body")?.Element(OdsNs.XOffice + "chart")?.Element(OdfNs.Chart + "chart") != null;
    }
}
