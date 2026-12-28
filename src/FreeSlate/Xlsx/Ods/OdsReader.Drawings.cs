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
                all.AddRange(shapes.Select(s => (s, x / 12700.0, y / 12700.0, true)));
            }
        }
        all.AddRange((from.Shapes?.Elements() ?? []).Select(s => (s, 0.0, 0.0, false)));
        // They stand by their cells in the file, and say themselves which lies over which.
        static int Height(XElement shape) => (shape.Name == OdsNs.XDraw + "a" ? shape.Elements().FirstOrDefault() : shape)?.Attribute(OdsNs.XDraw + "z-index") is { } said
            && int.TryParse(said.Value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var height) ? height : int.MaxValue;
        if (all.Count == 0)
            return;
        // What many shapes say is written once.
        sheet.Measured = geometry ?? new DrawingEdits.Geometry(sheet);
        using (all.Count > 1 ? sheet.Workbook.Parts.Hold(sheet.MadeDrawing()) : null)
        {
            foreach (var (shape, left, top, fastened) in all.OrderBy(s => Height(s.Shape)))
                Draw(sheet, shape, left, top, fastened);
            if (numbers.Count > 0)
                Fasten(sheet);
        }
        (numbering, sheet.Measured) = (null, null);
    }

    void Draw(Worksheet sheet, XElement element, double left, double top, bool fastened) => Try(() =>
    {
        var kind = element.Name.Namespace == OdsNs.XDraw || element.Name.Namespace == OdfNs.Dr3d ? element.Name.LocalName : "";
        switch (kind)
        {
            // A chart shows the sheet's cells, and can do so in no group: what is in one with it stands by itself.
            case "g" or "a" when element.Descendants(OdsNs.XDraw + "object").Any(o => Charted(o) != null):
                foreach (var part in element.Elements())
                    Draw(sheet, part, left, top, fastened);
                break;
            case "frame" when Chart(sheet, element, left, top) is { } chart:
                numbering = null;
                Made(chart, element);
                if ((string?)element.Attribute(OdsNs.XDraw + "name") is { Length: > 0 } name)
                    chart.Name = name;
                if ((element.Element(OdsNs.XSvg + "desc")?.Value ?? element.Element(OdsNs.XSvg + "title")?.Value) is { Length: > 0 } words)
                    chart.Description = words;
                chart.Placement = Placement(element, fastened);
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

    /// <summary>The content of an object that is a chart, and its styles; null for another one.</summary>
    (XElement Content, byte[]? Styles)? Charted(XElement held)
    {
        var folder = ((string?)held.Attribute(OdsNs.XLinkNs + "href") ?? "").TrimEnd('/');
        if (folder.StartsWith("./", StringComparison.Ordinal))
            folder = folder[2..];
        return folder.Length > 0 && package.TryRead(folder + "/content.xml") is { Length: > 0 } bytes && OdfPackage.Xml(bytes).Root is { } content && OdsChartReader.Of(content) != null
            ? (content, package.TryRead(folder + "/styles.xml")) : null;
    }

    SheetDrawing? Chart(Worksheet sheet, XElement frame, double left, double top)
    {
        double Length(string name) => OdsUnits.Points((string?)frame.Attribute(OdsNs.XSvg + name)) ?? 0;
        foreach (var held in frame.Elements(OdsNs.XDraw + "object"))
        {
            if (Charted(held) is var (content, looks)
                && OdsChartReader.Add(sheet, content, looks, (Math.Max(0, left + Length("x")), Math.Max(0, top + Length("y")), Length("width"), Length("height")), renamed, ByExcel) is { } chart)
                return chart.Drawing;
        }
        return null;
    }
}
