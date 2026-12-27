using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

// Pictures, charts and shapes, each in the cell it begins in.
sealed partial class OdsWriter
{
    readonly Markup graphics = Markup.Piece();
    readonly Dictionary<string, string> graphicStyles = new(StringComparer.Ordinal);
    int drawings, objects;

    /// <summary>Drawings that hang on no cell, and those of a sheet without cells: measured from the sheet's corner.</summary>
    void Overlay(Worksheet sheet, IEnumerable<SheetDrawing> loose)
    {
        var begun = false;
        foreach (var drawing in loose)
        {
            if (!begun)
                body.Start("table:shapes");
            begun = true;
            Draw(body, sheet, drawing);
        }
        if (begun)
            body.End();
    }

    void Draw(Markup output, Worksheet sheet, SheetDrawing drawing)
    {
        if (drawing.Kind is DrawingKind.Group or DrawingKind.Other or DrawingKind.Control or DrawingKind.ActiveX or DrawingKind.Embedded or DrawingKind.Slicer or DrawingKind.Timeline)
            return;
        var (left, top) = (drawing.Left, drawing.Top);
        double? endX = null, endY = null;
        string? end = null;
        if (drawing.From is { } from)
        {
            (left, top) = (from.Left, from.Top);
            if (drawing.To is { } to && drawing.Placement == DrawingPlacement.MoveAndSize)
                (end, endX, endY) = (OdsFormulaWriter.Address(sheet, new RangeRef(to.Row, to.Column, to.Row, to.Column)), to.Left, to.Top);
        }
        void Place(string element, string style)
        {
            output.Start(element).Attr("draw:z-index", drawings++).Attr("draw:style-name", style).Attr("draw:name", Clean(drawing.Name));
            if (end != null)
                output.Attr("table:end-cell-address", end).Attr("table:end-x", Points(endX!.Value)).Attr("table:end-y", Points(endY!.Value));
        }
        void Box()
        {
            var (width, height, turned) = (drawing.Width, drawing.Height, drawing.Rotation);
            if (turned == 0)
            {
                output.Attr("svg:x", Points(left)).Attr("svg:y", Points(top)).Attr("svg:width", Points(width)).Attr("svg:height", Points(height));
                return;
            }
            // Turned about the corner (the file turns against the clock) and then moved so that the middle stays where it is.
            // An object lying more across than along is fastened by the box it stands in then.
            var aside = drawing.From != null && turned % 180 is >= 45 and < 135 ? (width - height) / 2 : 0;
            var angle = -turned * Math.PI / 180;
            var (x, y) = (width / 2 * Math.Cos(angle) + height / 2 * Math.Sin(angle), height / 2 * Math.Cos(angle) - width / 2 * Math.Sin(angle));
            output.Attr("svg:width", Points(width)).Attr("svg:height", Points(height)).Attr("draw:transform",
                $"rotate({angle.ToString("0.######", CultureInfo.InvariantCulture)}) translate({Points(left - aside + width / 2 - x)} {Points(top + aside + height / 2 - y)})");
        }
        void Described()
        {
            if (drawing.Description is { Length: > 0 } words)
                output.Start("svg:desc").Text(Clean(words)).End();
        }
        switch (drawing.Kind)
        {
            // Of what only another program can draw the picture that is kept of it goes along.
            case DrawingKind.Picture or DrawingKind.Embedded or DrawingKind.ActiveX or DrawingKind.Ink or DrawingKind.Model3D:
                {
                    if (drawing.Picture is not { Length: > 8 } bytes)
                        return;
                    var (type, extension) = Image(bytes);
                    if (!pictures.TryGetValue(bytes, out var path))
                    {
                        pictures[bytes] = path = "Pictures/image" + (pictures.Count + 1).ToString(CultureInfo.InvariantCulture) + extension;
                        files.Add((path, bytes, type));
                    }
                    var crop = drawing.Crop;
                    var clip = "";
                    if (crop != default)
                    {
                        // What is cut off at each side, of the picture in its own size.
                        var size = Worksheet.PictureSize(bytes);
                        static string Cut(double share, double points) => Points(share * points);
                        clip = $" fo:clip=\"rect({Cut(crop.Top, size.Height)}, {Cut(crop.Right, size.Width)}, {Cut(crop.Bottom, size.Height)}, {Cut(crop.Left, size.Width)})\"";
                    }
                    Place("draw:frame", GraphicStyle((drawing.HasLook ? Stroke(drawing.Look) : " draw:stroke=\"none\"") + " draw:fill=\"none\"" + clip));
                    Box();
                    output.Start("draw:image").Attr("xlink:href", path).Attr("xlink:type", "simple").Attr("xlink:show", "embed").Attr("xlink:actuate", "onLoad").Attr("draw:mime-type", type).End();
                    Described();
                    output.End();
                    break;
                }
            case DrawingKind.Chart when drawing.Chart is { } chart:
                {
                    var number = (++objects).ToString(CultureInfo.InvariantCulture);
                    if (OdsChartWriter.Write(book, chart, drawing.Width, drawing.Height) is not var (content, named))
                        return;
                    var folder = "Object " + number;
                    files.Add((folder + "/", [], "application/vnd.oasis.opendocument.chart"));
                    files.Add((folder + "/content.xml", content, "text/xml"));
                    files.Add((folder + "/styles.xml", named, "text/xml"));
                    Place("draw:frame", GraphicStyle(" draw:stroke=\"none\" draw:fill=\"none\""));
                    Box();
                    output.Start("draw:object").Attr("xlink:href", "./" + folder).Attr("xlink:type", "simple").Attr("xlink:show", "embed").Attr("xlink:actuate", "onLoad").End();
                    Described();
                    output.End();
                    break;
                }
            case DrawingKind.Connector:
                {
                    var (x1, x2) = drawing.Flipped.Across ? (left + drawing.Width, left) : (left, left + drawing.Width);
                    var (y1, y2) = drawing.Flipped.Down ? (top + drawing.Height, top) : (top, top + drawing.Height);
                    Place("draw:line", GraphicStyle(Stroke(drawing.Look)));
                    output.Attr("svg:x1", Points(x1)).Attr("svg:y1", Points(y1)).Attr("svg:x2", Points(x2)).Attr("svg:y2", Points(y2));
                    Described();
                    output.End();
                    break;
                }
            case DrawingKind.Shape:
                {
                    var look = drawing.Look;
                    var fill = look.Filled && look.Fill is { } color && book.Styles.Resolve(color) is { } rgb ? $" draw:fill=\"solid\" draw:fill-color=\"{Hex(rgb)}\"" : " draw:fill=\"none\"";
                    var paragraphs = drawing.Paragraphs();
                    var style = GraphicStyle(Stroke(look) + fill + $" draw:textarea-horizontal-align=\"justify\" draw:textarea-vertical-align=\"{drawing.TextAnchor}\" draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\"");
                    Place("draw:custom-shape", style);
                    Box();
                    foreach (var (text, align, font) in paragraphs)
                    {
                        output.Start("text:p").Attr("text:style-name", ParagraphStyle(align));
                        if (text.Length > 0)
                        {
                            output.Start("text:span").Attr("text:style-name", styles.TextStyle(styles.Properties(font)));
                            Characters(output, text);
                            output.End();
                        }
                        output.End();
                    }
                    Geometry(output, drawing);
                    output.End();
                    break;
                }
        }
    }

    readonly Dictionary<byte[], string> pictures = new(ReferenceEqualityComparer.Instance);

    static (string Type, string Extension) Image(byte[] bytes) => bytes switch
    {
        [0x89, (byte)'P', (byte)'N', (byte)'G', ..] => ("image/png", ".png"),
        [0xFF, 0xD8, ..] => ("image/jpeg", ".jpg"),
        [(byte)'G', (byte)'I', (byte)'F', ..] => ("image/gif", ".gif"),
        [(byte)'B', (byte)'M', ..] => ("image/bmp", ".bmp"),
        [(byte)'I', (byte)'I', 0x2A, ..] or [(byte)'M', (byte)'M', ..] => ("image/tiff", ".tif"),
        [0x01, 0x00, 0x00, 0x00, ..] => ("image/x-emf", ".emf"),
        [0xD7, 0xCD, ..] => ("image/x-wmf", ".wmf"),
        _ => ("image/svg+xml", ".svg"),
    };

    string Stroke(ShapeLook look) => look.Lined && look.LineColor is { } color && book.Styles.Resolve(color) is { } rgb
        ? $" draw:stroke=\"{(look.LineDash == LineDash.Solid ? "solid" : "dash")}\" svg:stroke-color=\"{Hex(rgb)}\" svg:stroke-width=\"{Points(look.LineWidth)}\"" : " draw:stroke=\"none\"";

    string GraphicStyle(string attributes)
    {
        if (!graphicStyles.TryGetValue(attributes, out var name))
        {
            graphicStyles[attributes] = name = "gr" + (graphicStyles.Count + 1).ToString(CultureInfo.InvariantCulture);
            graphics.Start("style:style").Attr("style:name", name).Attr("style:family", "graphic").Raw("<style:graphic-properties" + attributes + "/>").End();
        }
        return name;
    }

    string ParagraphStyle(string align)
    {
        var key = "P:" + align;
        if (!graphicStyles.TryGetValue(key, out var name))
        {
            graphicStyles[key] = name = "P" + (graphicStyles.Count + 1).ToString(CultureInfo.InvariantCulture);
            graphics.Start("style:style").Attr("style:name", name).Attr("style:family", "paragraph").Start("style:paragraph-properties").Attr("fo:text-align", align).End().End();
        }
        return name;
    }

    /// <summary>A shape's outline worked out for its size, in OpenDocument's words for a path: M, L, C and Z as in SVG, N after each part.</summary>
    static void Geometry(Markup output, SheetDrawing drawing)
    {
        const double Emu = 12700;
        var (width, height) = (Math.Max(1, drawing.Width * Emu), Math.Max(1, drawing.Height * Emu));
        var preset = drawing.Geometry?.Name.LocalName == "prstGeom" ? (string?)drawing.Geometry.Attribute("prst") ?? "rect" : null;
        var definition = preset != null ? PresetGeometries.Get(preset) : drawing.Geometry is { } own ? GeometryDefinition.Parse(own) : null;
        definition ??= PresetGeometries.Get("rect")!;
        var adjustments = drawing.Geometry?.Elements().FirstOrDefault(e => e.Name.LocalName == "avLst")?.Elements()
            .Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "")).ToList();
        var shape = GeometryEvaluator.Evaluate(definition, width, height, preset != null ? adjustments : null);
        var path = new StringBuilder();
        // The outline comes in pixels: hundredths of one are fine enough.
        static string Unit(double value) => Math.Round(value * 100).ToString(CultureInfo.InvariantCulture);
        void Add(char command, params ReadOnlySpan<double> values)
        {
            path.Append(command);
            foreach (var value in values)
                path.Append(' ').Append(Unit(value));
            path.Append(' ');
        }
        foreach (var part in shape.Paths)
        {
            var at = (X: 0.0, Y: 0.0);
            foreach (var segment in part.Segments)
            {
                if (segment is { Command: 'A', Values: var v })
                {
                    foreach (var (c1, c2, to) in Arc(at, v[0], v[1], v[3] != 0, v[4] != 0, (v[5], v[6])))
                        Add('C', c1.X, c1.Y, c2.X, c2.Y, to.X, to.Y);
                }
                else
                    Add(segment.Command, segment.Values);
                at = segment.End ?? at;
            }
            if (part.Fill == "none")
                path.Append("F ");
            if (!part.Stroke)
                path.Append("S ");
            path.Append("N ");
        }
        output.Start("draw:enhanced-geometry").Attr("svg:viewBox", $"0 0 {Unit(width / 9525)} {Unit(height / 9525)}").Attr("draw:type", preset switch { "rect" => "rectangle", "ellipse" => "ellipse", _ => "non-primitive" })
            .Attr("draw:text-areas", $"{Unit(shape.TextLeft)} {Unit(shape.TextTop)} {Unit(shape.TextRight)} {Unit(shape.TextBottom)}").Attr("draw:enhanced-path", path.ToString().TrimEnd());
        if (drawing.Flipped.Across)
            output.Attr("draw:mirror-horizontal", "true");
        if (drawing.Flipped.Down)
            output.Attr("draw:mirror-vertical", "true");
        output.End();
    }

    /// <summary>An arc given by its end as SVG gives it (its ellipse not turned) as Bézier curves.</summary>
    static IEnumerable<((double X, double Y) C1, (double X, double Y) C2, (double X, double Y) P)> Arc((double X, double Y) from, double rx, double ry, bool large, bool sweep, (double X, double Y) to)
    {
        var (x, y) = ((from.X - to.X) / 2, (from.Y - to.Y) / 2);
        if (rx <= 0 || ry <= 0 || x == 0 && y == 0)
            return [(from, to, to)];
        var reach = x * x / (rx * rx) + y * y / (ry * ry);
        if (reach > 1)
            (rx, ry) = (rx * Math.Sqrt(reach), ry * Math.Sqrt(reach));
        var over = rx * rx * y * y + ry * ry * x * x;
        var away = Math.Sqrt(Math.Max(0, (rx * rx * ry * ry - over) / over)) * (large == sweep ? -1 : 1);
        var (cx, cy) = (away * rx * y / ry, -away * ry * x / rx);
        var (start, end) = (Math.Atan2((y - cy) / ry, (x - cx) / rx), Math.Atan2((-y - cy) / ry, (-x - cx) / rx));
        var swept = end - start;
        if (sweep && swept < 0)
            swept += 2 * Math.PI;
        else if (!sweep && swept > 0)
            swept -= 2 * Math.PI;
        return Metafiles.PathBuilder.ArcBeziers(cx + (from.X + to.X) / 2, cy + (from.Y + to.Y) / 2, rx, ry, start, swept);
    }
}
