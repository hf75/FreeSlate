using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// Pictures, charts and shapes: those that hang on a cell, measured from its corner, and those of the table itself.
sealed partial class OdsReader
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>Whether Excel wrote the file (meta:generator).</summary>
    bool ByExcel => byExcel ??= package.TryRead("meta.xml") is { } meta && System.Text.Encoding.UTF8.GetString(meta).Contains("<meta:generator>MicrosoftOffice", StringComparison.Ordinal);

    bool? byExcel;

    void Drawings(OdsSheet from, Worksheet sheet)
    {
        DrawingEdits.Geometry? geometry = null;
        foreach (var row in from.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Shapes is not { } shapes)
                    continue;
                geometry ??= new DrawingEdits.Geometry(sheet);
                var (x, y) = geometry.Place((cell.First, 0, row.First, 0));
                foreach (var shape in shapes)
                    Draw(sheet, shape, x / 12700.0, y / 12700.0, true);
            }
        }
        foreach (var shape in from.Shapes?.Elements() ?? [])
            Draw(sheet, shape, 0, 0, false);
    }

    void Draw(Worksheet sheet, XElement element, double left, double top, bool fastened) => Try(() =>
    {
        if (element.Name.Namespace != OdsNs.XDraw)
            return;
        double Length(string name) => OdsUnits.Points((string?)element.Attribute(OdsNs.XSvg + name)) ?? 0;
        var (x, y, width, height) = (Length("x"), Length("y"), Length("width"), Length("height"));
        var turned = 0.0;
        if ((string?)element.Attribute(OdsNs.XDraw + "transform") is { } transform)
            (x, y, turned) = Transformed(transform, width, height);
        // The box of a turned object may begin beside the sheet where what it shows does not.
        var (across, down) = (left + x, top + y);
        (x, y) = (Math.Max(0, across), Math.Max(0, down));
        SheetDrawing? made = null;
        switch (element.Name.LocalName)
        {
            case "g" or "a":
                foreach (var part in element.Elements())
                    Draw(sheet, part, left, top, fastened);
                return;
            case "frame":
                made = Frame(sheet, element, x, y, width, height);
                break;
            case "line" or "connector":
                made = sheet.AddLine(Math.Max(0, left + Length("x1")), Math.Max(0, top + Length("y1")), Math.Max(0, left + Length("x2")), Math.Max(0, top + Length("y2")));
                Look(made, element);
                break;
            case "custom-shape" or "rect" or "ellipse" or "circle":
                made = Shape(sheet, element, x, y, width, height);
                break;
        }
        if (made == null)
            return;
        if ((string?)element.Attribute(OdsNs.XDraw + "name") is { Length: > 0 } name)
            made.Name = name;
        if ((element.Element(OdsNs.XSvg + "desc")?.Value ?? element.Element(OdsNs.XSvg + "title")?.Value) is { Length: > 0 } words)
            made.Description = words;
        if (turned != 0 && made.Kind is DrawingKind.Picture or DrawingKind.Shape)
            made.Turn(across, down, turned);
        made.Placement = !fastened ? DrawingPlacement.Fixed : element.Attribute(OdsNs.XTable + "end-cell-address") != null ? DrawingPlacement.MoveAndSize : DrawingPlacement.Move;
    });

    /// <summary>The place of a turned object ("rotate (0.78) translate (2cm 3cm)"): its corner before it is turned, and by how many degrees clockwise.</summary>
    static (double X, double Y, double Degrees) Transformed(string transform, double width, double height)
    {
        // The object's middle, moved and turned step by step.
        var (x, y, angle) = (width / 2, height / 2, 0.0);
        foreach (var step in transform.Split(')', StringSplitOptions.RemoveEmptyEntries))
        {
            var open = step.IndexOf('(');
            if (open < 0)
                continue;
            var values = step[(open + 1)..].Split([' ', ','], StringSplitOptions.RemoveEmptyEntries);
            switch (step[..open].Trim())
            {
                case "rotate" when values.Length > 0 && double.TryParse(values[0], NumberStyles.Float, CultureInfo.InvariantCulture, out var radians):
                    angle += radians;
                    (x, y) = (x * Math.Cos(radians) + y * Math.Sin(radians), y * Math.Cos(radians) - x * Math.Sin(radians));
                    break;
                case "translate" when values.Length > 0:
                    x += OdsUnits.Points(values[0]) ?? 0;
                    y += values.Length > 1 ? OdsUnits.Points(values[1]) ?? 0 : 0;
                    break;
            }
        }
        // The file turns against the clock, a sheet with it.
        var degrees = Math.Round(-angle * 180 / Math.PI, 2) % 360;
        return (x - width / 2, y - height / 2, degrees < 0 ? degrees + 360 : degrees);
    }

    /// <summary>What a frame holds: a chart, else a picture, else a text.</summary>
    SheetDrawing? Frame(Worksheet sheet, XElement frame, double x, double y, double width, double height)
    {
        foreach (var held in frame.Elements(OdsNs.XDraw + "object"))
        {
            var folder = ((string?)held.Attribute(OdsNs.XLinkNs + "href") ?? "").TrimEnd('/');
            if (folder.StartsWith("./", StringComparison.Ordinal))
                folder = folder[2..];
            if (folder.Length > 0 && package.TryRead(folder + "/content.xml") is { } content && OdsChartReader.Add(sheet, content, package.TryRead(folder + "/styles.xml"), (x, y, width, height), renamed, ByExcel) is { } chart)
                return chart.Drawing;
        }
        foreach (var held in frame.Elements(OdsNs.XDraw + "image"))
        {
            var path = (string?)held.Attribute(OdsNs.XLinkNs + "href");
            var bytes = held.Element(OdsNs.XOffice + "binary-data") is { } data ? System.Convert.FromBase64String(data.Value.Trim())
                : path is { Length: > 0 } && !path.Contains("://", StringComparison.Ordinal) ? package.TryRead(path.StartsWith("./", StringComparison.Ordinal) ? path[2..] : path) : null;
            if (bytes == null || DrawingMarkup.PictureType(bytes) == null)
                continue;
            var picture = width > 0 && height > 0 ? sheet.AddPicture(bytes, x, y, width, height) : sheet.AddPicture(bytes, x, y);
            var style = Graphic(frame);
            if (style.GetValueOrDefault("fo:clip") is { } clip && clip.StartsWith("rect", StringComparison.Ordinal))
            {
                var cut = clip[(clip.IndexOf('(') + 1)..].TrimEnd(')').Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(v => OdsUnits.Points(v) ?? 0).ToList();
                var size = Worksheet.PictureSize(bytes);
                if (cut.Count == 4 && cut.Exists(c => c != 0))
                {
                    picture.Crop = (cut[3] / size.Width, cut[0] / size.Height, cut[1] / size.Width, cut[2] / size.Height);
                    // The frame is what shows of the picture.
                    if (width > 0 && height > 0)
                        picture.Place(x, y, width, height);
                }
            }
            if (style.GetValueOrDefault("draw:stroke") is "solid" or "dash")
                Lined(picture.Look, style);
            return picture;
        }
        if (frame.Element(OdsNs.XDraw + "text-box") is { } box)
        {
            var made = sheet.AddTextBox("", x, y, Math.Max(width, 1), Math.Max(height, 1));
            Look(made, frame);
            Written(made, box, Graphic(frame));
            return made;
        }
        return null;
    }

    SheetDrawing Shape(Worksheet sheet, XElement element, double x, double y, double width, double height)
    {
        var geometry = element.Element(OdsNs.XDraw + "enhanced-geometry");
        var type = element.Name.LocalName is "ellipse" or "circle" ? "ellipse" : (string?)geometry?.Attribute(OdsNs.XDraw + "type") ?? "rectangle";
        var preset = type.StartsWith("ooxml-", StringComparison.Ordinal) && PresetGeometries.Get(type[6..]) != null ? type[6..] : Presets.GetValueOrDefault(type);
        var made = sheet.AddShape(preset ?? "rect", x, y, Math.Max(width, 1), Math.Max(height, 1));
        if (preset == null && geometry != null && Outline(geometry) is { } outline)
            made.Edit(shape => shape.Descendants(A + "prstGeom").First().ReplaceWith(outline));
        var (across, down) = ((string?)geometry?.Attribute(OdsNs.XDraw + "mirror-horizontal") == "true", (string?)geometry?.Attribute(OdsNs.XDraw + "mirror-vertical") == "true");
        if (across || down)
        {
            made.Edit(shape =>
            {
                var transform = shape.Descendants(A + "xfrm").First();
                transform.SetAttributeValue("flipH", across ? "1" : null);
                transform.SetAttributeValue("flipV", down ? "1" : null);
            });
        }
        Look(made, element);
        Written(made, element, Graphic(element));
        return made;
    }

    /// <summary>The outline of a shape with a path of its own (lines and curves with their places in numbers, as the engine writes them); null for one of formulas.</summary>
    static XElement? Outline(XElement geometry)
    {
        var box = ((string?)geometry.Attribute(OdsNs.XSvg + "viewBox") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries);
        var words = ((string?)geometry.Attribute(OdsNs.XDraw + "enhanced-path") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries);
        if (box.Length != 4 || words.Length is 0 or > 100_000 || !Array.TrueForAll(box, w => double.TryParse(w, NumberStyles.Float, CultureInfo.InvariantCulture, out _)))
            return null;
        var sides = Array.ConvertAll(box, w => double.Parse(w, NumberStyles.Float, CultureInfo.InvariantCulture));
        if (sides[2] <= 0 || sides[3] <= 0)
            return null;
        var paths = new XElement(A + "pathLst");
        XElement Begin()
        {
            var path = new XElement(A + "path", new XAttribute("w", (long)sides[2]), new XAttribute("h", (long)sides[3]));
            paths.Add(path);
            return path;
        }
        var current = Begin();
        var command = "";
        for (var i = 0; i < words.Length;)
        {
            if (char.IsLetter(words[i][0]))
                command = words[i++];
            var (name, points) = command switch { "M" => ("moveTo", 1), "L" => ("lnTo", 1), "C" => ("cubicBezTo", 3), "Q" => ("quadBezTo", 2), "Z" => ("close", 0), "N" or "F" or "S" => ("", 0), _ => (null, 0) };
            if (name == null)
                return null;
            if (command == "F")
                current.SetAttributeValue("fill", "none");
            else if (command == "S")
                current.SetAttributeValue("stroke", "0");
            else if (command == "N")
            {
                if (i < words.Length)
                    current = Begin();
            }
            else
            {
                var step = new XElement(A + name);
                for (var p = 0; p < points; p++, i += 2)
                {
                    if (i + 1 >= words.Length || !double.TryParse(words[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var px) || !double.TryParse(words[i + 1], NumberStyles.Float, CultureInfo.InvariantCulture, out var py))
                        return null;
                    step.Add(new XElement(A + "pt", new XAttribute("x", (long)Math.Round(px - sides[0])), new XAttribute("y", (long)Math.Round(py - sides[1]))));
                }
                current.Add(step);
                // More places after the first of a figure go on with lines.
                if (command == "M")
                    command = "L";
            }
            if (points == 0 && i < words.Length && !char.IsLetter(words[i][0]))
                return null;
        }
        if (paths.Elements().All(p => !p.HasElements))
            return null;
        return new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
            new XElement(A + "rect", new XAttribute("l", "0"), new XAttribute("t", "0"), new XAttribute("r", "r"), new XAttribute("b", "b")), paths);
    }

    Dictionary<string, string> Graphic(XElement element) => styles.Resolved(styles.Find((string?)element.Attribute(OdsNs.XDraw + "style-name"), "graphic") ?? styles.Default("graphic"), "graphic");

    /// <summary>Fill and line of a shape as its style says: without a word blue and lined, as the format has it.</summary>
    void Look(SheetDrawing made, XElement element)
    {
        var style = Graphic(element);
        var look = made.Look;
        if (made.Kind == DrawingKind.Shape)
        {
            var framed = element.Name.LocalName == "frame";
            if (style.GetValueOrDefault("draw:fill") is "none" || framed && !style.ContainsKey("draw:fill"))
                look.Filled = false;
            else
                look.Fill = Paint(style.GetValueOrDefault("draw:fill-color")) ?? StyleColor.FromRgb(0x729FCF);
            if (framed && !style.ContainsKey("draw:stroke"))
            {
                look.Lined = false;
                return;
            }
        }
        Lined(look, style);
    }

    static void Lined(ShapeLook look, Dictionary<string, string> style)
    {
        if (style.GetValueOrDefault("draw:stroke") == "none")
        {
            look.Lined = false;
            return;
        }
        look.LineColor = Paint(style.GetValueOrDefault("svg:stroke-color")) ?? StyleColor.FromRgb(0x3465A4);
        look.LineWidth = Math.Clamp(OdsUnits.Points(style.GetValueOrDefault("svg:stroke-width")) ?? 0.75, 0.25, 1584);
        if (style.GetValueOrDefault("draw:stroke") == "dash")
            look.LineDash = LineDash.Dash;
    }

    /// <summary>The text of a shape, its paragraphs with their alignment and their runs with their letters.</summary>
    void Written(SheetDrawing made, XElement element, Dictionary<string, string> style)
    {
        var paragraphs = element.Elements(OdsNs.XText + "p").ToList();
        if (paragraphs.All(p => p.Value.Length == 0))
            return;
        var body = new List<XElement>();
        foreach (var paragraph in paragraphs)
        {
            var own = styles.Find((string?)paragraph.Attribute(OdsNs.XText + "style-name"), "paragraph");
            var align = styles.Resolved(own, "paragraph").GetValueOrDefault("fo:text-align") switch { "center" => "ctr", "end" or "right" => "r", "justify" => "just", _ => "l" };
            using var reader = paragraph.CreateReader();
            reader.MoveToContent();
            var letters = new Dictionary<string, string>(styles.Said(own, "text"), StringComparer.Ordinal);
            var written = new XElement(A + "p", new XElement(A + "pPr", new XAttribute("algn", align)));
            foreach (var (text, span) in OdsText.Paragraph(reader).Runs)
            {
                var look = new Dictionary<string, string>(letters, StringComparer.Ordinal);
                foreach (var (key, value) in styles.Said(styles.Find(span, "text"), "text"))
                    look[key] = value;
                foreach (var (line, i) in text.Split('\n').Select((l, i) => (l, i)))
                {
                    if (i > 0)
                        written.Add(new XElement(A + "br"));
                    if (line.Length > 0)
                        written.Add(new XElement(A + "r", Letters(look), new XElement(A + "t", line)));
                }
            }
            body.Add(written);
        }
        var anchor = style.GetValueOrDefault("draw:textarea-vertical-align") switch { "middle" => "ctr", "bottom" => "b", _ => "t" };
        made.Edit(shape =>
        {
            var text = shape.Elements().First(e => e.Name.LocalName == "txBody");
            text.Element(A + "bodyPr")?.SetAttributeValue("anchor", anchor);
            text.Elements(A + "p").Remove();
            text.Add(body);
        });

        static XElement Letters(Dictionary<string, string> look)
        {
            var run = new XElement(A + "rPr", new XAttribute("lang", "en-US"), new XAttribute("sz", (int)Math.Round((OdsUnits.Points(look.GetValueOrDefault("fo:font-size")) ?? 11) * 100)));
            if (OdsCellFormats.Bold(look.GetValueOrDefault("fo:font-weight") ?? ""))
                run.SetAttributeValue("b", "1");
            if (look.GetValueOrDefault("fo:font-style") is "italic" or "oblique")
                run.SetAttributeValue("i", "1");
            if (look.GetValueOrDefault("style:text-underline-style") is not (null or "none"))
                run.SetAttributeValue("u", "sng");
            run.Add(new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", OdsCellFormats.Color(look.GetValueOrDefault("fo:color")) is { Length: 8 } argb ? argb[2..] : "000000"))));
            if ((OdsCellFormats.FontName(look) ?? (look.GetValueOrDefault("fo:font-family") is { } family ? OdsStyles.Unquote(family) : null)) is { } name)
                run.Add(new XElement(A + "latin", new XAttribute("typeface", name)));
            return run;
        }
    }

    /// <summary>The shapes OpenDocument's programs name, by the names of Excel's.</summary>
    static readonly Dictionary<string, string> Presets = new(StringComparer.Ordinal)
    {
        ["rectangle"] = "rect", ["round-rectangle"] = "roundRect", ["ellipse"] = "ellipse", ["isosceles-triangle"] = "triangle", ["right-triangle"] = "rtTriangle",
        ["parallelogram"] = "parallelogram", ["trapezoid"] = "trapezoid", ["diamond"] = "diamond", ["pentagon"] = "pentagon", ["hexagon"] = "hexagon", ["octagon"] = "octagon",
        ["cross"] = "plus", ["ring"] = "donut", ["block-arc"] = "blockArc", ["can"] = "can", ["cube"] = "cube", ["paper"] = "foldedCorner", ["frame"] = "frame", ["quad-bevel"] = "bevel",
        ["smiley"] = "smileyFace", ["sun"] = "sun", ["moon"] = "moon", ["heart"] = "heart", ["lightning"] = "lightningBolt", ["forbidden"] = "noSmoking", ["flower"] = "star8", ["cloud"] = "cloud",
        ["left-arrow"] = "leftArrow", ["right-arrow"] = "rightArrow", ["up-arrow"] = "upArrow", ["down-arrow"] = "downArrow", ["left-right-arrow"] = "leftRightArrow", ["up-down-arrow"] = "upDownArrow",
        ["quad-arrow"] = "quadArrow", ["striped-right-arrow"] = "stripedRightArrow", ["notched-right-arrow"] = "notchedRightArrow", ["pentagon-right"] = "homePlate", ["chevron"] = "chevron",
        ["circular-arrow"] = "circularArrow", ["star4"] = "star4", ["star5"] = "star5", ["star6"] = "star6", ["star8"] = "star8", ["star12"] = "star12", ["star24"] = "star24", ["bang"] = "irregularSeal1",
        ["vertical-scroll"] = "verticalScroll", ["horizontal-scroll"] = "horizontalScroll", ["left-bracket"] = "leftBracket", ["right-bracket"] = "rightBracket", ["left-brace"] = "leftBrace", ["right-brace"] = "rightBrace",
        ["bracket-pair"] = "bracketPair", ["brace-pair"] = "bracePair", ["rectangular-callout"] = "wedgeRectCallout", ["round-rectangular-callout"] = "wedgeRoundRectCallout", ["round-callout"] = "wedgeEllipseCallout",
        ["cloud-callout"] = "cloudCallout", ["line-callout-1"] = "borderCallout1", ["line-callout-2"] = "borderCallout2", ["flowchart-process"] = "flowChartProcess", ["flowchart-alternate-process"] = "flowChartAlternateProcess",
        ["flowchart-decision"] = "flowChartDecision", ["flowchart-data"] = "flowChartInputOutput", ["flowchart-predefined-process"] = "flowChartPredefinedProcess", ["flowchart-internal-storage"] = "flowChartInternalStorage",
        ["flowchart-document"] = "flowChartDocument", ["flowchart-multidocument"] = "flowChartMultidocument", ["flowchart-terminator"] = "flowChartTerminator", ["flowchart-preparation"] = "flowChartPreparation",
        ["flowchart-manual-input"] = "flowChartManualInput", ["flowchart-manual-operation"] = "flowChartManualOperation", ["flowchart-connector"] = "flowChartConnector", ["flowchart-off-page-connector"] = "flowChartOffpageConnector",
        ["flowchart-card"] = "flowChartPunchedCard", ["flowchart-punched-tape"] = "flowChartPunchedTape", ["flowchart-summing-junction"] = "flowChartSummingJunction", ["flowchart-or"] = "flowChartOr",
        ["flowchart-collate"] = "flowChartCollate", ["flowchart-sort"] = "flowChartSort", ["flowchart-extract"] = "flowChartExtract", ["flowchart-merge"] = "flowChartMerge", ["flowchart-stored-data"] = "flowChartOnlineStorage",
        ["flowchart-delay"] = "flowChartDelay", ["flowchart-sequential-access"] = "flowChartMagneticTape", ["flowchart-magnetic-disk"] = "flowChartMagneticDisk", ["flowchart-direct-access-storage"] = "flowChartMagneticDrum",
        ["flowchart-display"] = "flowChartDisplay",
    };
}
