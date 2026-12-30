using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// A custom shape (draw:enhanced-geometry, ODF 1.3 part 3, 19.145 and following): a path whose points are numbers, equations and
/// adjustable values, reckoned for the size the shape has.
/// </summary>
sealed class OdfCustomShape
{
    readonly XElement geometry;
    readonly Dictionary<string, string> formulas = new(StringComparer.Ordinal);
    readonly Dictionary<string, double> known = new(StringComparer.Ordinal);
    readonly HashSet<string> open = new(StringComparer.Ordinal);
    readonly double[] modifiers;
    readonly double left, top, width, height, ratioX = 1, ratioY = 1, logicWidth, logicHeight;
    readonly double? stretchX, stretchY;

    /// <summary>How many points one unit of the path is, across and down.</summary>
    readonly double scaleX, scaleY;

    /// <param name="w">The shape's width in points.</param>
    public OdfCustomShape(XElement geometry, double w, double h)
    {
        this.geometry = geometry;
        foreach (var equation in geometry.Elements(OdfNs.Draw + "equation"))
            formulas.TryAdd((string?)equation.Attribute(OdfNs.Draw + "name") ?? "", (string?)equation.Attribute(OdfNs.Draw + "formula") ?? "");
        modifiers = [.. ((string?)geometry.Attribute(OdfNs.Draw + "modifiers") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(m => OdfUnits.Number(m) ?? 0)];
        // The size in hundredths of a millimeter, which LibreOffice's shapes from PowerPoint count in.
        (logicWidth, logicHeight) = (w * 2540 / 72, h * 2540 / 72);
        // Shapes from Word may say the size of their parts' coordinates only; those of the first one count.
        var parts = ((string?)geometry.Attribute(OdfNs.DrawOoo + "sub-view-size") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var viewed = (string?)geometry.Attribute(OdfNs.Svg + "viewBox");
        if (viewed is "0 0 0 0" && parts.Length >= 2)
            viewed = $"0 0 {parts[0]} {parts[1]}";
        var box = (viewed ?? "0 0 21600 21600").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(b => OdfUnits.Number(b) ?? 0).ToArray();
        (left, top, width, height) = box.Length >= 4 ? (box[0], box[1], box[2], box[3]) : (0, 0, 21600, 21600);
        if (width <= 0)
            width = logicWidth > 0 ? logicWidth : 1;
        if (height <= 0)
            height = logicHeight > 0 ? logicHeight : 1;
        (scaleX, scaleY) = (w / width, h / height);
        (stretchX, stretchY) = (OdfUnits.Number((string?)geometry.Attribute(OdfNs.Draw + "path-stretchpoint-x")), OdfUnits.Number((string?)geometry.Attribute(OdfNs.Draw + "path-stretchpoint-y")));
        // A shape with a point to stretch at keeps its proportions; what is wider or higher is put in there.
        if (stretchX != null && h > 0 && scaleX > scaleY)
            (ratioX, scaleX) = (scaleX / scaleY, scaleY);
        else if (stretchY != null && w > 0 && scaleY > scaleX)
            (ratioY, scaleY) = (scaleY / scaleX, scaleX);
        (Width, Height) = (w, h);
    }

    double Width { get; }
    double Height { get; }

    string? Attribute(string name) => (string?)geometry.Attribute(OdfNs.Draw + name);

    public string Kind => Attribute("type") ?? "non-primitive";
    public bool FlipH => Attribute("mirror-horizontal") == "true";
    public bool FlipV => Attribute("mirror-vertical") == "true";

    /// <summary>The shape as its file says it in DrawingML beside its path: by its name or its own path, with its handles; null where it does not.</summary>
    XElement? Original
    {
        get
        {
            var said = geometry.Elements().FirstOrDefault(e => e.Name == Ns.A + "prstGeom" || e.Name == Ns.A + "custGeom");
            if (said == null)
                return null;
            if (said.Name.LocalName == "prstGeom")
                return Drawing.Geometry.PresetGeometries.Get((string?)said.Attribute("prst") ?? "") != null ? said : null;
            try
            {
                return Drawing.Geometry.GeometryDefinition.Parse(said).Paths.Count > 0 ? said : null;
            }
            catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException or OverflowException)
            {
                return null;
            }
        }
    }

    /// <summary>Whether it is drawn as its file says it in DrawingML.</summary>
    public bool HasOriginal => Original != null;

    /// <summary>Whether that shape is mirrored from left to right, as the path already is.</summary>
    public bool Mirrored => geometry.Element(Ns.A + "xfrm").Bool("flipH") == true && Original != null;

    /// <summary>Whether half the turn, with a mirror across, is that the shape is turned over: Word has the room of its words elsewhere then.</summary>
    public bool Over => geometry.Element(Ns.A + "xfrm").Bool("flipV") == true && Original != null;

    /// <summary>How the text is bent, as the file says it in DrawingML's words beside its own; null where it does not.</summary>
    public XElement? Bent => geometry.Element(Ns.A + "prstTxWarp") is { } warp && (string?)warp.Attribute("prst") is { } preset && Pptx.TextWarp.Definition(preset) != null ? warp : null;

    /// <summary>Whether the file says the depth of the shape in DrawingML's words beside its own.</summary>
    public bool Told => geometry.Element(Ns.A + "scene3d") != null && geometry.Element(Ns.A + "sp3d") != null;

    /// <summary>Whether the text runs along the path, as Fontwork's does.</summary>
    public bool TextPath => Attribute("text-path") == "true";

    /// <summary>
    /// The text's own turn as it is seen, clockwise in degrees, whether the shape is mirrored or not: the file counts the other way (measured with LibreOffice; Office
    /// knows no such turn).
    /// </summary>
    public double TextTurn => -(OdfUnits.Number(Attribute("text-rotate-angle") ?? (string?)geometry.Attribute(OdfNs.Loext + "text-rotate-angle")) ?? 0);

    /// <summary>Whether the text does not turn with the shape, as the file says it in DrawingML's words: its turn is that of the shape back again then, and its own.</summary>
    public bool Upright => geometry.Element(Ns.A + "bodyPr").Bool("upright") == true;

    /// <summary>Whether the room of the text is the one the geometry gives it, as Office has that, wherever the file has other programs find it.</summary>
    public bool Roomed => geometry.Element(Ns.A + "bodyPr") != null && Original != null;

    /// <summary>A named preset the shape is one of, with its adjustable values as DrawingML counts them; null for one that is known by its path alone.</summary>
    public (string Preset, (string Name, long Value)[] Values)? Preset()
    {
        var smaller = Math.Min(Width, Height);
        double First(double otherwise) => modifiers.Length > 0 ? modifiers[0] : otherwise;
        long Share(double value) => (long)Math.Round(value * 100000 / 21600);
        if (Kind.StartsWith("ooxml-", StringComparison.Ordinal))
        {
            var preset = Kind["ooxml-".Length..];
            if (Drawing.Geometry.PresetGeometries.Get(preset) is not { } definition || definition.AdjustValues.Count != modifiers.Length && modifiers.Length > 0)
                return null;
            return (preset, [.. definition.AdjustValues.Zip(modifiers, (g, m) => (g.Name, (long)Math.Round(m)))]);
        }
        return Kind switch
        {
            "rectangle" or "flowchart-process" when Plain() => (Kind == "rectangle" ? "rect" : "flowChartProcess", []),
            "ellipse" when modifiers.Length == 0 => ("ellipse", []),
            "diamond" when modifiers.Length == 0 => ("diamond", []),
            "flowchart-decision" => ("flowChartDecision", []),
            "flowchart-terminator" => ("flowChartTerminator", []),
            "flowchart-connector" => ("flowChartConnector", []),
            "right-triangle" when modifiers.Length == 0 => ("rtTriangle", []),
            "isosceles-triangle" => ("triangle", [("adj", Math.Clamp(Share(First(10800)), 0, 100000))]),
            "round-rectangle" when smaller > 0 => ("roundRect", [("adj", Math.Clamp(Share(First(3600)), 0, 50000))]),
            _ => null,
        };
        // Files name shapes "rectangle" that a program drew otherwise: those keep their path.
        bool Plain()
        {
            var path = Attribute("enhanced-path");
            return path == null || Path() is { Parts: [var only] } drawn && only.Steps.All(s => s.Step is OdfPath.Step.Move or OdfPath.Step.Line or OdfPath.Step.Close)
                && only.Steps.Count is 5 or 6 && !only.NoFill && !only.NoStroke && drawn.Bounds() is var (l, t, r, b)
                && Near(l, left) && Near(t, top) && Near(r, left + width) && Near(b, top + height) && only.Steps.All(s => s.Points.Length < 2 || (Near(s.Points[0], l) || Near(s.Points[0], r)) && (Near(s.Points[1], t) || Near(s.Points[1], b)));
        }
        bool Near(double a, double b) => Math.Abs(a - b) < 1e-3 * Math.Max(width, height);
    }

    /// <summary>The preset warp of a text along a path.</summary>
    public string Warp => Kind switch
    {
        "fontwork-wave" => "textWave1", "fontwork-inflate" => "textInflate", "fontwork-stop" => "textStop", "fontwork-curve-up" => "textCurveUp", "fontwork-curve-down" => "textCurveDown",
        "fontwork-triangle-up" => "textTriangle", "fontwork-triangle-down" => "textTriangleInverted", "fontwork-fade-right" => "textFadeRight", "fontwork-fade-left" => "textFadeLeft",
        "fontwork-fade-up" => "textFadeUp", "fontwork-fade-down" => "textFadeDown", "fontwork-slant-up" => "textSlantUp", "fontwork-slant-down" => "textSlantDown",
        "fontwork-arch-up-curve" => "textArchUp", "fontwork-arch-down-curve" => "textArchDown", "fontwork-arch-up-pour" => "textArchUpPour", "fontwork-arch-down-pour" => "textArchDownPour",
        "fontwork-open-circle-curve" => "textButton", "fontwork-open-circle-pour" => "textButtonPour", "fontwork-circle-curve" => "textCircle", "fontwork-circle-pour" => "textCirclePour",
        "fontwork-chevron-up" => "textChevron", "fontwork-chevron-down" => "textChevronInverted", "mso-spt142" => "textRingInside", "mso-spt143" => "textRingOutside",
        "mso-spt157" => "textWave2", "mso-spt158" => "textDoubleWave1", "mso-spt159" => "textWave4", "mso-spt161" => "textDeflate", "mso-spt162" => "textInflateBottom",
        "mso-spt163" => "textDeflateBottom", "mso-spt164" => "textInflateTop", "mso-spt165" => "textDeflateTop", "mso-spt166" => "textDeflateInflate", "mso-spt167" => "textDeflateInflateDeflate",
        "mso-spt154" => "textCascadeUp", "mso-spt155" => "textCascadeDown", "mso-spt174" => "textCanUp", "mso-spt175" => "textCanDown",
        _ => Kind.StartsWith("ooxml-text", StringComparison.Ordinal) ? Kind["ooxml-".Length..] : Kind.StartsWith("text", StringComparison.Ordinal) ? Kind : "textPlain",
    };

    /// <summary>
    /// What the file says of how far the warp bends its text, in DrawingML's numbers: shares of the box where the file counts to
    /// 21600, angles and the inner circle's radius for texts along circles; none where it says nothing.
    /// </summary>
    public IReadOnlyList<(string Name, long Value)> WarpValues()
    {
        if (modifiers.Length == 0 || Warp == "textPlain" && Kind != "fontwork-plain-text")
            return [];
        if (Kind.StartsWith("ooxml-", StringComparison.Ordinal) || Kind.StartsWith("text", StringComparison.Ordinal))
            return modifiers.Length == 1 ? [("adj", (long)Math.Round(modifiers[0]))] : [.. modifiers.Select((m, n) => ("adj" + (n + 1).ToString(CultureInfo.InvariantCulture), (long)Math.Round(m)))];
        static long Share(double value) => (long)Math.Round(value / 21600 * 100_000);
        var circular = Kind.StartsWith("fontwork-arch-", StringComparison.Ordinal) || Kind.Contains("circle-", StringComparison.Ordinal);
        if (circular)
        {
            var angle = (long)Math.Round((modifiers[0] % 360 + 360) % 360 * 60_000);
            return Kind.EndsWith("-pour", StringComparison.Ordinal) ? [("adj1", angle), ("adj2", modifiers.Length > 1 ? Math.Clamp(2 * Share(modifiers[1]), 0, 99_000) : 50_000)] : [("adj", angle)];
        }
        return Warp is "textWave1" or "textWave2" or "textDoubleWave1" or "textWave4"
            ? [("adj1", Share(modifiers[0])), ("adj2", modifiers.Length > 1 ? Share(modifiers[1] - 10800) : 0)] : [("adj", Share(modifiers[0]))];
    }

    /// <summary>The shape's geometry in DrawingML.</summary>
    public XElement Drawn()
    {
        XNamespace a = Ns.A;
        if (Original is { } original)
            return new XElement(original);
        if (Preset() is var (preset, values))
        {
            return new XElement(a + "prstGeom", new XAttribute("prst", preset),
                new XElement(a + "avLst", values.Select(v => new XElement(a + "gd", new XAttribute("name", v.Name), new XAttribute("fmla", "val " + v.Value.ToString(CultureInfo.InvariantCulture))))));
        }
        var path = Path();
        if (path.Parts.All(p => p.Steps.Count == 0))
            return new XElement(a + "prstGeom", new XAttribute("prst", "rect"), new XElement(a + "avLst"));
        var glue = Glue();
        return path.Custom(Width, Height, Map, TextBox(), glue);
    }

    /// <summary>Where a point of the path lies in the shape, in points.</summary>
    (double X, double Y) Map(double x, double y) => ((x - left) * scaleX, (y - top) * scaleY);

    /// <summary>The box of the text in points from the shape's corner; null where the whole shape is its box.</summary>
    public (double Left, double Top, double Right, double Bottom)? TextBox()
    {
        if (Attribute("text-areas") is not { } areas)
            return null;
        var reader = new Reader(this, areas);
        var box = new double[4];
        for (var i = 0; i < 4; i++)
        {
            if (!reader.Value(out box[i], i % 2 == 0))
                return null;
        }
        var ((l, t), (r, b)) = (Map(box[0], box[1]), Map(box[2], box[3]));
        return l < r && t < b ? (l, t, r, b) : null;
    }

    List<(double X, double Y)> Glue()
    {
        var result = new List<(double, double)>();
        if (Attribute("glue-points") is not { } points)
            return result;
        var reader = new Reader(this, points);
        while (result.Count < 100 && reader.Value(out var x, true) && reader.Value(out var y, false))
            result.Add((x, y));
        return result;
    }

    /// <summary>The path's steps with their points reckoned.</summary>
    OdfPath Path()
    {
        var path = new OdfPath();
        var text = (string?)geometry.Attribute(OdfNs.DrawOoo + "enhanced-path") ?? Attribute("enhanced-path") ?? "";
        var reader = new Reader(this, text);
        var budget = 200_000;
        while (reader.Command() is { } command && budget > 0)
        {
            switch (command)
            {
                case 'N':
                    path.Next();
                    continue;
                case 'Z':
                    path.Close();
                    continue;
                case 'F':
                    path.Current.NoFill = true;
                    continue;
                case 'S':
                    path.Current.NoStroke = true;
                    continue;
                case 'H' or 'I' or 'J' or 'K':
                    path.Current.Shade = command switch { 'H' => "darken", 'I' => "darkenLess", 'J' => "lighten", _ => "lightenLess" };
                    continue;
            }
            var count = command switch { 'M' or 'L' or 'X' or 'Y' => 2, 'C' or 'T' or 'U' => 6, 'Q' or 'G' => 4, 'A' or 'B' or 'W' or 'V' => 8, _ => 0 };
            if (count == 0)
                break;
            var n = new double[count];
            for (var round = 0; budget-- > 0 && reader.More; round++)
            {
                var good = true;
                for (var i = 0; i < count && good; i++)
                    good = reader.Value(out n[i], command is 'G' or 'T' or 'U' && i >= 2 ? null : i % 2 == 0);
                if (!good)
                    break;
                Draw(path, command, n, round);
            }
        }
        if (Shades() is { Length: > 1 } shades && path.Parts.All(p => p.Shade == null))
        {
            for (var i = 0; i < Math.Min(shades.Length, path.Parts.Count); i++)
                path.Parts[i].Shade = shades[i] switch { >= 3 => "lighten", > 0 => "lightenLess", < -3 => "darken", < 0 => "darkenLess", _ => null };
        }
        return path;
    }

    /// <summary>
    /// How much lighter or darker the parts of an old kind of shape are, in tenths: a name such as "col-502ad400" says how
    /// many parts there are and then the shade of each as a figure of four bits with its sign; other kinds have them by their
    /// name (measured by the pictures of pages LibreOffice's files carry).
    /// </summary>
    int[]? Shades()
    {
        if (Kind.StartsWith("col-", StringComparison.Ordinal) && Kind.Length is > 5 and <= 12 && Kind.AsSpan(4).IndexOfAnyExcept("0123456789abcdefABCDEF") < 0)
        {
            var figures = Kind[4..].Select(c => Convert.ToInt32(c.ToString(), 16)).ToArray();
            return [.. figures.Skip(1).Take(figures[0]).Select(f => f > 7 ? f - 16 : f)];
        }
        return Kind switch
        {
            "smiley" => [0, -2, -2],
            "can" => [0, 4],
            "cube" => [0, 2, -2],
            "quad-bevel" => [0, 2, -4, -2, 4],
            "octagon-bevel" => [0, -3, -6, -8, 4, 6],
            "diamond-bevel" => [0, 2, -6, -3, 4],
            "paper" => [0, -2],
            "vertical-scroll" or "horizontal-scroll" => [0, -2, -2],
            "mso-spt102" or "mso-spt103" or "mso-spt104" or "mso-spt105" => [0, -3],
            _ => null,
        };
    }

    /// <summary>
    /// The depth a shape has, in the cameras, lights and materials Office draws the solid shapes of its older versions with
    /// (a:scene3d and a:sp3d): where the body runs to is the direction of its skew, or of the viewpoint where it is seen in
    /// perspective; null for a flat one.
    /// </summary>
    public (XElement Scene, XElement Solid)? Solid(OdfLook look)
    {
        if (Told)
            return (geometry.Element(Ns.A + "scene3d")!, geometry.Element(Ns.A + "sp3d")!);
        if (Attribute("extrusion") != "true")
            return null;
        XNamespace a = Ns.A;
        double[] Numbers(string name, params double[] usual)
        {
            var said = (Attribute(name) ?? "").Split([' ', ',', '(', ')'], StringSplitOptions.RemoveEmptyEntries).Select(t => OdfUnits.Points(t) ?? OdfUnits.Number(t) ?? 0).ToArray();
            return said.Length >= usual.Length ? said : usual;
        }
        var perspective = (string?)geometry.Attribute(OdfNs.Dr3d + "projection") == "perspective";
        int across, down;
        if (perspective)
        {
            var view = Numbers("extrusion-viewpoint", 98, -98, 709);
            (across, down) = (Math.Abs(view[0]) < 1 ? 0 : Math.Sign(view[0]), Math.Abs(view[1]) < 1 ? 0 : Math.Sign(view[1]));
        }
        else
        {
            // LibreOffice leaves out the skew it gives new bodies: half the depth to the upper right.
            var skew = Numbers("extrusion-skew", 50, -135);
            var way = (int)Math.Round(skew[1] / 45) * 45 * Math.PI / 180;
            (across, down) = Math.Abs(skew[0]) < 1 ? (0, 0) : ((int)Math.Round(-Math.Cos(way)), (int)Math.Round(Math.Sin(way)));
        }
        var place = (down < 0 ? "Top" : down > 0 ? "Bottom" : "") + (across < 0 ? "Left" : across > 0 ? "Right" : "");
        var camera = new XElement(a + "camera", new XAttribute("prst", (perspective ? "legacyPerspective" : "legacyOblique") + (place.Length > 0 ? place : "Front")));
        long Turned(double degrees) => (long)Math.Round((degrees % 360 + 360) % 360 * 60000) % 21600000;
        var turn = Numbers("extrusion-rotation-angle", 0, 0);
        if (Math.Abs(turn[0]) > 0.01 || Math.Abs(turn[1]) > 0.01)
            camera.Add(new XElement(a + "rot", new XAttribute("lat", Turned(-turn[0])), new XAttribute("lon", Turned(turn[1])), new XAttribute("rev", 0)));
        // The first light comes from one of eight sides or from the front; the second and the light all around make it soft or hard.
        var light = Numbers("extrusion-first-light-direction", 5, 0, 1);
        var far = Math.Max(Math.Max(Math.Abs(light[0]), Math.Abs(light[1])), 1e-9) / 2;
        var (rig, side) = (Math.Abs(light[0]) < far || light[0] == 0 ? 0 : Math.Sign(light[0]), Math.Abs(light[1]) < far || light[1] == 0 ? 0 : Math.Sign(light[1])) switch
        {
            (-1, -1) => (2, "t"), (0, -1) => (3, "r"), (1, -1) => (4, "b"), (-1, 0) => (3, "t"), (1, 0) => (3, "b"), (-1, 1) => (4, "t"), (0, 1) => (3, "l"), (1, 1) => (2, "b"), _ => (1, "t"),
        };
        var around = OdfUnits.Percent(Attribute("extrusion-brightness")) ?? 0.33;
        var scene = new XElement(a + "scene3d", camera, new XElement(a + "lightRig",
            new XAttribute("rig", (around > 0.23 ? "legacyFlat" : around > 0.107 ? "legacyNormal" : "legacyHarsh") + rig.ToString(CultureInfo.InvariantCulture)), new XAttribute("dir", side)));
        var depth = Numbers("extrusion-depth", 36, 0);
        var material = (string?)geometry.Attribute(OdfNs.Dr3d + "shade-mode") == "draft" ? "legacyWireframe" : Attribute("extrusion-metal") == "true" ? "legacyMetal"
            : OdfUnits.Percent(Attribute("extrusion-specularity")) is > 0.05 ? "legacyPlastic" : "legacyMatte";
        XElement Edge(string name) => new(a + name, new XAttribute("w", 13500), new XAttribute("h", 13500), new XAttribute("prst", "angle"));
        var color = Attribute("extrusion-color") == "true" ? OdfUnits.Color(look[OdfNs.Draw + "secondary-fill-color"]) : null;
        var solid = new XElement(a + "sp3d", new XAttribute("extrusionH", Math.Max(0, OdfUnits.Emu(Math.Clamp(depth[0], 0, 7200)) - 27000)), new XAttribute("prstMaterial", material),
            Edge("bevelT"), Edge("bevelB"), new XElement(a + "extrusionClr", OdfPaint.Color(color ?? OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) ?? "729FCF")));
        if (Math.Abs(depth[0] * depth[1]) > 0.05)
            solid.SetAttributeValue("z", OdfUnits.Emu(depth[0] * depth[1]));
        return (scene, solid);
    }

    static void Draw(OdfPath path, char command, double[] n, int round)
    {
        const double Quarter = 0.5522847498;
        switch (command)
        {
            case 'M' when round == 0:
                path.Move(n[0], n[1]);
                break;
            case 'M' or 'L':
                path.Line(n[0], n[1]);
                break;
            case 'C':
                path.Curve(n[0], n[1], n[2], n[3], n[4], n[5]);
                break;
            case 'Q':
                path.Quadratic(n[0], n[1], n[2], n[3]);
                break;
            case 'X' or 'Y':
                // A quarter of an ellipse that sets out along one axis; the ones after it along the other in turn.
                var (x, y) = path.At;
                if (command == 'X' ^ round % 2 != 0)
                    path.Curve(x + (n[0] - x) * Quarter, y, n[0], n[1] - (n[1] - y) * Quarter, n[0], n[1]);
                else
                    path.Curve(x, y + (n[1] - y) * Quarter, n[0] - (n[0] - x) * Quarter, n[1], n[0], n[1]);
                break;
            case 'T' or 'U':
                {
                    // The angles are counted against the clock, in degrees, or in 65536ths of one as old files have them.
                    var (from, to) = (n[4], n[5]);
                    if (Math.Abs(from) >= 65536 || Math.Abs(to) >= 65536)
                        (from, to) = (from / 65536, to / 65536);
                    var sweep = to - from;
                    if (Math.Abs(sweep) >= 360 - 1e-6 || Math.Abs(sweep) < 1e-9)
                        sweep = 360;
                    else if (sweep < 0)
                        sweep += 360;
                    path.Arc(n[0], n[1], Math.Abs(n[2]), Math.Abs(n[3]), -from * Math.PI / 180, -sweep * Math.PI / 180, move: command == 'U' && round == 0);
                    break;
                }
            case 'A' or 'B' or 'W' or 'V':
                {
                    var (cx, cy, rx, ry) = ((n[0] + n[2]) / 2, (n[1] + n[3]) / 2, Math.Abs(n[2] - n[0]) / 2, Math.Abs(n[3] - n[1]) / 2);
                    var move = command is 'B' or 'V' && round == 0;
                    if (rx < 1e-9 || ry < 1e-9)
                    {
                        // An arc of no size is a point: it is passed by, but for the way to its end.
                        if (move)
                            path.Move(n[6], n[7]);
                        else if (Math.Abs(path.At.X - n[6]) + Math.Abs(path.At.Y - n[7]) > 1e-9)
                            path.Line(n[6], n[7]);
                        break;
                    }
                    var (begin, end) = (Math.Atan2((n[5] - cy) / ry, (n[4] - cx) / rx), Math.Atan2((n[7] - cy) / ry, (n[6] - cx) / rx));
                    var clockwise = command is 'W' or 'V';
                    var sweep = end - begin;
                    if (Math.Abs(sweep) < 1e-9)
                        sweep = clockwise ? 2 * Math.PI : -2 * Math.PI;
                    else if (clockwise && sweep < 0)
                        sweep += 2 * Math.PI;
                    else if (!clockwise && sweep > 0)
                        sweep -= 2 * Math.PI;
                    path.Arc(cx, cy, rx, ry, begin, sweep, move);
                    break;
                }
            case 'G':
                {
                    // DrawingML's own arc: radii, the angle it begins at and how far it goes, clockwise in degrees.
                    var (from, sweep) = (n[2] * Math.PI / 180, n[3] * Math.PI / 180);
                    var (rx, ry) = (Math.Abs(n[0]), Math.Abs(n[1]));
                    from = Math.Atan2(Math.Sin(from) * rx, Math.Cos(from) * ry);
                    var last = n[2] * Math.PI / 180 + sweep;
                    var turned = Math.Atan2(Math.Sin(last) * rx, Math.Cos(last) * ry);
                    var way = turned - from;
                    if (sweep > 0)
                    {
                        while (way <= 0)
                            way += 2 * Math.PI;
                        if (Math.Abs(sweep) >= 2 * Math.PI - 1e-9)
                            way = 2 * Math.PI;
                    }
                    else
                    {
                        while (way >= 0)
                            way -= 2 * Math.PI;
                        if (Math.Abs(sweep) >= 2 * Math.PI - 1e-9)
                            way = -2 * Math.PI;
                    }
                    var (x0, y0) = path.At;
                    path.Arc(x0 - rx * Math.Cos(from), y0 - ry * Math.Sin(from), rx, ry, from, way, move: false);
                    break;
                }
        }
    }

    /// <summary>The value of an equation, an adjustable value, a name or a number.</summary>
    double Name(string name) => name switch
    {
        "left" => left,
        "top" => top,
        "right" => left + width * ratioX,
        "bottom" => top + height * ratioY,
        "width" => width * ratioX,
        "height" => height * ratioY,
        "logwidth" => logicWidth,
        "logheight" => logicHeight,
        "xstretch" => stretchX ?? 0,
        "ystretch" => stretchY ?? 0,
        "hasstroke" or "hasfill" => 1,
        "pi" => Math.PI,
        _ => 0,
    };

    double Equation(string name)
    {
        if (known.TryGetValue(name, out var value))
            return value;
        // An equation that needs itself has no value; a deep chain of them is no shape's.
        if (!formulas.TryGetValue(name, out var formula) || open.Count > 500 || !open.Add(name))
            return 0;
        value = new Expression(this, formula).Value();
        open.Remove(name);
        return known[name] = double.IsFinite(value) ? value : 0;
    }

    double Modifier(int index) => index >= 0 && index < modifiers.Length ? modifiers[index] : 0;

    /// <summary>Reads a path, or a list of points: commands, numbers, names, "?equation" and "$value".</summary>
    sealed class Reader(OdfCustomShape shape, string text)
    {
        int at;

        void Skip()
        {
            while (at < text.Length && (char.IsWhiteSpace(text[at]) || text[at] == ','))
                at++;
        }

        public bool More
        {
            get
            {
                Skip();
                return at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] is '-' or '+' or '.' or '?' or '$' || Named() != null);
            }
        }

        /// <summary>A name in small letters that stands here ("left"); commands are capital letters.</summary>
        string? Named()
        {
            var end = at;
            while (end < text.Length && char.IsAsciiLetterLower(text[end]))
                end++;
            return end - at > 1 ? text[at..end] : null;
        }

        public char? Command()
        {
            while (true)
            {
                Skip();
                if (at >= text.Length)
                    return null;
                var c = text[at];
                if (char.IsAsciiLetterUpper(c))
                {
                    at++;
                    return c;
                }
                // What is no command here is passed over: a number too many.
                if (!Value(out _, null))
                    at++;
            }
        }

        /// <param name="across">Whether the value is a place across (true) or down (false) the path, which a stretched shape moves; null for a size or angle.</param>
        public bool Value(out double value, bool? across)
        {
            value = 0;
            if (!More)
                return false;
            var c = text[at];
            if (c == '?')
            {
                var begin = ++at;
                while (at < text.Length && (char.IsAsciiLetterOrDigit(text[at]) || text[at] is '_' or '-'))
                    at++;
                value = shape.Equation(text[begin..at]);
                return true;
            }
            if (c == '$')
            {
                var begin = ++at;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
                value = int.TryParse(text.AsSpan(begin, at - begin), CultureInfo.InvariantCulture, out var index) ? shape.Modifier(index) : 0;
                return true;
            }
            if (Named() is { } name)
            {
                at += name.Length;
                value = shape.Name(name);
                return true;
            }
            var start = at;
            if (text[at] is '-' or '+')
                at++;
            while (at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] is '.' or 'e' or 'E' || text[at] is '-' or '+' && text[at - 1] is 'e' or 'E'))
                at++;
            if (!double.TryParse(text.AsSpan(start, at - start), NumberStyles.Float, CultureInfo.InvariantCulture, out value) || !double.IsFinite(value))
            {
                value = 0;
                return at > start;
            }
            if (across == true && shape.ratioX > 1 && value > shape.stretchX)
                value += shape.width * (shape.ratioX - 1);
            else if (across == false && shape.ratioY > 1 && value > shape.stretchY)
                value += shape.height * (shape.ratioY - 1);
            return true;
        }
    }

    /// <summary>Reckons a formula: sums, products, functions, names, "?equation" and "$value" (19.171).</summary>
    sealed class Expression(OdfCustomShape shape, string text)
    {
        int at, depth;

        public double Value() => Sum();

        void Skip()
        {
            while (at < text.Length && char.IsWhiteSpace(text[at]))
                at++;
        }

        bool Take(char c)
        {
            Skip();
            if (at >= text.Length || text[at] != c)
                return false;
            at++;
            return true;
        }

        double Sum()
        {
            if (++depth > 200)
                return 0;
            var value = Product();
            while (true)
            {
                if (Take('+'))
                    value += Product();
                else if (Take('-'))
                    value -= Product();
                else
                {
                    depth--;
                    return value;
                }
            }
        }

        double Product()
        {
            var value = Factor();
            while (true)
            {
                if (Take('*'))
                    value *= Factor();
                else if (Take('/'))
                    value /= Factor() is var by && by == 0 ? double.NaN : by;
                else
                    return double.IsNaN(value) ? 0 : value;
            }
        }

        double Factor()
        {
            var sign = 1;
            while (true)
            {
                if (Take('-'))
                    sign = -sign;
                else if (!Take('+'))
                    break;
            }
            return sign * Atom();
        }

        double Atom()
        {
            Skip();
            if (at >= text.Length)
                return 0;
            if (Take('('))
            {
                var value = Sum();
                Take(')');
                return value;
            }
            if (text[at] is '?' or '$')
            {
                var kind = text[at];
                var begin = ++at;
                while (at < text.Length && (char.IsAsciiLetterOrDigit(text[at]) || text[at] == '_'))
                    at++;
                var name = text[begin..at];
                return kind == '?' ? shape.Equation(name) : int.TryParse(name, CultureInfo.InvariantCulture, out var index) ? shape.Modifier(index) : 0;
            }
            if (char.IsAsciiLetter(text[at]))
            {
                var begin = at;
                while (at < text.Length && char.IsAsciiLetterOrDigit(text[at]))
                    at++;
                var name = text[begin..at];
                if (!Take('('))
                    return shape.Name(name);
                var arguments = new List<double>();
                do
                    arguments.Add(Sum());
                while (Take(',') && arguments.Count < 8);
                Take(')');
                double Argument(int i) => i < arguments.Count ? arguments[i] : 0;
                return name switch
                {
                    "abs" => Math.Abs(Argument(0)),
                    "sqrt" => Math.Sqrt(Math.Max(0, Argument(0))),
                    "sin" => Math.Sin(Argument(0)),
                    "cos" => Math.Cos(Argument(0)),
                    "tan" => Math.Tan(Argument(0)),
                    "atan" => Math.Atan(Argument(0)),
                    "atan2" => Math.Atan2(Argument(0), Argument(1)),
                    "min" => Math.Min(Argument(0), Argument(1)),
                    "max" => Math.Max(Argument(0), Argument(1)),
                    "if" => Argument(0) > 0 ? Argument(1) : Argument(2),
                    _ => 0,
                };
            }
            var start = at;
            while (at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] is '.' or 'e' or 'E' || text[at] is '-' or '+' && at > start && text[at - 1] is 'e' or 'E'))
                at++;
            if (at == start)
            {
                at++;
                return 0;
            }
            return double.TryParse(text.AsSpan(start, at - start), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
        }
    }
}
