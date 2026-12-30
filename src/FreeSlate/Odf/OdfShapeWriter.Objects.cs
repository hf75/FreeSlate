using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Odf;

// What stands in frames: tables, charts, diagrams, other documents, films and formulas; and what a click on a shape does.
sealed partial class OdfShapeWriter
{
    static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main", Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    /// <summary>The kind of link LibreOffice says a step of the show with where no action can be said, within a text.</summary>
    public const string Step = "#action?jump=";

    /// <summary>The steps of a show a link can take, by the names the engine, OpenDocument and Office have for them.</summary>
    static readonly (string Name, string Action, string Jump)[] Steps =
    [
        ("first", "first-page", "firstslide"), ("last", "last-page", "lastslide"), ("next", "next-page", "nextslide"), ("previous", "previous-page", "previousslide"),
        ("last-viewed", "last-visited-page", "lastslideviewed"), ("end", "stop", "endshow"),
    ];

    /// <summary>What is written while another page or part is meant.</summary>
    T Within<T>(Sheet other, Func<T> step)
    {
        var before = sheet;
        sheet = other;
        try
        {
            return step();
        }
        finally
        {
            sheet = before;
        }
    }

    /// <summary>Where a link leads, as an address: a slide by its name; null for one that leads nowhere.</summary>
    string? Address(XElement link)
    {
        if (Links.Resolve(link, sheet.Part, context) is not { } to)
            return null;
        if (to.Action == null)
            return to.Href is { Length: > 0 } href ? href : null;
        if (to.Action.StartsWith("slide:", StringComparison.Ordinal) && int.TryParse(to.Action.AsSpan(6), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return SlideName(number) is { } name ? "#" + name : null;
        return Steps.FirstOrDefault(s => s.Name == to.Action).Jump is { } jump ? Step + jump : null;
    }

    /// <summary>What a click on a shape does (a:hlinkClick), as the listener that waits for it; null for nothing.</summary>
    XElement? Clicks(XElement? link)
    {
        if (link == null)
            return null;
        var sound = Target(link.Element(Ns.A + "snd")?.Attribute(Ns.R + "embed")?.Value) is { } heard ? Kept(heard) : null;
        var said = link.Str("action") ?? "";
        var to = Links.Resolve(link, sheet.Part, context);
        string? action = null, href = null, verb = null;
        if (to is { Action: { } step } && Steps.FirstOrDefault(s => s.Name == step).Action is { } known)
            action = known;
        else if (Address(link) is { } address)
            (action, href) = ("show", address);
        else if (said.StartsWith("ppaction://program", StringComparison.Ordinal) && link.Attribute(Ns.R + "id")?.Value is { Length: > 0 } id && context.Package.Relationship(sheet.Part, id) is { External: true, Target: var program })
            (action, href) = ("execute", program);
        else if (said.StartsWith("ppaction://ole?verb=", StringComparison.Ordinal))
            (action, verb) = ("verb", said["ppaction://ole?verb=".Length..]);
        else if (sound != null)
            action = "sound";
        if (action == null)
            return null;
        static IEnumerable<XAttribute> Leads(string where, string show) =>
            [new(OdfNs.XLink + "href", where), new(OdfNs.XLink + "type", "simple"), new(OdfNs.XLink + "show", show), new(OdfNs.XLink + "actuate", "onRequest")];
        return new XElement(OdfNs.Office + "event-listeners", new XElement(OdfNs.Presentation + "event-listener", new XAttribute(OdfNs.Script + "event-name", "dom:click"),
            new XAttribute(OdfNs.Presentation + "action", action), verb != null ? new XAttribute(OdfNs.Presentation + "verb", verb) : null, href != null ? Leads(href, "embed") : null,
            sound != null ? new XElement(OdfNs.Presentation + "sound", Leads(sound, "new")) : null));
    }

    readonly Dictionary<string, string> kept = new(StringComparer.Ordinal);

    /// <summary>Where a film or sound of the package lies in the new one.</summary>
    public string Kept(string part)
    {
        if (!kept.TryGetValue(part, out var name))
            kept[part] = name = output.Media(context.Package.ReadBytes(part), Path.GetExtension(part) is { Length: > 1 } ending ? ending[1..].ToLowerInvariant() : "bin", context.Package.ContentType(part) ?? "");
        return name;
    }

    /// <summary>The film or sound of a picture, as what plays it; null for a picture that is none.</summary>
    XElement? Media(XElement shape)
    {
        if (shape.Element(Ns.P + "nvPicPr")?.Element(Ns.P + "nvPr") is not { } said)
            return null;
        var file = said.Elements().FirstOrDefault(e => e.Name.LocalName is "videoFile" or "audioFile" or "wavAudioFile" or "quickTimeFile");
        var media = said.Descendants(P14 + "media").FirstOrDefault();
        foreach (var id in new[] { media?.Attribute(Ns.R + "embed")?.Value, file?.Attribute(Ns.R + "link")?.Value, file?.Attribute(Ns.R + "embed")?.Value })
        {
            var href = Target(id) is { } part ? Kept(part) : id is { Length: > 0 } && context.Package.Relationship(sheet.Part, id) is { External: true, Target: var far } ? far : null;
            if (href == null)
                continue;
            static XElement Parameter(string name, string value) => new(Draw("param"), new XAttribute(Draw("name"), name), new XAttribute(Draw("value"), value));
            // The type by which LibreOffice knows a film or sound, whatever the file's own is.
            var number = SlideRenderer.Identity(shape).Str("id");
            var runs = sheet.Slide.Slide.Root?.Element(Ns.P + "timing")?.Descendants(Ns.P + "cMediaNode").FirstOrDefault(m => m.Descendants(Ns.P + "spTgt").Any(t => t.Str("spid") == number));
            static string Says(bool yes) => yes ? "true" : "false";
            return new XElement(Draw("plugin"), OdfOutput.Link(href), new XAttribute(Draw("mime-type"), "application/vnd.sun.star.media"),
                Parameter("Loop", Says(runs?.Element(Ns.P + "cTn").Str("repeatCount") == "indefinite")), Parameter("Mute", Says(runs.Bool("mute") == true)), Parameter("VolumeDB", runs == null ? "0" : OdfUnits.Text(OdfTimeline.Decibels(runs.Long("vol") ?? 50000), 0)), Parameter("Zoom", "fit"));
        }
        return null;
    }

    /// <summary>An equation of a text, as a frame that stands in the line like a letter.</summary>
    XElement? Equation(XElement element, TextRenderer.RunLook look)
    {
        var equations = element.Descendants(OdfMath.M + "oMath").ToList();
        if (equations.Count == 0 || look.Text.EquationsOf(element, look) is not { Count: > 0 } set)
            return null;
        var sized = equations.Descendants(Ns.A + "rPr").Select(r => r.Long("sz")).FirstOrDefault(s => s != null) is { } own ? own / 100.0 : look.Size;
        var formula = output.Formula(equations, sized, inline: element.Element(OdfMath.M + "oMathPara") == null, Tinted);
        // Around it stand letters of the formula's own size, by which it is set.
        return new XElement(OdfNs.Text + "span", new XAttribute(OdfNs.Text + "style-name", output.Styles.Style("text", OdfTextWriter.Sized(OdfTextWriter.Properties(look), sized))),
            new XElement(Draw("frame"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", new XElement(OdfNs.Style + "graphic-properties", new XAttribute(OdfNs.Style + "vertical-pos", "middle"),
                new XAttribute(OdfNs.Style + "vertical-rel", "text")))), new XAttribute(OdfNs.Text + "anchor-type", "as-char"), new XAttribute(Svg("width"), Length(set.Max(e => e.Width))),
            new XAttribute(Svg("height"), Length(set.Sum(e => e.Ascent + e.Descent))), new XElement(Draw("object"), OdfOutput.Link(formula))));

        // A program that draws formulas by themselves has them black where nothing else is said.
        string? Tinted(XElement run) => (run.Element(Ns.A + "rPr")?.Element(Ns.A + "solidFill") is { } fill ? look.Text.ColorOf(fill) : look.Color)?.ToHex() is { } color && color != "#000000" ? color[1..] : null;
    }

    /// <summary>The names OpenDocument has for the ways a text is bent, and how far; those of LibreOffice for the shapes it took over from Office.</summary>
    static readonly Dictionary<string, string> Bends = new(StringComparer.Ordinal)
    {
        ["textPlain"] = "fontwork-plain-text", ["textWave1"] = "fontwork-wave", ["textInflate"] = "fontwork-inflate", ["textStop"] = "fontwork-stop", ["textCurveUp"] = "fontwork-curve-up", ["textCurveDown"] = "fontwork-curve-down",
        ["textTriangle"] = "fontwork-triangle-up", ["textTriangleInverted"] = "fontwork-triangle-down", ["textFadeRight"] = "fontwork-fade-right", ["textFadeLeft"] = "fontwork-fade-left",
        ["textFadeUp"] = "fontwork-fade-up", ["textFadeDown"] = "fontwork-fade-down", ["textSlantUp"] = "fontwork-slant-up", ["textSlantDown"] = "fontwork-slant-down",
        ["textArchUp"] = "fontwork-arch-up-curve", ["textArchDown"] = "fontwork-arch-down-curve", ["textArchUpPour"] = "fontwork-arch-up-pour", ["textArchDownPour"] = "fontwork-arch-down-pour",
        ["textButton"] = "fontwork-open-circle-curve", ["textButtonPour"] = "fontwork-open-circle-pour", ["textCircle"] = "fontwork-circle-curve", ["textCirclePour"] = "fontwork-circle-pour",
        ["textChevron"] = "fontwork-chevron-up", ["textChevronInverted"] = "fontwork-chevron-down", ["textRingInside"] = "mso-spt142", ["textRingOutside"] = "mso-spt143", ["textCascadeUp"] = "mso-spt154",
        ["textCascadeDown"] = "mso-spt155", ["textWave2"] = "mso-spt157", ["textDoubleWave1"] = "mso-spt158", ["textWave4"] = "mso-spt159", ["textDeflate"] = "mso-spt161", ["textInflateBottom"] = "mso-spt162",
        ["textDeflateBottom"] = "mso-spt163", ["textInflateTop"] = "mso-spt164", ["textDeflateTop"] = "mso-spt165", ["textDeflateInflate"] = "mso-spt166", ["textDeflateInflateDeflate"] = "mso-spt167",
        ["textCanUp"] = "mso-spt174", ["textCanDown"] = "mso-spt175",
    };

    /// <summary>A text bent to a shape: the lines it is bent by are the shape, the paint of its letters the shape's.</summary>
    XElement Warped(XElement shape, ShapeLook look, TextRenderer.Looks words, XElement warp)
    {
        var preset = warp.Str("prst") ?? "textPlain";
        var adjustments = warp.Element(Ns.A + "avLst")?.Elements(Ns.A + "gd").Select(g => new Drawing.Geometry.Guide(g.Str("name") ?? "", g.Str("fmla") ?? "")).ToList() ?? [];
        var bent = look with { Definition = TextWarp.Definition(warp)!, Adjustments = adjustments, Preset = preset };
        var (width, height) = (look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint);
        var letters = words.Paragraphs().Where(p => p.Speaks).Select(p => p.First).FirstOrDefault() ?? words.Level(0).First;
        var filled = letters.Hollow ? Fill.None : letters.Painted ?? new SolidFill(letters.Color);
        // How the letters throw their shadow is the shape's affair too; a text without one has that of its shape.
        var effects = letters.Element("effectLst", "effectDag") is { HasElements: true } own ? own : look.Effects;
        var properties = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(filled, look), paint.Line(letters.Outline, ends: false),
            OdfPaintWriter.Effects(effects, sheet.Slide.Colors, look.Turn, look.Mirrored), Body(words, frame: false).Where(b => b is not XAttribute { Name.LocalName: "auto-grow-height" or "auto-grow-width" }),
            new XAttribute(Draw("auto-grow-height"), "false"), new XAttribute(Draw("auto-grow-width"), "false"), OdfSolidWriter.Sides(words.Element("sp3d"), sheet.Slide.Colors));
        var geometry = OdfGeometryWriter.Write(bent, bends: true);
        geometry.SetAttributeValue(Draw("type"), Bends.GetValueOrDefault(preset, "non-primitive"));
        geometry.Add(new XAttribute(Draw("text-path"), "true"), new XAttribute(Draw("text-path-mode"), TextWarp.FollowsPaths(bent.Definition) ? "path" : "shape"),
            new XAttribute(Draw("text-path-scale"), TextWarp.FollowsPaths(bent.Definition) ? "shape" : "path"), new XAttribute(Draw("text-path-same-letter-heights"), "false"), new XElement(warp));
        OdfSolidWriter.Deepen(geometry, words.Element("scene3d"), words.Element("sp3d"), sheet.Slide.Colors);
        XElement Lettered() => new(Draw("custom-shape"), Styled(shape, empty: false, properties, Direction(words)), Place(look.Box, look.Turn), text.Paragraphs(words), geometry);
        if (look.Fill is NoFill && look.Outline is not { Visible: true })
            return Named(Lettered(), shape, first: true);
        // The shape itself stands behind its letters.
        return Together(shape, () => [new XElement(Draw("custom-shape"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", new XElement(OdfNs.Style + "graphic-properties",
            paint.Fill(look.Fill, look), paint.Line(look.Outline, ends: false)))), Place(look.Box, look.Turn), OdfGeometryWriter.Write(look)), Lettered()])!;
    }

    /// <summary>What stands in a frame: a table, a chart, a diagram, another document; of anything else a picture.</summary>
    IEnumerable<XElement> Framed(XElement frame, SlideRenderer.Placement placement)
    {
        if (frame.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData") is not { } data || SlideRenderer.FramePlace(frame, placement) is not var (box, _, _))
            return Shown(frame, placement);
        if (data.Element(Ns.A + "tbl") is { } table)
            return Table(frame, table, box) is { } made ? [made] : [];
        if (data.Element(Ns.C + "chart") is { } chart && Target(chart.Attribute(Ns.R + "id")?.Value) is { } part)
            return Charted(frame, part, box) is { } drawn ? [drawn] : [];
        if (sheet.Renderer.DiagramOf(frame, sheet.Part) is var (group, drawing))
        {
            // The shapes of a diagram count for themselves: nobody calls them.
            return Together(frame, () => Within(sheet with { Part = drawing, Held = false, Prefix = null, Classes = false }, () => Shapes(SlideRenderer.Members(group), sheet.Renderer.Inside(group, drawing, placement)))) is { } diagram
                ? [diagram] : [];
        }
        if (data.Element(Ns.P + "oleObj") is { } ole)
            return Object(frame, ole, box, placement) is { } held ? [held] : [];
        if (data.Element(Cx + "chart") is { } newer && Target(newer.Attribute(Ns.R + "id")?.Value) is { } plan)
        {
            // The newer kinds of charts have no words here: a drawing of them.
            var (w, h) = (box.W / OdfUnits.EmuPerPoint, box.H / OdfUnits.EmuPerPoint);
            var svg = $"<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" width=\"{OdfUnits.Text(w, 3)}pt\" height=\"{OdfUnits.Text(h, 3)}pt\" "
                + $"viewBox=\"0 0 {OdfUnits.Text(w / 0.75, 3)} {OdfUnits.Text(h / 0.75, 3)}\">{sheet.Renderer.ChartDrawing(plan, w, h)}</svg>";
            return [Imaged(frame, box, System.Text.Encoding.UTF8.GetBytes(svg))];
        }
        return Shown(frame, placement);
    }

    /// <summary>What a shape looks like, as a picture in its place: for those OpenDocument has nothing like.</summary>
    IEnumerable<XElement> Shown(XElement shape, SlideRenderer.Placement placement) =>
        sheet.Renderer.Photograph(shape, sheet.Part, placement) is var (picture, box) ? [Imaged(shape, box, picture)] : [];

    XElement Imaged(XElement shape, (double X, double Y, double W, double H) box, byte[] picture) => Named(new XElement(Draw("frame"),
        Styled(shape, empty: false, new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none"))), Place(box, 0),
        new XElement(Draw("image"), OdfOutput.Link(output.Picture(picture)))), shape, first: false);

    /// <summary>Another document that is kept within: the picture that shows it, and before it the document itself, as one of OpenDocument where it can be.</summary>
    XElement? Object(XElement frame, XElement ole, (double X, double Y, double W, double H) box, SlideRenderer.Placement placement)
    {
        XElement? shown = null;
        if (ole.Element(Ns.P + "pic") is { } preview)
            shown = Picture(SlideRenderer.WithFrameTransform(preview, frame.Element(Ns.P + "xfrm")!), placement, frame);
        else if (Pptx.LegacyDrawing.Find(context, sheet.Part, ole.Str("spid")) is { } legacy)
        {
            var picture = Pptx.LegacyDrawing.Element(legacy, "0", "", (box.X, box.Y, box.W, box.H));
            shown = Within(sheet with { Part = legacy.Part, Held = false }, () => Picture(picture, SlideRenderer.OnPage, frame));
        }
        if (shown?.Element(Draw("image")) is { } image && Target(ole.Attribute(Ns.R + "id")?.Value) is { } part)
            image.AddBeforeSelf(Embedded(part, ole.Str("progId") ?? ""));
        return shown;
    }

    /// <summary>A document within the package as an object of the new one; null for one that cannot be read.</summary>
    public XElement? Embedded(string part, string program)
    {
        var bytes = context.Package.ReadBytes(part);
        try
        {
            var inner = OleContent.Read(bytes, part, context.Package.ContentType(part) ?? "", program).Data;
            foreach (var data in new[] { bytes, inner })
            {
                if (OleContent.KindOf(data) != null && OdfWriter.Translate(data, output.Depth + 1) is { } translated)
                    return new XElement(Draw("object"), OdfOutput.Link(output.Document(translated)));
            }
        }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException or FormatException or System.Xml.XmlException or ArgumentException or OverflowException or InvalidOperationException or KeyNotFoundException)
        {
            // Then it stays what it is.
        }
        return Opc.CompoundFile.IsCompoundFile(bytes) ? new XElement(Draw("object-ole"), OdfOutput.Link(output.Foreign(bytes))) : null;
    }

    /// <summary>A table, each of whose cells says all it looks like.</summary>
    XElement? Table(XElement frame, XElement table, (double X, double Y, double W, double H) box)
    {
        if (sheet.Renderer.Tables.Look(table) is not { } look)
            return null;
        static XName Name(string name) => OdfNs.Table + name;
        static XName Fo(string name) => OdfNs.Fo + name;
        var (rows, columns) = (look.Rows.Length, look.Columns.Length);
        var grid = new CellLook?[rows, columns];
        foreach (var cell in look.Cells)
            grid[cell.Row, cell.Column] = cell;
        var said = look.Properties;
        string Used(string name) => said.Bool(name) == true ? "true" : "false";
        var ground = look.Ground is NoFill ? null : look.Ground;

        static string Border(Outline? line)
        {
            if (line is not { Visible: true } || Fill.MainColor(line.Fill) is not { } color)
                return "none";
            var kind = line.Compound is not (null or "sng") ? "double" : line.Dash switch { null or "solid" => "solid", "sysDot" or "dot" => "dotted", "dashDot" or "lgDashDot" or "sysDashDot" => "dash-dot", "lgDashDotDot" or "sysDashDotDot" => "dash-dot-dot", _ => "dashed" };
            return $"{OdfUnits.PointText(line.WidthEmu / OdfUnits.EmuPerPoint)} {kind} {color.ToHex()}";
        }
        XElement Cell(CellLook cell)
        {
            var (width, height) = (look.Columns.Skip(cell.Column).Take(cell.ColumnSpan).Sum(), look.Rows.Skip(cell.Row).Take(cell.RowSpan).Sum());
            var fill = cell.Fill is NoFill && ground != null ? ground : cell.Fill;
            var tcPr = cell.Element.Element(Ns.A + "tcPr");
            var align = tcPr.Str("anchor") switch { "ctr" => "middle", "b" => "bottom", _ => "top" };
            XAttribute[] Rooms(double left, double top, double right, double bottom) =>
            [
                new(Fo("padding-left"), OdfUnits.PointText(left)), new(Fo("padding-right"), OdfUnits.PointText(right)), new(Fo("padding-top"), OdfUnits.PointText(top)), new(Fo("padding-bottom"), OdfUnits.PointText(bottom)),
            ];
            var room = Rooms(cell.Room.Left, cell.Room.Top, cell.Room.Right, cell.Room.Bottom);
            XAttribute[] borders = [new(Fo("border-left"), Border(cell.Left)), new(Fo("border-right"), Border(cell.Right)), new(Fo("border-top"), Border(cell.Top)), new(Fo("border-bottom"), Border(cell.Bottom))];
            var direction = tcPr.Str("vert") switch
            {
                "vert" => new[] { new XAttribute(OdfNs.Style + "writing-mode", "sideways-rl"), new XAttribute(OdfNs.Loext + "writing-mode", "tb-rl90") },
                "vert270" => [new XAttribute(OdfNs.Style + "writing-mode", "sideways-lr"), new XAttribute(OdfNs.Loext + "writing-mode", "bt-lr")],
                "eaVert" or "wordArtVert" or "wordArtVertRtl" => [new XAttribute(OdfNs.Style + "writing-mode", "tb-rl")],
                "mongolianVert" => [new XAttribute(OdfNs.Style + "writing-mode", "tb-lr")],
                _ => [],
            };
            // LibreOffice turns the words of a cell by an angle, or East Asian ones by what stands with the paragraphs, and places them across their lines as if
            // that were the way across the cell (measured).
            var angle = tcPr.Str("vert") switch { "vert" => 270, "vert270" => 90, _ => (int?)null };
            var upright = angle == null && direction is [{ Name.LocalName: "writing-mode", Value: "tb-rl" }];
            var side = (angle, align) switch
            {
                (null, _) when !upright => null, (_, "middle") => "center", (90, "top") or (not 90, "bottom") => "left", _ => "right",
            };
            // The room beside turned words goes with them there: what is said for the left stands before their lines.
            var beside = side == null ? room : angle == 90 ? Rooms(cell.Room.Bottom, cell.Room.Left, cell.Room.Top, cell.Room.Right) : Rooms(cell.Room.Top, cell.Room.Right, cell.Room.Bottom, cell.Room.Left);
            // Each program looks for these in another group of properties: all of them have them.
            var style = output.Styles.Style("table-cell",
                new XElement(OdfNs.Style + "table-cell-properties", new XAttribute(OdfNs.Style + "vertical-align", align), room, borders, direction,
                    angle is { } degrees ? new XAttribute(OdfNs.Style + "rotation-angle", degrees) : null,
                    fill is SolidFill { Color: { A: > 0.9995 } color } ? new XAttribute(Fo("background-color"), color.ToHex()) : null,
                    cell.Falling is { Visible: true } ? new XAttribute(OdfNs.Style + "diagonal-tl-br", Border(cell.Falling)) : null, cell.Rising is { Visible: true } ? new XAttribute(OdfNs.Style + "diagonal-bl-tr", Border(cell.Rising)) : null),
                new XElement(OdfNs.Style + "graphic-properties", paint.Fill(fill, width, height), new XAttribute(Draw("textarea-vertical-align"), align),
                    side != null ? new XAttribute(Draw("textarea-horizontal-align"), side) : null, beside, direction),
                new XElement(OdfNs.Style + "paragraph-properties", borders, upright ? direction : null, Even is { } even ? new XAttribute(OdfNs.Style + "font-independent-line-spacing", even ? "true" : "false") : null));
            return output.Told(new XElement(Name("table-cell"), new XAttribute(Name("style-name"), style), cell.ColumnSpan > 1 ? new XAttribute(Name("number-columns-spanned"), cell.ColumnSpan) : null,
                cell.RowSpan > 1 ? new XAttribute(Name("number-rows-spanned"), cell.RowSpan) : null, text.Paragraphs(cell.Text)), cell.Element);
        }
        var size = (box.X, box.Y, look.Columns.Sum() * OdfUnits.EmuPerPoint, look.Rows.Sum() * OdfUnits.EmuPerPoint);
        return Named(new XElement(Draw("frame"), Styled(frame, empty: false, new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none"))), Place(size, 0),
            output.Told(new XElement(Name("table"),
                new XAttribute(Name("style-name"), output.Styles.Style("table", new XElement(OdfNs.Style + "table-properties", new XAttribute(OdfNs.Style + "writing-mode", said.Bool("rtl") == true ? "rl-tb" : "lr-tb")))),
                look.Style is { Length: > 0 } named ? new XAttribute(Name("template-name"), named) : null,
                new XAttribute(Name("use-first-row-styles"), Used("firstRow")), new XAttribute(Name("use-last-row-styles"), Used("lastRow")), new XAttribute(Name("use-first-column-styles"), Used("firstCol")),
                new XAttribute(Name("use-last-column-styles"), Used("lastCol")), new XAttribute(Name("use-banding-rows-styles"), Used("bandRow")), new XAttribute(Name("use-banding-columns-styles"), Used("bandCol")),
                look.Columns.Select(w => new XElement(Name("table-column"), new XAttribute(Name("style-name"),
                    output.Styles.Style("table-column", new XElement(OdfNs.Style + "table-column-properties", new XAttribute(OdfNs.Style + "column-width", Length(w))))))),
                look.Rows.Select((h, r) => output.Told(new XElement(Name("table-row"), new XAttribute(Name("style-name"),
                        output.Styles.Style("table-row", new XElement(OdfNs.Style + "table-row-properties", new XAttribute(OdfNs.Style + "row-height", Length(h))))),
                    Enumerable.Range(0, columns).Select(c => grid[r, c] is { } cell ? Cell(cell) : new XElement(Name("covered-table-cell")))), [.. table.Elements(Ns.A + "tr").Skip(r).Take(1)]))), table)), frame, first: false);
    }

    /// <summary>A chart as the document it is by itself, in its place.</summary>
    XElement? Charted(XElement frame, string part, (double X, double Y, double W, double H) box)
    {
        var (width, height) = (box.W / OdfUnits.EmuPerPoint, box.H / OdfUnits.EmuPerPoint);
        if (!(width > 0 && height > 0))
            return null;
        // The shapes on it are written into its own document, before the chart is worked out: both take the letters of the same page.
        List<XElement>? Shapes(OdfOutput inner) => sheet.Renderer.OnChart(part, box.W, box.H, (shapes, drawing) =>
            new OdfShapeWriter(inner, context) { SlideName = SlideName, Even = Even }.Shapes(shapes, new Sheet(sheet.Renderer, sheet.Slide, drawing, Held: false, Prefix: null)));
        var bytes = sheet.Renderer.Said(part, width, height, looks => OdfChartWriter.Write(looks, context.Culture, output.Depth + 1, Shapes, sheets: sheet.Cells));
        return bytes == null ? null : Named(new XElement(Draw("frame"), Styled(frame, empty: false, new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none"))),
            Place(box, 0), new XElement(Draw("object"), OdfOutput.Link(output.Document(bytes)))), frame, first: false);
    }
}
