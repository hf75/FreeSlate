using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Odf;

/// <summary>The shapes of a page: frames with text, pictures, tables and objects, drawn shapes, lines and connectors, groups.</summary>
sealed partial class OdfPresentation
{
    static string? Said(XElement element, string name) => (string?)element.Attribute(OdfNs.Draw + name);

    static double Length(XElement element, string name, double otherwise = 0) => OdfUnits.Points((string?)element.Attribute(OdfNs.Svg + name)) ?? otherwise;

    /// <summary>The shapes of a page in the order they lie one over the other.</summary>
    IEnumerable<XElement> Shapes(IEnumerable<XElement> elements, Sheet sheet, XElement? click)
    {
        var list = elements.Where(e => e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Dr3d).ToList();
        if (list.Any(e => Said(e, "z-index") != null))
            list = [.. list.OrderBy(e => OdfUnits.Whole(Said(e, "z-index")) ?? 0)];
        return list.SelectMany(e => Shape(e, sheet, click));
    }

    IEnumerable<XElement> Shape(XElement shape, Sheet sheet, XElement? click) => marking ? Made(shape, sheet, click).Select(made =>
    {
        // Of what there are two of, for programs that know it and others, each has the number.
        if (made.Name != Mc + "AlternateContent")
            return OdfMarks.Hand(shape, made);
        foreach (var one in made.Elements().Elements())
            OdfMarks.Hand(shape, one);
        return made;
    }) : Made(shape, sheet, click);

    IEnumerable<XElement> Made(XElement shape, Sheet sheet, XElement? click)
    {
        if (shape.Name.Namespace == OdfNs.Dr3d)
            return shape.Name.LocalName == "scene" ? Scene(shape, sheet, click) : [];
        switch (shape.Name.LocalName)
        {
            case "a":
                return Shapes(shape.Elements(), sheet, (string?)shape.Attribute(OdfNs.XLink + "href") is { Length: > 0 } href ? Click(sheet.Part, href) ?? click : click);
            case "g":
                return Group(shape, sheet, click) is { } group ? [group] : [];
            case "frame":
                return Frame(shape, sheet, click);
            case "custom-shape" or "rect" or "ellipse" or "circle" or "polygon" or "polyline" or "path" or "regular-polygon" or "caption":
                return [Drawn(shape, sheet, click)];
            case "line":
                return [Line(shape, sheet, click)];
            case "connector":
                return [Connector(shape, sheet, click)];
            case "measure":
                return [Measure(shape, sheet, click)];
            case "control":
                return Control(shape, sheet, click) is { } control ? [control] : [];
            case "page-thumbnail":
                return sheet.Holds?.Invoke("page") is { } holder ? [Thumbnail(sheet, holder, OdfPlace.Of(shape))] : [];
            default:
                return [];
        }
    }

    HashSet<string>? hiddenLayers;

    bool Hidden(XElement shape)
    {
        hiddenLayers ??= [.. (styles.Setting(OdfNs.Draw + "layer-set")?.Elements(OdfNs.Draw + "layer") ?? []).Where(l => Said(l, "display") is "none" or "printer").Select(l => Said(l, "name") ?? "")];
        return Said(shape, "layer") is { } layer && (hiddenLayers.Contains(layer) || document.ByOffice && layer == "Invisible") || (Said(shape, "display") ?? (string?)shape.Attribute(OdfNs.DrawOoo + "display")) is "none" or "printer";
    }

    /// <summary>A shape's number, name, description and what a click on it does (p:cNvPr).</summary>
    XElement Named(XElement shape, Sheet sheet, string usual, XElement? click, Func<string, XElement?>? leads = null)
    {
        var (first, second) = ((string?)shape.Attribute(OdfNs.Xml + "id"), Said(shape, "id"));
        var id = (first ?? second) is { } name ? sheet.Numbered(name) : sheet.Next();
        if (second != null)
            sheet.Shapes[second] = id;
        var result = new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", Said(shape, "name") is { Length: > 0 } own ? own : $"{usual} {id.ToString(CultureInfo.InvariantCulture)}"));
        if ((string?)shape.Element(OdfNs.Svg + "desc") is { Length: > 0 } description)
            result.Add(new XAttribute("descr", description));
        if (Hidden(shape))
            result.Add(new XAttribute("hidden", 1));
        if ((string?)shape.Element(OdfNs.Svg + "title") is { Length: > 0 } title)
            result.Add(new XAttribute("title", title));
        foreach (var act in shape.Element(OdfNs.Office + "event-listeners")?.Elements(OdfNs.Presentation + "event-listener").Select(l => Act(l, sheet.Part)) ?? [])
        {
            if (act != null)
                click = act;
        }
        if (click != null)
        {
            var own2 = new XElement(click);
            own2.Element(A + "extLst")?.Remove();
            result.Add(own2);
        }
        if (LookOf(shape, sheet.Master) is var look && (look[OdfNs.Loext + "decorative"] == "true" || look[OdfNs.Draw + "decorative"] == "true"))
        {
            XNamespace adec = "http://schemas.microsoft.com/office/drawing/2017/decorative";
            result.Add(new XElement(A + "extLst", new XElement(A + "ext", new XAttribute("uri", "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"), new XElement(adec + "decorative", new XAttribute(XNamespace.Xmlns + "adec", adec.NamespaceName), new XAttribute("val", 1)))));
        }
        // In a text its own name for the picture has them (wp:docPr), but for one in a group.
        if (shape.Element(OdfNs.Draw + "image-map") != null && (!silent || leads != null || shape.Parent?.Name == OdfNs.Draw + "g"))
        {
            // The picture's own size, that of its frame where it cannot be read.
            var size = shape.Elements(OdfNs.Draw + "image").Select(document.Bytes).FirstOrDefault(b => b is { Length: > 0 }) is { } bytes && OdfPictures.Size(OdfPictures.Shown(bytes)) is { Width: > 0, Height: > 0 } own3
                ? own3 : (OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + "width")) ?? 0, OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + "height")) ?? 0);
            if (OdfAreas.Read(shape, size, leads ?? (href => Click(sheet.Part, href))) is { } areas)
            {
                if (result.Element(A + "extLst") is { } more)
                    more.Add(areas);
                else
                    result.Add(new XElement(A + "extLst", areas));
            }
        }
        return result;
    }

    /// <summary>What happens at a click on a shape, in PowerPoint's words.</summary>
    XElement? Act(XElement listener, string part)
    {
        var href = (string?)listener.Attribute(OdfNs.XLink + "href") ?? "";
        XElement Jump(string to) => new(A + "hlinkClick", new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://hlinkshowjump?jump=" + to));
        var result = (string?)listener.Attribute(OdfNs.Presentation + "action") switch
        {
            "previous-page" => Jump("previousslide"),
            "next-page" => Jump("nextslide"),
            "first-page" => Jump("firstslide"),
            "last-page" => Jump("lastslide"),
            "last-visited-page" => Jump("lastslideviewed"),
            "stop" => Jump("endshow"),
            "show" => href.Length > 0 ? Click(part, href) : null,
            "execute" when href.Length > 0 => new XElement(A + "hlinkClick", new XAttribute(R + "id", parts.Relate(part, "hyperlink", href, external: true)), new XAttribute("action", "ppaction://program")),
            "verb" => new XElement(A + "hlinkClick", new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://ole?verb=" + ((string?)listener.Attribute(OdfNs.Presentation + "verb") ?? "0"))),
            "sound" => new XElement(A + "hlinkClick", new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://noaction")),
            _ => null,
        };
        if (listener.Element(OdfNs.Presentation + "sound") is { } sound && document.Bytes(sound) is { } bytes)
        {
            result ??= new XElement(A + "hlinkClick", new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://noaction"));
            result.AddFirst(new XElement(A + "snd", new XAttribute(R + "embed", parts.Relate(part, "audio", parts.Media(bytes, "audio", "wav", "audio/x-wav"))), new XAttribute("name", Path.GetFileName((string?)sound.Attribute(OdfNs.XLink + "href") ?? "sound.wav"))));
        }
        return result;
    }

    /// <summary>A shape's place, geometry and paint (p:spPr).</summary>
    /// <param name="held">Whether it is a placeholder: what it does not have, those below it could have.</param>
    /// <param name="solid">The scene and the body of a shape with a depth.</param>
    /// <param name="lined">Whether such a shape has a line round its front all the same.</param>
    XElement Properties(Sheet sheet, OdfLook look, OdfPlace place, XElement geometry, string fill, string stroke, bool held, bool ends = false, (XElement Scene, XElement Solid)? solid = null, bool lined = false)
    {
        var paint = Paint(sheet);
        var result = new XElement(P + "spPr", place.Transform(), geometry);
        var filled = look[OdfNs.Loext + "fill-use-slide-background"] == "true" ? new XElement(A + "grpFill") : paint.Fill(look, place.Width, place.Height, fill);
        if (filled?.Name.LocalName == "grpFill")
        {
            // What lies behind all shapes shows through: the shape itself says so.
            filled = null;
            result.AddAnnotation(new Through());
        }
        if (filled != null && (held || filled.Name.LocalName != "noFill"))
            result.Add(filled);
        var line = solid != null && !lined && filled?.Name.LocalName is not (null or "noFill") ? null : paint.Line(look, stroke, ends);
        if (line != null && (held || line.Element(A + "noFill") == null))
            result.Add(line);
        if (paint.Effects(look) is { } effects)
            result.Add(effects);
        if (solid is var (scene, body))
            result.Add(scene, body);
        return result;
    }

    /// <summary>Marks the properties of a shape that shows the slide's background (p:sp/@useBgFill).</summary>
    sealed record Through;

    /// <summary>How the lines of a shape's words run as the paragraphs of its style say it; null where they do not.</summary>
    internal string? Runs(XElement shape, bool master) => (StyleOf(shape, master) is { } own ? LookOf(own, "paragraph")[OdfNs.Style + "writing-mode"] : null)
        ?? styles.Look("paragraph", Said(shape, "text-style-name"), "paragraph", master)[OdfNs.Style + "writing-mode"];

    /// <summary>The text of a shape with the way it stands in it (p:txBody).</summary>
    /// <param name="levels">What the text's placeholder says of its levels; null for a shape that is none.</param>
    /// <param name="usual">Whether a shape whose look says nothing of it grows with its text: "grow", or "none".</param>
    /// <param name="stands">Where a custom shape stands, with its turn and its mirrors.</param>
    XElement Body(XElement shape, Sheet sheet, (XElement Paragraph, XElement Run)[]? levels, string usual, OdfCustomShape? custom = null, (double Left, double Top, double Right, double Bottom) moved = default, OdfPlace stands = default)
    {
        var holder = shape.Element(OdfNs.Draw + "text-box") ?? shape;
        var look = LookOf(shape, sheet.Master);
        // The shapes of a text keep their words nowhere from their edges where nothing is said of it (measured with LibreOffice).
        var drawn = silent && !document.ByOffice;
        // Of the paddings only the four sides count there, not one for all.
        var strict = drawn || !document.ByOffice && !document.Ours;
        var sides = strict ? styles.Chain(StyleOf(shape, sheet.Master) ?? styles.Below).Append(styles.Default("graphic")).Select(s => s?.Element.Element(OdfNs.Style + "graphic-properties")).ToList() : [];
        string? Kept(string side) => strict ? sides.Select(s => (string?)s?.Attribute(OdfNs.Fo + ("padding-" + side))).FirstOrDefault(s => s != null) : look[OdfNs.Fo + ("padding-" + side)];
        // In our own files the room below the last paragraph of a text is among that of the shape.
        var rest = document.Ours && OdfUnits.Whole(look[Docx.Wml.W + "after"]) is { } ended ? ended / 20.0 : 0;
        // Words of a shape that are a frame of the text stand without regard to the line around it (measured with LibreOffice), where Word keeps them away by half its width.
        var apart = silent && !document.ByOffice && shape.Name.LocalName == "custom-shape" && StyleOf(shape, sheet.Master)?.Parent == "Frame";
        var edge = apart && look[OdfNs.Draw + "stroke"] != "none" ? Math.Max(0, OdfUnits.Points(look[OdfNs.Svg + "stroke-width"]) ?? 0) / 2 : 0;
        // The lines run as the shape says, else as the paragraphs of its style do.
        var ran = look[OdfNs.Loext + "writing-mode"] ?? look[OdfNs.Style + "writing-mode"];
        var runs = Runs(shape, sheet.Master);
        // LibreOffice (measured) turns lines with their letters in custom shapes alone, by a word of its own at the shape; that they run down while the letters stand is for the
        // paragraphs to say, and from the right to the left only. The words that are a frame of a text take either word from both.
        if (strict && !apart && !document.Ours)
            (ran, runs) = (custom != null && ran is "tb-rl90" or "bt-lr" ? ran : null, runs == "tb-lr" ? null : runs);
        var mode = ran ?? runs;
        var direction = mode switch { "tb-rl" or "tb" => "eaVert", "tb-lr" => "mongolianVert", "sideways-rl" or "tb-rl90" => "vert", "sideways-lr" or "bt-lr" => "vert270", _ => "horz" };
        var paddings = OdfShapeWriter.Sides(document.ByOffice ? null : direction, apart);
        XAttribute Inset(string name, double otherwise, double more)
        {
            var side = name == paddings.Left ? "left" : name == paddings.Top ? "top" : name == paddings.Right ? "right" : "bottom";
            return new(name, OdfUnits.Emu((OdfUnits.Points(Kept(side)) ?? (strict ? 0 : otherwise)) + more - edge));
        }
        // Frames of text break their lines whatever is said of it, but those that grow with their text; other shapes as they say. Office asks its own property alone.
        var frame = shape.Element(OdfNs.Draw + "text-box") != null;
        // Only frames and custom shapes break lines at all: the words of a rectangle or an ellipse run on (measured with LibreOffice).
        var loose = strict && !frame && custom != null && (look[OdfNs.Fo + "wrap-option"] ?? (document.ShapesBreakLines ? "wrap" : null)) != "wrap";
        var single = strict && !frame && custom == null || loose || (document.ByOffice || !frame ? look[OdfNs.Fo + "wrap-option"] == "no-wrap" : look[OdfNs.Draw + "auto-grow-width"] == "true");
        // How the lines stand in the block is the paragraphs' affair; where the block stands is said by Office's files as the first paragraph's.
        var (level, standing) = (look[OdfNs.Draw + "textarea-horizontal-align"], look[OdfNs.Draw + "textarea-vertical-align"]);
        // Lines that are not broken are a block as wide as the widest in the middle of a shape that grows with them, else each stands in the shape by itself.
        if (loose && !apart && direction == "horz" && level is null or "justify" && look[OdfNs.Draw + "auto-grow-height"] != "false")
            level = "center";
        var centered = !document.ByOffice && level == "center";
        var anchor = standing switch { "middle" => "ctr", "bottom" => "b", "justify" => "just", _ => "t" };
        // Of turned lines the first stands at the right, and that is where a text is said to stand that begins there: always in Office's files, elsewhere where the
        // lines run down without their letters being turned (measured with both).
        if (!apart && (document.ByOffice ? !silent && direction != "horz" : direction == "eaVert"))
            (anchor, centered) = (level switch { "center" => "ctr", "left" or "justify" => "b", _ => "t" }, standing == "middle");
        var warped = custom is { TextPath: true };
        var upright = custom is { Upright: true };
        // Words that are a frame of the text stand level whatever their shape does and whatever turn of their own the file says, as far from the upper left corner of the box
        // round it as they would from the shape's own (measured with LibreOffice). Word's level words have their room where it was before the turn, width and height changed
        // about its middle in a shape on its side.
        var flat = apart && !document.Ours;
        if (flat && Math.Abs(Math.IEEERemainder(stands.Turn, 360)) > 0.01)
        {
            var (from, above, to, below) = custom!.TextBox() ?? (0, 0, stands.Width, stands.Height);
            double Pad(string side) => OdfUnits.Points(Kept(side)) ?? 0;
            var (sin, cos) = Math.SinCos(stands.Turn * Math.PI / 180);
            var (dx, dy) = ((from + to - Math.Abs(stands.Width * cos) - Math.Abs(stands.Height * sin)) / 2, (above + below - Math.Abs(stands.Width * sin) - Math.Abs(stands.Height * cos)) / 2);
            var (wide, high) = (to - from, below - above);
            if ((stands.Turn % 180 + 180) % 180 is >= 45 and < 135)
            {
                var aside = Pad("left") + Pad("right") - Pad("top") - Pad("bottom");
                (wide, high) = (high + aside, wide - aside);
            }
            var (beside, over) = ((stands.Width - wide) / 2, (stands.Height - high) / 2);
            moved = (beside + dx - from + moved.Left, over + dy - above + moved.Top, beside - dx - stands.Width + to + moved.Right, over - dy - stands.Height + below + moved.Bottom);
            upright = true;
        }
        // The text's own turn is not mirrored with the shape (measured with LibreOffice); in DrawingML it goes the other way round in a shape that is mirrored once,
        // unless the text stands whatever its shape does.
        var turned = custom == null || flat ? 0 : upright ? custom.TextTurn + stands.Turn + (stands.FlipV ? 180 : 0) : stands.FlipH != stands.FlipV ? -custom.TextTurn : custom.TextTurn;
        var body = new XElement(A + "bodyPr",
            Math.Abs(turned % 360) > 0.01 ? new XAttribute("rot", (long)Math.Round(turned * 60000)) : null, upright ? new XAttribute("upright", 1) : null,
            !silent && look[OdfNs.Style + "overflow-behavior"] == "clip" ? new XAttribute("vertOverflow", "clip") : null,
            new XAttribute("vert", direction),
            new XAttribute("wrap", single && !warped ? "none" : "square"),
            Inset("lIns", 7.0866, moved.Left), Inset("tIns", 3.5433, moved.Top), Inset("rIns", 7.0866, moved.Right), Inset("bIns", 3.5433, moved.Bottom - rest),
            new XAttribute("anchor", anchor), new XAttribute("anchorCtr", centered ? 1 : 0));
        // Along lines that run down while their letters stand, the block stands as it is said to stand above or below.
        var along = direction == "eaVert" ? standing switch { "bottom" => "right", "middle" or "justify" => null, _ => "left" } : level;
        if (!document.ByOffice && !document.Ours && !warped && !apart && along is "left" or "right")
            body.Add(new XAttribute(Docx.Wml.Own + "block", along == "left" ? "l" : "r"));
        if (!document.ByOffice && !document.Ours && !warped && direction == "horz")
        {
            // Lines that do not break and are wider than their shape are a block as wide as the widest, from the shape's left on, or in its middle
            // where the shape itself is centered, whatever its paragraphs are (measured with LibreOffice: rectangles and custom shapes, in drawings,
            // on slides and in texts). A frame grows to both its sides with them.
            if (single && level is null or "justify")
                body.Add(new XAttribute(Docx.Wml.Own + "wide", frame || (styles.Look("paragraph", Said(shape, "text-style-name"), "paragraph", sheet.Master)[OdfNs.Fo + "text-align"]
                    ?? (StyleOf(shape, sheet.Master) is { } itself ? LookOf(itself, "paragraph")[OdfNs.Fo + "text-align"] : null)) == "center" ? "ctr" : "l"));
            // Lines higher than their shape stand out at both its ends or above it, as they are aligned. In packages, not in flat files, those of frames
            // and custom shapes that break lines begin at its top instead where their block stands at the left, in the middle or at the right and the
            // shape does not grow with them, which it does where nothing is said of it (measured with LibreOffice).
            if (anchor is "ctr" or "b")
                body.Add(new XAttribute(Docx.Wml.Own + "beyond", (frame || custom != null && !loose) && look[OdfNs.Draw + "auto-grow-height"] == "false" && look[OdfNs.Draw + "textarea-horizontal-align"] is "left" or "center" or "right" && document.Package is not { Flat: true } ? 0 : 1));
        }
        if (look.Child(OdfNs.Style + "columns") is { } columns && OdfUnits.Whole((string?)columns.Attribute(OdfNs.Fo + "column-count")) is > 1 and var count)
            body.Add(new XAttribute("numCol", Math.Min(count, 16)), new XAttribute("spcCol", OdfUnits.Emu(OdfUnits.Points((string?)columns.Attribute(OdfNs.Fo + "column-gap")) ?? 0)));
        if (warped)
            body.Add(custom!.Bent is { } bent ? new XElement(bent) : new XElement(A + "prstTxWarp", new XAttribute("prst", custom.Warp), new XElement(A + "avLst", custom.WarpValues().Select(v => new XElement(A + "gd", new XAttribute("name", v.Name), new XAttribute("fmla", "val " + v.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)))))));
        var shrinks = look[OdfNs.Style + "shrink-to-fit"] == "true" || look[OdfNs.Draw + "fit-to-size"] == "shrink-to-fit" || document.Ours && (string?)shape.Attribute(A + "normAutofit") == "1";
        // Turned words do not make their shape wider (LibreOffice makes it as high as they are wide then, which nobody means).
        var tall = (drawn || strict) && !frame && (custom == null || drawn && !apart && direction is "vert" or "vert270") ? false
            : look[OdfNs.Draw + "auto-grow-height"] is { } said ? said == "true" : usual == "grow" || strict && (frame || custom != null);
        if (look[OdfNs.Draw + "fit-to-size"] is "true" or "all" && !warped)
        {
            // Letters pulled to the size of their box: a warp that bends nothing does the same.
            body.Add(new XElement(A + "prstTxWarp", new XAttribute("prst", "textPlain"), new XElement(A + "avLst")));
            shrinks = false;
        }
        // LibreOffice fits a text anew whatever scale its file says (measured).
        var scale = !document.ByOffice && !document.Ours ? null : OdfUnits.Percent((string?)shape.Attribute(OdfNs.Loext + "fit-to-size-font-scale") ?? look[OdfNs.Loext + "fit-to-size-font-scale"] ?? look[OdfNs.Draw + "fit-to-size-font-scale"]);
        body.Add(shrinks ? new XElement(A + "normAutofit", scale is < 0.9995 and > 0.01 ? new XAttribute("fontScale", (long)Math.Round(scale.Value * 100000)) : null,
            (long?)shape.Attribute(A + "lnSpcReduction") is > 0 and <= 20000 and var closer ? new XAttribute("lnSpcReduction", closer) : null) : new XElement(A + (tall && !warped ? "spAutoFit" : "noAutofit")));
        // One that grows with its words does not become lower than this without them.
        if (!silent && tall && !warped && (frame || !strict) && OdfUnits.Points(look[OdfNs.Fo + "min-height"]) is > 0 and var lowest)
            body.Add(new XAttribute(Docx.Wml.Own + "least", OdfUnits.Emu(lowest)));
        if (!silent && strict && tall && !warped)
            body.AddAnnotation(new Growing(frame, level));
        var solid = custom?.Solid(look);
        if (warped && solid is var (scene, depth))
            body.Add(scene, depth);
        // Lines as high as the size alone says: the shape's own style or that of its text says so, not the paragraphs' (measured with LibreOffice).
        if (!silent && !document.ByOffice && !document.Ours
            && (Evenly(styles.Find("paragraph", Said(shape, "text-style-name"), sheet.Master)) ?? Evenly(StyleOf(shape, sheet.Master) ?? styles.Below)) == true)
            body.Add(EvenLines());

        if (silent)
        {
            if (drawn && !warped)
            {
                if (!HoldsFrame(shape, sheet.Master))
                    body.Add(new XAttribute(Docx.Wml.Own + "whole", 1));
                // One that holds a frame gets wider with a line that does not break, but not narrower.
                else if ((string?)body.Attribute("wrap") == "none")
                    body.Add(new XAttribute(Docx.Wml.Own + "leastWidth", OdfUnits.Emu(OdfPlace.Of(shape).Width)));
                // One of any form is as high as its words, higher or lower than it says it is, unless it has none (measured with LibreOffice).
                if (tall)
                    body.Add(new XAttribute(Docx.Wml.Own + "least", custom != null && !frame && holder.Elements().Any(e => e.Name.Namespace == OdfNs.Text && e.Value.Length > 0) ? 0 : OdfUnits.Emu(Math.Max(0, OdfPlace.Of(shape).Height))));
            }
            var spoken = new XElement(P + "txBody", body);
            spoken.AddAnnotation(new Speech(shape, holder));
            return spoken;
        }
        var ground = OwnGround(look) ?? sheet.Ground;
        var place = new TextPlace
        {
            Part = sheet.Part, Master = sheet.Master, Below = Below(shape, sheet.Master, sheet.Family), List = ListOf(shape, sheet.Master), Ground = ground, Page = sheet.Number, Field = sheet.Field,
            Known = level => (levels ?? common)[Math.Clamp(level, 0, 8)],
        };
        var paragraphs = text.Paragraphs(holder, place);
        if (warped)
        {
            // The letters are painted as the shape: with its filling and line.
            var paint = Paint(sheet);
            foreach (var run in paragraphs.Descendants().Where(r => r.Name == A + "rPr" || r.Name == A + "endParaRPr").ToList())
            {
                run.Elements(A + "solidFill").Remove();
                run.Elements(A + "ln").Remove();
                run.AddFirst(solid == null || custom!.Told ? paint.Line(look, "solid", ends: false) : null, paint.Fill(look, 100, 100, "solid"));
                run.SetAttributeValue("kern", null);
            }
        }
        // Paragraphs that effects call by their names.
        var at = 0;
        foreach (var paragraph in holder.Descendants(OdfNs.Text + "p").Concat(holder.Descendants(OdfNs.Text + "h")))
        {
            if (((string?)paragraph.Attribute(OdfNs.Xml + "id") ?? (string?)paragraph.Attribute(OdfNs.Text + "id")) is { } id)
                sheet.Paragraphs[id] = (0, at);
            at++;
        }
        return new XElement(P + "txBody", body, new XElement(A + "lstStyle"), paragraphs);
    }

    /// <summary>What the body of a text says whose lines are as high as the size of their letters alone makes them.</summary>
    static XElement EvenLines() => new(A + "extLst", new XElement(A + "ext", new XAttribute("uri", Pptx.TextRenderer.EvenLines),
        new XElement(Docx.Wml.Own + "even", new XAttribute(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName))));

    /// <summary>Whether a style makes lines as high as the size of their letters alone says; null where it says nothing of it.</summary>
    bool? Evenly(OdfStyle? style) => styles.Chain(style).Select(s => (string?)s.Element.Element(OdfNs.Style + "paragraph-properties")?.Attribute(OdfNs.Style + "font-independent-line-spacing"))
        .FirstOrDefault(s => s != null) is { } said ? said == "true" : null;

    /// <summary>
    /// The color a shape's own filling puts behind its text; null for none, or one that is seen through. In the files of other programs each filling counts
    /// as it looks on white paper: the mean of a gradient or a picture, the lines of a hatch (measured with LibreOffice).
    /// </summary>
    string? OwnGround(OdfLook look)
    {
        if (!document.ByOffice && !document.Ours)
        {
            var color = (look[OdfNs.Draw + "fill"] ?? "solid") switch
            {
                "solid" => OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) ?? "729FCF",
                "gradient" => Mean(new OdfPaint(document, _ => null).Fill(look, 100, 100)),
                "hatch" => OdfUnits.Color((string?)styles.Paint("hatch", look[OdfNs.Draw + "fill-hatch-name"])?.Attribute(OdfNs.Draw + "color")) ?? "000000",
                "bitmap" when styles.Paint("fill-image", look[OdfNs.Draw + "fill-image-name"]) is { } image && document.Bytes(image) is { } picture => OdfPixels.Mean(picture),
                "bitmap" when silent || apart => OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) ?? "729FCF",
                _ => null,
            };
            return color != null && OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) is < 1 and var opacity ? RgbColor.Mix(RgbColor.White, RgbColor.FromHex(color), Math.Max(0, opacity)).ToHex()[1..] : color;
        }
        switch (look[OdfNs.Draw + "fill"])
        {
            case "solid":
                return OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) is < 0.5 ? null : OdfUnits.Color(look[OdfNs.Draw + "fill-color"]);
            case "gradient":
                return Mean(new OdfPaint(document, _ => null).Fill(look, 100, 100));
            default:
                return null;
        }
    }

    /// <summary>Whether a shape says any text.</summary>
    static bool Speaks(XElement shape) => shape.Descendants(OdfNs.Text + "p").Any(p => p.Value.Length > 0 || p.HasElements);

    /// <summary>Remembers which shape a text's named paragraphs stand in.</summary>
    static XElement Known(XElement shape, Sheet sheet)
    {
        if (shape.Element(P + "spPr")?.Annotation<Through>() != null)
            shape.SetAttributeValue("useBgFill", 1);
        if ((uint?)shape.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("id") is { } id)
        {
            foreach (var (name, place) in sheet.Paragraphs.ToList())
            {
                if (place.Shape == 0)
                    sheet.Paragraphs[name] = (id, place.Paragraph);
            }
        }
        return shape;
    }

    IEnumerable<XElement> Frame(XElement frame, Sheet sheet, XElement? click)
    {
        var content = frame.Elements().FirstOrDefault(e => (e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Table) && e.Name.LocalName is "text-box" or "image" or "object" or "object-ole" or "table" or "plugin" or "floating-frame" or "applet");
        var kind = (string?)frame.Attribute(OdfNs.Presentation + "class");
        var holder = kind != null ? sheet.Holds?.Invoke(kind) : null;
        if (content == null || content.Name.LocalName == "text-box")
        {
            yield return Boxed(frame, sheet, click, holder);
            yield break;
        }
        // An empty place for a picture or chart is a placeholder that waits for one.
        if ((string?)frame.Attribute(OdfNs.Presentation + "placeholder") == "true")
        {
            if (holder != null)
                yield return Boxed(new XElement(frame.Name, frame.Attributes(), new XElement(OdfNs.Draw + "text-box")), sheet, click, holder);
            yield break;
        }
        var held = holder != null ? Held(holder) : null;
        switch (content.Name.LocalName)
        {
            case "table":
                yield return Table(frame, content, sheet, click, held);
                break;
            case "object" or "object-ole":
                foreach (var shape in Object(frame, content, sheet, click, held))
                    yield return shape;
                break;
            case "plugin":
                yield return Media(frame, content, sheet, click, held);
                break;
            default:
                if (Picture(frame, sheet, click, held) is { } picture)
                    yield return picture;
                break;
        }
    }

    /// <summary>A frame of text.</summary>
    XElement Boxed(XElement frame, Sheet sheet, XElement? click, Holder? holder)
    {
        var look = LookOf(frame, sheet.Master);
        var place = OdfPlace.Of(frame);
        var least = OdfUnits.Points(look[OdfNs.Fo + "min-height"]) ?? 0;
        if (place.Height <= 0 && least > 0)
            place = place with { Height = least };
        var radius = OdfUnits.Points((string?)frame.Element(OdfNs.Draw + "text-box")?.Attribute(OdfNs.Draw + "corner-radius") ?? Said(frame, "corner-radius") ?? look[OdfNs.Draw + "corner-radius"]) ?? 0;
        var geometry = radius > 0 && Math.Min(place.Width, place.Height) > 0 ? Preset("roundRect", ("adj", (long)Math.Clamp(radius * 100000 / Math.Min(place.Width, place.Height), 0, 50000))) : Preset("rect");
        var (fill, stroke) = LoneFrame(frame, sheet.Master) || !silent && !document.ByOffice && !document.Ours ? ("solid", "solid") : ("none", "none");
        var properties = Properties(sheet, look, place, geometry, fill, stroke, holder != null);
        // A placeholder where its layout has it needs no place of its own.
        if (holder != null && !sheet.Masters && holder.Place is { } usual && Near(usual, place))
        {
            properties.Element(A + "xfrm")!.Remove();
            properties.Element(A + "prstGeom")!.Remove();
        }
        var body = Body(frame, sheet, holder?.Levels, "grow", moved: radius > 0 && !document.ByOffice ? Moved(geometry, null, place) : default);
        if (sheet.Masters && holder?.Levels is { } levels)
            body.Element(A + "lstStyle")!.ReplaceWith(ListStyle(levels, BelowMaster(sheet, holder)));
        return Known(new XElement(P + "sp",
            new XElement(P + "nvSpPr", Named(frame, sheet, holder?.Type switch { null => "TextBox", "title" or "ctrTitle" => "Title", "subTitle" => "Subtitle", "dt" => "Date Placeholder", "ftr" => "Footer Placeholder", "sldNum" => "Slide Number Placeholder", _ => "Text Placeholder" }, click),
                new XElement(P + "cNvSpPr", holder == null ? new XAttribute("txBox", 1) : null, holder != null ? new XElement(A + "spLocks", new XAttribute("noGrp", 1)) : null), new XElement(P + "nvPr", holder != null ? Held(holder) : null)),
            properties, body), sheet);
    }

    static bool Near(OdfPlace a, OdfPlace b) => Math.Abs(a.X - b.X) < 0.05 && Math.Abs(a.Y - b.Y) < 0.05 && Math.Abs(a.Width - b.Width) < 0.05 && Math.Abs(a.Height - b.Height) < 0.05 && a.Turn == b.Turn && a.FlipH == b.FlipH && a.FlipV == b.FlipV;

    /// <summary>What a placeholder of a master or layout stands on: the master's text styles, or its placeholder of the same kind.</summary>
    (XElement Paragraph, XElement Run)[]? BelowMaster(Sheet sheet, Holder holder)
    {
        var master = masters.FirstOrDefault(m => m.Part == sheet.Part || m.Layouts.Any(l => l.Part == sheet.Part));
        if (master == null)
            return holder.Type == "body" ? holder.Levels : common;
        var type = holder.Type switch { "title" or "ctrTitle" => "title", "dt" or "ftr" or "sldNum" => holder.Type, _ => "body" };
        var known = master.Holders.FirstOrDefault(h => h.Type == type);
        return master.Part == sheet.Part && type is "dt" or "ftr" or "sldNum" ? common : known?.Levels ?? common;
    }

    static XElement Preset(string name, params (string Name, long Value)[] values) => new(A + "prstGeom", new XAttribute("prst", name),
        new XElement(A + "avLst", values.Select(v => new XElement(A + "gd", new XAttribute("name", v.Name), new XAttribute("fmla", "val " + v.Value.ToString(CultureInfo.InvariantCulture))))));

    /// <summary>A drawn shape: a named one, a custom one, or a path.</summary>
    XElement Drawn(XElement shape, Sheet sheet, XElement? click)
    {
        var look = LookOf(shape, sheet.Master);
        var place = OdfPlace.Of(shape);
        var (fill, stroke) = ("solid", "solid");
        var (geometry, name, ends) = (Preset("rect"), "Rectangle", false);
        OdfCustomShape? custom = null;
        var moved = default((double Left, double Top, double Right, double Bottom));
        var lean = OdfPlace.Lean(shape);
        switch (shape.Name.LocalName)
        {
            case "custom-shape":
                name = "Shape";
                if (shape.Element(OdfNs.Draw + "enhanced-geometry") is { } enhanced)
                {
                    custom = new OdfCustomShape(enhanced, place.Width, place.Height);
                    // The mirrors come after the turn, in DrawingML before it: a shape mirrored once turns the other way round there.
                    if (custom.FlipH != custom.FlipV)
                        place = place with { Turn = (360 - place.Turn) % 360 };
                    place = place with { FlipH = place.FlipH != custom.FlipH, FlipV = place.FlipV != custom.FlipV };
                    ends = true;
                    if (!custom.TextPath)
                    {
                        geometry = custom.Drawn();
                        if (!custom.Roomed && ((string?)geometry.Attribute("prst") != null || custom.TextBox() != null && custom.HasOriginal))
                        {
                            var box = custom.TextBox();
                            if (custom.Mirrored && box is var (l, t, r, b))
                                box = (place.Width - r, t, place.Width - l, b);
                            moved = Moved(geometry, box, place);
                            if (custom.Mirrored)
                                moved = (moved.Right, moved.Top, moved.Left, moved.Bottom);
                        }
                        if (custom.Mirrored)
                            (place, lean) = (place with { FlipH = !place.FlipH }, -lean);
                        if (custom.Over)
                            place = place with { Turn = (place.Turn + 180) % 360, FlipH = !place.FlipH, FlipV = !place.FlipV };
                    }
                }
                break;
            case "rect":
                var radius = OdfUnits.Points(Said(shape, "corner-radius") ?? (string?)shape.Attribute(OdfNs.Svg + "rx") ?? look[OdfNs.Draw + "corner-radius"]) ?? 0;
                if (radius > 0 && Math.Min(place.Width, place.Height) is > 0 and var side)
                {
                    geometry = Preset("roundRect", ("adj", (long)Math.Clamp(radius * 100000 / side, 0, 50000)));
                    moved = Moved(geometry, null, place);
                }
                break;
            case "ellipse" or "circle":
                name = "Ellipse";
                if (place.Width <= 0 && (OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + "r")) ?? OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + "rx"))) is { } rx)
                {
                    var ry = OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + "ry")) ?? rx;
                    place = new OdfPlace(Length(shape, "cx") - rx, Length(shape, "cy") - ry, 2 * rx, 2 * ry);
                }
                geometry = Round(shape, place, ref fill);
                ends = fill == "none";
                moved = Moved(geometry, null, place);
                break;
            case "regular-polygon":
                name = "Polygon";
                geometry = Regular(shape, place);
                break;
            case "caption":
                name = "Callout";
                var (tipX, tipY) = (OdfUnits.Points(Said(shape, "caption-point-x")) ?? 0, OdfUnits.Points(Said(shape, "caption-point-y")) ?? 0);
                if (place is { Width: > 0, Height: > 0 })
                {
                    var line = OdfCaption.Of(property => look[OdfNs.Draw + property]).Line(0, 0, place.Width, place.Height, (tipX, tipY));
                    long Share(double value, double whole) => (long)Math.Round(value * 100000 / whole);
                    geometry = Preset(line.Length > 2 ? "borderCallout2" : "borderCallout1",
                        [.. line.SelectMany((p, i) => new[] { ($"adj{(2 * i + 1).ToString(CultureInfo.InvariantCulture)}", Share(p.Y, place.Height)), ($"adj{(2 * i + 2).ToString(CultureInfo.InvariantCulture)}", Share(p.X, place.Width)) })]);
                }
                // DrawingML's line begins at the box, OpenDocument's at the tip.
                look = TurnedEnds(look);
                ends = true;
                break;
            default:
                name = "Freeform";
                (geometry, ends) = Outlined(shape, place, ref fill);
                break;
        }
        if (lean != 0 && custom is not { TextPath: true })
            (geometry, place) = Leaned(geometry, place, lean);
        var properties = custom is { TextPath: true } ? Properties(sheet, Bare(look), place, geometry, fill, stroke, held: false, ends) : Properties(sheet, look, place, geometry, fill, stroke, held: false, ends, custom?.Solid(look), custom is { Told: true });
        var (kind, held) = ((string?)shape.Attribute(OdfNs.Presentation + "class"), (Holder?)null);
        if (kind != null)
            held = sheet.Holds?.Invoke(kind);
        var body = Body(shape, sheet, held?.Levels, "none", custom, moved, place);
        if (sheet.Masters && held?.Levels is { } levels)
            body.Element(A + "lstStyle")?.ReplaceWith(ListStyle(levels, BelowMaster(sheet, held)));
        return Known(new XElement(P + "sp",
            new XElement(P + "nvSpPr", Named(shape, sheet, name, click), new XElement(P + "cNvSpPr", held != null ? new XElement(A + "spLocks", new XAttribute("noGrp", 1)) : null), new XElement(P + "nvPr", held != null ? Held(held) : null)),
            properties, body), sheet);
    }

    /// <summary>A look whose line begins where it ended.</summary>
    static OdfLook TurnedEnds(OdfLook look)
    {
        XName[] names = [.. new[] { "", "-width", "-center" }.SelectMany(part => new[] { OdfNs.Draw + ("marker-start" + part), OdfNs.Draw + ("marker-end" + part) })];
        return look.Without(names).With(new XElement(OdfNs.Style + "graphic-properties", names.Where(n => look[n] != null)
            .Select(n => new XAttribute(n.Namespace + (n.LocalName.Contains("start", StringComparison.Ordinal) ? n.LocalName.Replace("start", "end", StringComparison.Ordinal) : n.LocalName.Replace("end", "start", StringComparison.Ordinal)), look[n]!))));
    }

    static readonly XElement Nothing = new(OdfNs.Style + "graphic-properties", new XAttribute(OdfNs.Draw + "fill", "none"), new XAttribute(OdfNs.Draw + "stroke", "none"));

    static OdfLook Bare(OdfLook look) => look.With(Nothing);

    /// <summary>How far the text's box of DrawingML's preset stands off the one the file means, which the insets make up for.</summary>
    static (double Left, double Top, double Right, double Bottom) Moved(XElement geometry, (double Left, double Top, double Right, double Bottom)? wanted, OdfPlace place)
    {
        if (place.Width <= 0 || place.Height <= 0 || (geometry.Name.LocalName == "custGeom" ? GeometryDefinition.Parse(geometry) : PresetGeometries.Get((string?)geometry.Attribute("prst") ?? "")) is not { } preset)
            return default;
        var drawn = GeometryEvaluator.Evaluate(preset, OdfUnits.Emu(place.Width), OdfUnits.Emu(place.Height), Adjusted(geometry));
        var (left, top, right, bottom) = wanted ?? (0, 0, place.Width, place.Height);
        double Off(double meant, double pixels) => Math.Abs(meant - pixels * 0.75) < 0.75 ? 0 : meant - pixels * 0.75;
        return (Off(left, drawn.TextLeft), Off(top, drawn.TextTop), -Off(right, drawn.TextRight), -Off(bottom, drawn.TextBottom));
    }

    /// <summary>
    /// A shape that its transform leans, for which DrawingML has no word: its outline in a box as much wider, and the words in the middle of that, which do not lean (measured with LibreOffice).
    /// </summary>
    static (XElement Geometry, OdfPlace Place) Leaned(XElement geometry, OdfPlace place, double lean)
    {
        if (place.Width <= 0 || place.Height <= 0 || (geometry.Name.LocalName == "custGeom" ? GeometryDefinition.Parse(geometry) : PresetGeometries.Get((string?)geometry.Attribute("prst") ?? "")) is not { } definition)
            return (geometry, place);
        const double Pixel = 0.75;
        var drawn = GeometryEvaluator.Evaluate(definition, OdfUnits.Emu(place.Width), OdfUnits.Emu(place.Height), Adjusted(geometry));
        var more = Math.Abs(lean) * place.Height;
        var path = new OdfPath();
        foreach (var part in drawn.Paths)
        {
            path.Next();
            (path.Current.NoFill, path.Current.NoStroke, path.Current.Shade) = (part.Fill == "none", !part.Stroke, part.Fill is "none" or "norm" ? null : part.Fill);
            foreach (var (command, points) in OdfGeometryWriter.Steps(part.Segments))
            {
                var p = points.Select(point => (X: point.X * Pixel, Y: point.Y * Pixel)).ToArray();
                switch (command)
                {
                    case 'M':
                        path.Move(p[0].X, p[0].Y);
                        break;
                    case 'L':
                        path.Line(p[0].X, p[0].Y);
                        break;
                    case 'C':
                        path.Curve(p[0].X, p[0].Y, p[1].X, p[1].Y, p[2].X, p[2].Y);
                        break;
                    default:
                        path.Close();
                        break;
                }
            }
        }
        return (path.Custom(place.Width + more, place.Height, (x, y) => (x + lean * y + (lean < 0 ? more : 0), y),
            (drawn.TextLeft * Pixel + more / 2, drawn.TextTop * Pixel, drawn.TextRight * Pixel + more / 2, drawn.TextBottom * Pixel)), place with { X = place.X - more / 2, Width = place.Width + more });
    }

    static IEnumerable<Guide>? Adjusted(XElement geometry) => geometry.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide((string)g.Attribute("name")!, (string)g.Attribute("fmla")!));

    /// <summary>An ellipse, or the piece of one between two angles: a sector, a segment or an arc.</summary>
    static XElement Round(XElement shape, OdfPlace place, ref string fill)
    {
        var kind = Said(shape, "kind") ?? "full";
        var (start, end) = (OdfUnits.Degrees(Said(shape, "start-angle"), 1), OdfUnits.Degrees(Said(shape, "end-angle"), 1));
        if (kind == "full" || start == null && end == null)
            return Preset("ellipse");
        var (from, to) = (start ?? 0, end ?? 0);
        var sweep = ((to - from) % 360 + 360) % 360;
        if (sweep == 0)
            sweep = 360;
        var path = new OdfPath();
        var (rx, ry) = (place.Width / 2, place.Height / 2);
        // The line runs clockwise, from where the file's arc ends to where it starts: so stand the heads its two ends have (measured).
        path.Arc(rx, ry, rx, ry, -(from + sweep) * Math.PI / 180, sweep * Math.PI / 180, move: true);
        if (kind == "section")
            path.Line(rx, ry);
        if (kind is "section" or "cut")
            path.Close();
        else
        {
            path.Current.NoFill = true;
            fill = "none";
        }
        return path.Custom(place.Width, place.Height, (x, y) => (x, y));
    }

    static XElement Regular(XElement shape, OdfPlace place)
    {
        var corners = Math.Clamp(OdfUnits.Whole(Said(shape, "corners")) ?? 3, 3, 1000);
        var sharp = Said(shape, "concave") == "true" ? 1 - Math.Clamp(OdfUnits.Percent(Said(shape, "sharpness")) ?? 0.5, 0, 1) : 1;
        var points = Said(shape, "concave") == "true" ? corners * 2 : corners;
        var path = new OdfPath();
        for (var i = 0; i < points; i++)
        {
            var angle = i * 2 * Math.PI / points;
            var radius = i % 2 == 1 && points != corners ? sharp : 1;
            var (x, y) = (place.Width / 2 * (1 + radius * Math.Sin(angle)), place.Height / 2 * (1 - radius * Math.Cos(angle)));
            if (i == 0)
                path.Move(x, y);
            else
                path.Line(x, y);
        }
        path.Close();
        return path.Custom(place.Width, place.Height, (x, y) => (x, y));
    }

    /// <summary>A polygon, polyline or path in the coordinates of its view box.</summary>
    static (XElement Geometry, bool Open) Outlined(XElement shape, OdfPlace place, ref string fill)
    {
        OdfPath path;
        if (shape.Name.LocalName == "path")
            path = OdfPath.Svg((string?)shape.Attribute(OdfNs.Svg + "d") ?? "");
        else
        {
            path = new OdfPath();
            var points = OdfPath.Points(Said(shape, "points"));
            for (var i = 0; i < points.Count; i++)
            {
                if (i == 0)
                    path.Move(points[i].X, points[i].Y);
                else
                    path.Line(points[i].X, points[i].Y);
            }
            if (shape.Name.LocalName == "polygon")
                path.Close();
        }
        var open = path.Parts.All(p => p.Steps.All(s => s.Step != OdfPath.Step.Close));
        if (open)
        {
            foreach (var part in path.Parts)
                part.NoFill = true;
            fill = "none";
        }
        if (path.Parts.All(p => p.Steps.Count == 0))
            return (Preset("rect"), false);
        var box = ((string?)shape.Attribute(OdfNs.Svg + "viewBox") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(b => OdfUnits.Number(b) ?? 0).ToArray();
        if (box.Length != 4 || box[2] <= 0 && box[3] <= 0)
            box = path.Bounds() is var (l, t, r, b) ? [l, t, r - l, b - t] : [0, 0, 1, 1];
        var (x, y) = (box[2] > 0 ? place.Width / box[2] : 1, box[3] > 0 ? place.Height / box[3] : 1);
        return (path.Custom(place.Width, place.Height, (px, py) => ((px - box[0]) * x, (py - box[1]) * y)), open);
    }

    /// <summary>The place of a line between two points: from its start to its end, mirrored where it runs the other way.</summary>
    static OdfPlace Between(double x1, double y1, double x2, double y2) => new(Math.Min(x1, x2), Math.Min(y1, y2), Math.Abs(x2 - x1), Math.Abs(y2 - y1), 0, x2 < x1, y2 < y1);

    XElement Line(XElement line, Sheet sheet, XElement? click)
    {
        var look = LookOf(line, sheet.Master);
        var (x1, y1, x2, y2) = (Length(line, "x1"), Length(line, "y1"), Length(line, "x2"), Length(line, "y2"));
        if ((string?)line.Attribute(OdfNs.Draw + "transform") is { Length: > 0 } transform)
        {
            var matrix = OdfMatrix.Parse(transform);
            ((x1, y1), (x2, y2)) = (matrix.Apply(x1, y1), matrix.Apply(x2, y2));
        }
        var place = Between(x1, y1, x2, y2);
        if (Speaks(line))
        {
            // The words of a line run along it, from its start to its end (measured with LibreOffice).
            if (!document.ByOffice && !document.Ours)
            {
                var length = Math.Sqrt((x2 - x1) * (x2 - x1) + (y2 - y1) * (y2 - y1));
                place = new OdfPlace((x1 + x2 - length) / 2, (y1 + y2) / 2, length, 0, (Math.Atan2(y2 - y1, x2 - x1) * 180 / Math.PI + 360) % 360);
            }
            return Known(new XElement(P + "sp", new XElement(P + "nvSpPr", Named(line, sheet, "Line", click), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")),
                Properties(sheet, Unfilled(look), place, Preset("line"), "none", "solid", false, ends: true), Body(line, sheet, null, "none")), sheet);
        }
        return new XElement(P + "cxnSp", new XElement(P + "nvCxnSpPr", Named(line, sheet, "Line", click), new XElement(P + "cNvCxnSpPr"), new XElement(P + "nvPr")),
            Properties(sheet, Unfilled(look), place, Preset("line"), "none", "solid", false, ends: true));
    }

    static readonly XElement Empties = new(OdfNs.Style + "graphic-properties", new XAttribute(OdfNs.Draw + "fill", "none"));

    static OdfLook Unfilled(OdfLook look) => look.With(Empties);

    /// <summary>
    /// A dimension line: the line beside what it measures, its two guides, and the length written on it (its places and what counts where the file says
    /// nothing are measured with LibreOffice).
    /// </summary>
    XElement Measure(XElement measure, Sheet sheet, XElement? click)
    {
        var look = LookOf(measure, sheet.Master);
        var (x1, y1, x2, y2) = (Length(measure, "x1"), Length(measure, "y1"), Length(measure, "x2"), Length(measure, "y2"));
        var length = Math.Sqrt((x2 - x1) * (x2 - x1) + (y2 - y1) * (y2 - y1));
        var (ux, uy) = length > 0 ? ((x2 - x1) / length, (y2 - y1) / length) : (1, 0);
        // Beside the line on its left hand, seen from its start, or on the other side of it.
        var side = look[OdfNs.Draw + "placing"] == "below" ? -1 : 1;
        // Where nothing is said they are 8, 2 and 1 millimeters, which LibreOffice takes for twips in texts.
        var usual = 72 / 25.4 * (silent ? 2540.0 / 1440 : 1);
        double Told(string name, double millimeters) => side * (OdfUnits.Points(look[OdfNs.Draw + name]) ?? millimeters * usual);
        var (off, over, gap) = (Told("line-distance", 8), Told("guide-overhang", 2), Told("guide-distance", 1));
        var (nx, ny) = (uy, -ux);
        (double X, double Y) At(double x, double y, double way) => (x + nx * way, y + ny * way);
        var plain = Unfilled(look);
        XElement Stroke((double X, double Y) a, (double X, double Y) b, bool ends) => new(P + "cxnSp",
            new XElement(P + "nvCxnSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", "Line")), new XElement(P + "cNvCxnSpPr"), new XElement(P + "nvPr")),
            Properties(sheet, plain, Between(a.X, a.Y, b.X, b.Y), Preset("line"), "none", "solid", false, ends));
        var names = Named(measure, sheet, "Dimension Line", click);
        var from = At(x1, y1, off);

        // The measure stands as fields in the text, which hold it as its program showed it. A line without a text shows it as well.
        var letters = Below(measure, sheet.Master, "")(0).Text;
        var told = string.Join('\n', measure.Elements(OdfNs.Text + "p").Select(p => p.Value)).Trim();
        var words = told.Length > 0 ? Body(measure, sheet, null, "none") : null;
        if (words == null)
        {
            var unit = look[OdfNs.Draw + "unit"] is { } named and not "automatic" ? named : silent ? "mm" : "cm";
            var size = unit switch { "mm" => 25.4 / 72, "m" => 0.0254 / 72, "km" => 0.0000254 / 72, "pt" => 1.0, "pc" => 1 / 12.0, "inch" or "in" => 1 / 72.0, "ft" => 1 / 864.0, "mi" => 1 / 864.0 / 5280, _ => 2.54 / 72 };
            told = Math.Round(length * size, Math.Clamp(OdfUnits.Whole(look[OdfNs.Draw + "decimal-places"]) ?? 2, 0, 9)).ToString(CultureInfo.InvariantCulture) + (look[OdfNs.Draw + "show-unit"] == "true" ? " " + unit : "");
            words = new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "r", OdfText.Less(text.Run(A + "rPr", letters, sheet.Ground), common[0].Run), new XElement(A + "t", told))));
        }
        var high = (double?)words.Descendants(A + "rPr").Select(r => r.Attribute("sz")).FirstOrDefault(z => z != null) / 100 ?? OdfUnits.Points(letters[OdfNs.Fo + "font-size"]) ?? (silent ? 12 : 18);
        var estimated = told.Split('\n').Max(line => line.Length) * high / 2;
        var tall = Math.Max(1, measure.Elements(OdfNs.Text + "p").Count() + measure.Descendants(OdfNs.Text + "line-break").Count()) * high * 1.17;

        // They run along the line so that they are read from the left or from below, about its middle, or beside it where they are longer.
        var across = look[OdfNs.Draw + "parallel"] == "true";
        var turn = (Math.Atan2(uy, ux) * 180 / Math.PI + (across ? 270 : 360)) % 360;
        var turned = turn is > 45.5 and < 224.5;
        if (turned)
            turn = (turn + 180) % 360;
        // What stands around them turns with them.
        var body = words.Element(A + "bodyPr")!;
        double Room(string name) => ((double?)body.Attribute(name) ?? 0) / 12700;
        var (left, top, right, bottom) = turned ? (Room("rIns"), Room("bIns"), Room("lIns"), Room("tIns")) : (Room("lIns"), Room("tIns"), Room("rIns"), Room("bIns"));
        var beside = across ? 0 : look[OdfNs.Draw + "measure-align"] switch { "left-outside" => -1, "right-outside" => 1, "inside" => 0, _ => estimated + left + right > length ? -1 : 0 };
        var wide = beside == 0 && !across ? Math.Max(length, 1) : estimated + left + right;
        tall += top + bottom;
        // Above the line, as they are read, its letters stand on it; below it they hang from it.
        var align = look[OdfNs.Draw + "measure-vertical-align"];
        var above = align != "below" ^ (side < 0 && !turned);
        var shift = align == "center" ? 0 : above ? tall / 2 - 0.212 * high : (silent ? 0.24 : 0.176) * high - tall / 2;
        var (upX, upY) = (Math.Sin(turn * Math.PI / 180), -Math.Cos(turn * Math.PI / 180));
        var along = beside == 0 ? length / 2 : beside < 0 ? -wide / 2 : length + wide / 2;
        (double X, double Y) On(double way) => (from.X + ux * way, from.Y + uy * way);
        // The line goes on below words beside it, and ends before words that stand on it.
        var shapes = new List<XElement>();
        if (align == "center" && beside == 0 && !across && wide > estimated)
            shapes.AddRange([Stroke(from, On((length - estimated) / 2), true), Stroke(On(length), On((length + estimated) / 2), true)]);
        else
            shapes.Add(Stroke(from, On(length), true));
        if (beside != 0 && align != "center" && !across)
            shapes.Add(Stroke(On(beside < 0 ? -wide : length), On(beside < 0 ? 0 : length + wide), false));
        shapes.AddRange([Stroke(At(x1, y1, gap - Told("start-guide", 0)), At(x1, y1, off + over), false), Stroke(At(x2, y2, gap - Told("end-guide", 0)), At(x2, y2, off + over), false)]);

        var (mx, my) = On(along);
        (mx, my) = across ? (mx + side * nx * wide / 2, my + side * ny * wide / 2) : (mx + upX * shift, my + upY * shift);
        body.ReplaceWith(new XElement(A + "bodyPr", new XAttribute("wrap", "none"), new XAttribute("lIns", OdfUnits.Emu(left)), new XAttribute("tIns", OdfUnits.Emu(top)), new XAttribute("rIns", OdfUnits.Emu(right)), new XAttribute("bIns", OdfUnits.Emu(bottom)),
            new XAttribute("anchor", align == "center" || across ? "ctr" : above ? "b" : "t"), new XAttribute("anchorCtr", beside == 0 && !across ? 1 : 0),
            across ? new XAttribute(Docx.Wml.Own + "block", side < 0 ^ turned ? "r" : "l") : beside == 0 ? null : new XAttribute(Docx.Wml.Own + "block", beside < 0 ^ turned ? "r" : "l")));
        // A block as wide as its longest line stands there, whatever indents its paragraphs have.
        foreach (var lines in words.Elements(A + "p").Elements(A + "pPr"))
        {
            lines.SetAttributeValue("marL", 0);
            lines.SetAttributeValue("marR", null);
            lines.SetAttributeValue("indent", 0);
        }
        shapes.Add(new XElement(P + "sp", new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", "Dimension")), new XElement(P + "cNvSpPr", new XAttribute("txBox", 1)), new XElement(P + "nvPr")),
            new XElement(P + "spPr", new OdfPlace(mx - wide / 2, my - tall / 2, wide, tall, turn).Transform(), Preset("rect")), words));
        return Grouped(names, shapes);
    }

    XElement? Group(XElement group, Sheet sheet, XElement? click)
    {
        var names = Named(group, sheet, "Group", click);
        // What our own files have in it only for the room it takes in its line is none of its shapes.
        var room = group.Elements().FirstOrDefault(e => e.Attribute(Docx.Wml.Own + "extent") != null);
        var shapes = Shapes(group.Elements().Where(e => e != room), sheet, null).ToList();
        return shapes.Count == 0 ? null : Grouped(names, shapes, room != null ? OdfPlace.Of(room) : null);
    }

    /// <summary>Shapes as one group, whose box is the one around them, or a larger one that is given.</summary>
    static XElement Grouped(XElement names, List<XElement> shapes, OdfPlace? room = null)
    {
        var (left, top, right, bottom) = room is { } whole
            ? (whole.X * OdfUnits.EmuPerPoint, whole.Y * OdfUnits.EmuPerPoint, (whole.X + whole.Width) * OdfUnits.EmuPerPoint, (whole.Y + whole.Height) * OdfUnits.EmuPerPoint)
            : (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (var shape in shapes)
        {
            if (((shape.Element(P + "spPr") ?? shape.Element(P + "grpSpPr"))?.Element(A + "xfrm") ?? shape.Element(P + "xfrm")) is not { } transform)
                continue;
            double Number(string element, string name) => (double?)transform.Element(A + element)?.Attribute(name) ?? 0;
            var place = new OdfPlace(Number("off", "x"), Number("off", "y"), Number("ext", "cx"), Number("ext", "cy"), ((double?)transform.Attribute("rot") ?? 0) / 60000);
            var (l, t, r, b) = place.Bounds;
            (left, top, right, bottom) = (Math.Min(left, l), Math.Min(top, t), Math.Max(right, r), Math.Max(bottom, b));
        }
        if (left > right)
            (left, top, right, bottom) = (0, 0, 0, 0);
        XElement Pair(string name, string x, string y, double a, double b) => new(A + name, new XAttribute(x, (long)Math.Round(a)), new XAttribute(y, (long)Math.Round(b)));
        return new XElement(P + "grpSp", new XElement(P + "nvGrpSpPr", names, new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
            new XElement(P + "grpSpPr", new XElement(A + "xfrm", Pair("off", "x", "y", left, top), Pair("ext", "cx", "cy", right - left, bottom - top), Pair("chOff", "x", "y", left, top), Pair("chExt", "cx", "cy", right - left, bottom - top))), shapes);
    }

    /// <summary>The picture of a frame: the first of its images Office shows, a drawing with the plain picture beside it as its stand-in.</summary>
    XElement? Picture(XElement frame, Sheet sheet, XElement? click, XElement? held, XElement? media = null, OdfPlace? where = null)
    {
        var place = where ?? OdfPlace.Of(frame);
        var look = LookOf(frame, sheet.Master);
        // One whose style names no other, or one that is not there, has only the line, the filling and the shadow this says itself, where shapes
        // have those of the usual style (measured with LibreOffice).
        if (!silent && !document.ByOffice && !document.Ours && StyleOf(frame, sheet.Master) is var alone and not { Automatic: false } && (alone == null || styles.Find(alone.Family, alone.Parent, sheet.Master) == null))
            look = alone == null ? OdfLook.Empty : styles.Over(OdfLook.Empty, alone, "graphic");
        if (look[OdfNs.Style + "mirror"] is { } mirror)
        {
            if (mirror.Contains("horizontal", StringComparison.Ordinal))
                place = place with { FlipH = !place.FlipH };
            if (mirror.Contains("vertical", StringComparison.Ordinal))
                place = place with { FlipV = !place.FlipV };
        }
        var (id, vector, bytes) = Image(frame, sheet);
        if (id == null && media != null)
            id = parts.Picture(sheet.Part, Poster(media.Elements().Any(e => e.Name.LocalName == "audioFile")));
        var link = id == null && media == null ? document.Outside((string?)frame.Element(OdfNs.Draw + "image")?.Attribute(OdfNs.XLink + "href")) : null;
        var quiet = !document.ByOffice && !document.Ours;
        if (id == null && media == null && link == null)
        {
            if (Speaks(frame) || click != null)
                return Drawn(new XElement(OdfNs.Draw + "rect", frame.Attributes(), frame.Elements().Where(e => e.Name.Namespace == OdfNs.Text), frame.Elements(OdfNs.Draw + "image").Elements(OdfNs.Text + "p")), sheet, click);
            // An object that has no picture, or that the file lacks, takes its room on the pages of LibreOffice, too.
            var (image, content) = (frame.Element(OdfNs.Draw + "image"), frame.Element(OdfNs.Draw + "object"));
            var lost = quiet && content != null && document.Object(content) is not { Kind: OdfKind.Chart or OdfKind.Formula };
            if (held != null || !lost && (image == null || content != null) || (string?)frame.Attribute(OdfNs.Presentation + "placeholder") == "true")
                return null;
            // A picture that is not there keeps its room, thin lines around it. LibreOffice prints these only of a frame of a text whose picture should be in the file (measured with 26.8).
            var lines = quiet && !(silent && frame.Parent?.Name != OdfNs.Draw + "g" && OwnFrame(frame, sheet.Master) && !lost && (string?)image?.Attribute(OdfNs.XLink + "href") is { Length: > 0 })
                ? new XElement(A + "noFill") : new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "808080")));
            return new XElement(P + "sp", new XElement(P + "nvSpPr", Named(frame, sheet, "Picture", click), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")), new XElement(P + "spPr", place.Transform(), Preset("rect"), new XElement(A + "noFill"),
                new XElement(A + "ln", new XAttribute("w", 1270), lines)));
        }
        var blip = new XElement(A + "blip", id != null ? new XAttribute(R + "embed", id) : link != null ? new XAttribute(R + "link", parts.Relate(sheet.Part, "image", link, external: true)) : null,
            id == null && link != null && quiet ? new XAttribute(Docx.Wml.Own + "unsigned", 1) : null, OdfPaint.Tones(look));
        if (vector != null)
            blip.Add(OdfPictures.Vector(vector));
        if (media == null && Speaks(frame))
        {
            // A picture with a text over it: a shape that is filled with the picture.
            var written = Drawn(new XElement(OdfNs.Draw + "rect", frame.Attributes(), frame.Elements().Where(e => e.Name.Namespace != OdfNs.Draw), frame.Elements(OdfNs.Draw + "image").Elements(OdfNs.Text + "p")), sheet, click);
            var (properties, painted) = (written.Element(P + "spPr")!, Paint(sheet));
            properties.Elements().Where(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill" or "blipFill" or "noFill" or "ln" or "effectLst").Remove();
            properties.Element(A + "prstGeom")!.AddAfterSelf(new XElement(A + "blipFill", new XAttribute("rotWithShape", 1), blip, bytes != null ? OdfPaint.Clip(look, bytes) : null, new XElement(A + "stretch", new XElement(A + "fillRect"))),
                painted.Line(look, "none", ends: false), painted.Effects(look));
            return written;
        }
        var paint = Paint(sheet);
        var line = paint.Line(look, "none", ends: false);
        var fill = paint.Fill(look, place.Width, place.Height);
        return new XElement(P + "pic", new XElement(P + "nvPicPr", Named(frame, sheet, "Picture", click), new XElement(P + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", 1))), new XElement(P + "nvPr", held, media)),
            new XElement(P + "blipFill", blip, bytes != null ? OdfPaint.Clip(look, bytes) : null, new XElement(A + "stretch", new XElement(A + "fillRect"))),
            new XElement(P + "spPr", place.Transform(), Preset("rect"), fill?.Name.LocalName == "noFill" ? null : fill, line?.Element(A + "noFill") != null ? null : line, paint.Effects(look)));
    }

    /// <summary>The relationships of a frame's picture: the plain picture's and the drawing's (SVG), and the bytes of the one shown.</summary>
    (string? Id, string? Vector, byte[]? Bytes) Image(XElement frame, Sheet sheet)
    {
        string? id = null, vector = null;
        byte[]? shown = null;
        foreach (var image in frame.Elements(OdfNs.Draw + "image"))
        {
            if (document.Bytes(image) is not { Length: > 0 } bytes)
                continue;
            bytes = OdfPictures.Shown(bytes);
            var (ending, _) = OfficeParts.Kind(bytes);
            if (ending == "svg" && vector == null)
            {
                vector = parts.Picture(sheet.Part, bytes);
                shown ??= bytes;
            }
            else if (ending != null && ending != "svg" && id == null)
            {
                id = parts.Picture(sheet.Part, bytes);
                shown ??= bytes;
            }
        }
        // A drawing alone is its own stand-in.
        return (id ?? vector, vector, shown);
    }

    /// <summary>A film or sound, with the picture it shows before it runs.</summary>
    XElement Media(XElement frame, XElement plugin, Sheet sheet, XElement? click, XElement? held)
    {
        var type = Said(plugin, "mime-type") ?? "";
        var href = (string?)plugin.Attribute(OdfNs.XLink + "href") ?? "";
        var ending = Path.GetExtension(href).TrimStart('.').ToLowerInvariant();
        var sound = type.StartsWith("audio/", StringComparison.Ordinal) || ending is "mp3" or "wav" or "ogg" or "wma" or "m4a" or "aac" or "flac" or "mid" or "au" or "aiff";
        // A solid is no film: PowerPoint opens no deck that calls one that. Its picture stands for it.
        var solid = type.StartsWith("model/", StringComparison.Ordinal) || ending is "json" or "gltf" or "glb" or "dae" or "kmz";
        XElement? media = null;
        if (!solid && document.Bytes(plugin) is { } bytes)
        {
            if (!type.Contains('/', StringComparison.Ordinal) || type.StartsWith("application/", StringComparison.Ordinal))
                type = (sound ? "audio/" : "video/") + (ending switch { "mp3" => "mpeg", "avi" => "avi", "wmv" => "x-ms-wmv", "mov" => "quicktime", "" => "mp4", _ => ending });
            var part = parts.Media(bytes, "media", ending.Length is > 0 and < 6 ? ending : sound ? "mp3" : "mp4", type);
            var link = parts.Relate(sheet.Part, sound ? "audio" : "video", part);
            var embed = parts.Relate(sheet.Part, "http://schemas.microsoft.com/office/2007/relationships/media", part);
            XNamespace p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
            media = new XElement(P + "media", new XElement(A + (sound ? "audioFile" : "videoFile"), new XAttribute(R + "link", link)),
                new XElement(P + "extLst", new XElement(P + "ext", new XAttribute("uri", "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"), new XElement(p14 + "media", new XAttribute(XNamespace.Xmlns + "p14", p14.NamespaceName), new XAttribute(R + "embed", embed)))));
        }
        else if (!solid && Uri.TryCreate(href, UriKind.Absolute, out _))
            media = new XElement(P + "media", new XElement(A + (sound ? "audioFile" : "videoFile"), new XAttribute(R + "link", parts.Relate(sheet.Part, sound ? "audio" : "video", href, external: true))));
        var picture = Picture(frame, sheet, click ?? (media != null ? new XElement(A + "hlinkClick", new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://media")) : null), held, media)
            ?? Boxed(new XElement(frame.Name, frame.Attributes()), sheet, click, null);
        // What stands for the two in the picture's own properties.
        foreach (var wrapper in picture.Descendants(P + "media").ToList())
            wrapper.ReplaceWith(wrapper.Nodes());
        string? Says(string name) => plugin.Elements(OdfNs.Draw + "param").Where(p => Said(p, "name") == name).Select(p => Said(p, "value")).FirstOrDefault();
        if (media != null && (uint?)picture.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("id") is { } number)
            sheet.Media.Add(new OdfTimeline.Medium(number, sound, Says("Loop") == "true", Says("Mute") == "true", OdfTimeline.Volume(OdfUnits.Number(Says("VolumeDB")) ?? 0)));
        return picture;
    }

    /// <summary>
    /// What stands for a film or sound that brings no picture: a dark screen with the sign to start it, or a loudspeaker.
    /// </summary>
    static byte[] Poster(bool sound)
    {
        var (width, height) = sound ? (240, 240) : (320, 180);
        var pixels = new byte[width * height * 4];
        // Four by four points in each pixel, for smooth edges.
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                var hit = 0;
                for (var i = 0; i < 16; i++)
                {
                    var (px, py) = ((x + (i % 4 + 0.5) / 4 - width / 2.0) / 60, (y + (i / 4 + 0.5) / 4 - height / 2.0) / 60);
                    hit += (sound ? Speaker(px, py) : px > -0.45 && Math.Abs(py) < (0.75 - px) / 2) ? 1 : 0;
                }
                var at = (y * width + x) * 4;
                byte Mixed(int ground, int sign) => (byte)(ground + (sign - ground) * hit / 16);
                (pixels[at], pixels[at + 1], pixels[at + 2], pixels[at + 3]) = sound ? ((byte)0x59, (byte)0x59, (byte)0x59, (byte)(hit * 255 / 16)) : (Mixed(0x1F, 0xE6), Mixed(0x1F, 0xE6), Mixed(0x1F, 0xE6), (byte)255);
            }
        }
        return Metafiles.Png.Encode(width, height, pixels);

        static bool Speaker(double x, double y)
        {
            // Its body and cone, and two waves before it.
            if (x is > -1.4 and < -0.8 && Math.Abs(y) < 0.45 || x is >= -0.8 and < -0.1 && Math.Abs(y) < 0.45 + (x + 0.8) * 1.0)
                return true;
            var far = Math.Sqrt((x + 0.1) * (x + 0.1) + y * y);
            return x > 0.1 && Math.Abs(y) < (x + 0.1) * 0.9 && (far is > 0.62 and < 0.78 || far is > 1.05 and < 1.21);
        }
    }
}
