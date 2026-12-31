using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// A text box's text as laid out in its box: its lines from the top inset (each from the left inset), the fills and
/// strokes of its paragraphs and tables, how far down the box's anchor moves them, its direction (wps:bodyPr/@vert,
/// null for horizontal text) and the box's insets.
/// </summary>
public sealed record BoxText(List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, double Offset, string? Vertical,
    (double L, double T, double R, double B) Insets)
{
    /// <summary>
    /// How far in from the shape's sides Word cuts the text (see TextBoxLayout.Clip); null where it is not cut.
    /// </summary>
    public (double Left, double Top, double Right, double Bottom)? Clip { get; init; }

    /// <summary>The light in the scene of the box's body (a:scene3d of wps:bodyPr), which falls on the 3D text in it.</summary>
    internal XElement? Light { get; init; }

    /// <summary>What is left free along the lines before the block they make and behind it (see TextRenderer.Across), which their places hold already.</summary>
    internal (double Before, double Behind) Free { get; init; }

    /// <summary>
    /// Whether the text's lines or fills reach above or below where Word cuts it in a shape <paramref name="height"/>
    /// high (see Clip), or their room beyond its sides: only such text is cut, a box whose text fits is drawn as it is.
    /// </summary>
    public bool Overflows(double height)
    {
        if (Clip is not (var left, var top, var right, var bottom))
            return false;
        if (Insets.L < left - 0.01 || Insets.R < right - 0.01)
            return true;
        // The cut in the lines' room, which starts at the top inset and the text's offset from it.
        var (from, to) = (top - Insets.T - Offset - 0.01, height - bottom - Insets.T - Offset + 0.01);
        return Lines.Any(p => p.Top < from || p.Top + p.Line.Height > to) || Fills.Any(f => f.Y < from || f.Y + f.Height > to)
            || Strokes.Any(s => Math.Min(s.Y1, s.Y2) - s.Width / 2 < from || Math.Max(s.Y1, s.Y2) + s.Width / 2 > to);
    }
}

/// <summary>
/// The text boxes of drawings laid out (catalog: drawing.textBoxes): their shapes sized to their text, their text in
/// them; the paginator fits shapes before text wraps around them, a page's boxes are laid out before the page is drawn
/// (PageRenderer.LayBoxes), in the order its drawing takes them.
/// </summary>
public sealed class TextBoxLayout(DocumentContext context, TableLayout blocks, Drawings? drawings)
{
    /// <summary>
    /// The text of linked text boxes that did not fit the boxes before, by the story's id and the next box's place: the
    /// paragraph it goes on in from the first line the box before had no room for, then the blocks after it.
    /// </summary>
    readonly Dictionary<(string Id, int Seq), List<Block>> continued = [];

    /// <summary>
    /// A text box's shape sized to its text (measured with docx/local/textboxes): a shape that resizes to fit
    /// (a:spAutoFit) as high as its text and insets, a box that does not wrap (wrap none) as wide as its longest
    /// line and insets.
    /// </summary>
    public PlacedDrawing Fitted(PlacedDrawing drawing, List<Block> text, XElement body, XElement? shape, PageBox page, TextSettings settings) =>
        FitToText(drawing, text, body, shape, page, blocks, settings, context.Theme);

    /// <summary>
    /// A group whose text boxes resize to their text (a:spAutoFit) with those shapes as high as their text and insets,
    /// their tops kept (LibreOffice's extras-ooxmlexport/groupshape-theme-font: a box saved 127.3 pt high fits its text,
    /// 66.45 pt); the drawing's copy, the document's model untouched.
    /// </summary>
    public PlacedDrawing FittedChildren(PlacedDrawing drawing, PageBox page, TextSettings settings)
    {
        drawing = AsHigh(drawing);
        if (!drawing.ChildText!.Any(c => c.Text.Count > 0 && c.Shape.Element(Drawings.Wps + "bodyPr") is { } b && Grows(b) && !Vertical(b)))
            return drawing;
        var clone = new XElement(drawing.Drawing);
        var originals = drawing.Drawing.Descendants(Drawings.Wps + "wsp").ToList();
        var copies = clone.Descendants(Drawings.Wps + "wsp").ToList();
        var children = new List<(XElement Shape, List<Block> Text)>();
        var fits = new List<(XElement Copy, XElement Original, List<Block> Text, XElement Body)>();
        var resized = false;
        foreach (var (child, text) in drawing.ChildText!)
        {
            var index = originals.IndexOf(child);
            if (index < 0 || index >= copies.Count)
                return drawing;
            var copy = copies[index];
            children.Add((copy, text));
            if (text.Count == 0 || child.Element(Drawings.Wps + "bodyPr") is not { } body || !Grows(body) || Vertical(body)
                || Drawings.ChildRect(drawing.Drawing, child, drawing.X, drawing.Y, drawing.Width, drawing.Height) is not { H: > 0 } rect
                || copy.Element(Drawings.Wps + "spPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext") is not { } ext
                || !double.TryParse((string?)ext.Attribute("cy"), NumberStyles.Float, CultureInfo.InvariantCulture, out var cy) || cy <= 0)
                continue;
            var fitted = FitToText(new PlacedDrawing(child, drawing.Part, rect.X, rect.Y, rect.W, rect.H), text, body, child, page, blocks, settings, context.Theme);
            var height = (long)Math.Round(fitted.Height * cy / rect.H);
            resized |= height != (long)Math.Round(cy);
            fits.Add((copy, child, text, body));
            ext.SetAttributeValue("cy", height);
        }
        var placed = drawing with { Drawing = clone, ChildText = children };
        return resized && drawing.Drawing.Attribute(Vml.Source) != null ? Stretched(placed, fits, page, settings) ?? placed : placed;
    }

    /// <summary>The group a frame of an OpenDocument text is with what stands in its text, where it grows with that; null for other drawings.</summary>
    static XElement? Growing(XElement drawing) =>
        drawing.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Drawings.Wpg + "wgp") is { } group && group.Attribute(Wml.Own + "grows") != null ? group : null;

    /// <summary>
    /// How high a frame of an OpenDocument text with drawings in its text is with that text, as LibreOffice shows it whatever height the
    /// file gives it: the group it became is that high, its other members in their places. Null for other drawings.
    /// </summary>
    /// <param name="children">The texts of the group's boxes.</param>
    /// <param name="fields">What the page's fields in the frame say.</param>
    public static double? GroupHeight(XElement drawing, string part, IReadOnlyList<(XElement Shape, List<Block> Text)>? children, double width, double height, PageFields fields,
        TableLayout blocks, TextSettings settings, Drawing.Theme? theme)
    {
        if (Growing(drawing) is not { } group)
            return null;
        foreach (var (shape, text) in children ?? [])
        {
            if (shape.Parent == group && text.Count > 0 && shape.Element(Drawings.Wps + "bodyPr") is { } body && body.Attribute(Wml.Own + "least") != null)
                return FitToText(new PlacedDrawing(shape, part, 0, 0, width, height), text, body, shape, fields, blocks, settings, theme).Height;
        }
        return null;
    }

    /// <summary>Such a group as high as it is placed: its members keep their size and their place from its top.</summary>
    static PlacedDrawing AsHigh(PlacedDrawing drawing)
    {
        if (Growing(drawing.Drawing) is not { } group || drawing.ChildText == null)
            return drawing;
        var clone = new XElement(drawing.Drawing);
        var height = (long)Math.Round(drawing.Height * 12700);
        if (Growing(clone)!.Element(Drawings.Wpg + "grpSpPr")?.Element(Ns.A + "xfrm") is not { } xfrm || xfrm.Element(Ns.A + "chExt") is not { } inner
            || xfrm.Element(Ns.A + "ext") is not { } outer || (long?)inner.Attribute("cy") == height)
            return drawing;
        inner.SetAttributeValue("cy", height);
        outer.SetAttributeValue("cy", height);
        var originals = group.Descendants(Drawings.Wps + "wsp").ToList();
        var copies = Growing(clone)!.Descendants(Drawings.Wps + "wsp").ToList();
        return drawing with { Drawing = clone, ChildText = [.. drawing.ChildText.Select(c => (originals.IndexOf(c.Shape) is >= 0 and var at ? copies[at] : c.Shape, c.Text))] };
    }

    /// <summary>
    /// A VML group sized in percent both ways (mso-width-percent, mso-height-percent) one of whose text boxes changed
    /// its height to fit its text: Word gathers the group about its children and stretches their bounds onto the
    /// percent box, the fitted boxes as high as their text at the new scale; a group placed by an offset keeps the
    /// corner its coordinates gave the bounds, an aligned one aligns the box (measured with docx/local/vgp-pct-fit,
    /// vgq-fitinner, vgq-fit-center, vgq-fit-left0: rectangles 200 units wide 158.65 pt wide where the children span 600
    /// of the group's 1000 units across 476 pt, a box fitted to a 24 pt line 35 pt high ending the bounds at the box's
    /// bottom; vgq-nofit, vgq-fitsame: no stretch where no box fits or the fitted one keeps its height in the group's
    /// units; vgq-fit-plain: none without percent sizes; docx/external/libreoffice/extras-ooxmlimport/n751077: text boxes
    /// 1800 to 11492 units across the page's 612 pt). Only one way in percent (vgq-fitw) is left as it is. Null where
    /// this does not apply.
    /// </summary>
    PlacedDrawing? Stretched(PlacedDrawing drawing, List<(XElement Copy, XElement Original, List<Block> Text, XElement Body)> fits, PageBox page, TextSettings settings)
    {
        if (drawing.Drawing.Element(Drawings.Wp14 + "sizeRelH") == null || drawing.Drawing.Element(Drawings.Wp14 + "sizeRelV") == null
            || drawing.Drawing.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Drawings.Wpg + "wgp") is not { } group
            || group.Element(Drawings.Wpg + "grpSpPr")?.Element(Ns.A + "xfrm") is not { } xfrm
            || fits.Any(r => r.Copy.Parent != group))
            return null;
        static double Value(XElement? e, string name) =>
            double.TryParse((string?)e?.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : 0;
        var (chOff, chExt) = (xfrm.Element(Ns.A + "chOff"), xfrm.Element(Ns.A + "chExt"));
        var (ox, oy, cw, ch) = (Value(chOff, "x"), Value(chOff, "y"), Value(chExt, "cx"), Value(chExt, "cy"));
        var boxes = group.Elements()
            .Select(e => (Element: e, Xfrm: e.Name == Drawings.Wpg + "grpSp" ? e.Element(Drawings.Wpg + "grpSpPr")?.Element(Ns.A + "xfrm") : e.Descendants(Ns.A + "xfrm").FirstOrDefault()))
            .Where(b => b.Element.Name != Drawings.Wpg + "grpSpPr" && b.Xfrm?.Element(Ns.A + "off") != null && b.Xfrm.Element(Ns.A + "ext") != null)
            .Select(b => (b.Element, Off: b.Xfrm!.Element(Ns.A + "off")!, Ext: b.Xfrm.Element(Ns.A + "ext")!)).ToList();
        if (cw <= 0 || ch <= 0 || boxes.Count == 0)
            return null;
        var (left, top) = (boxes.Min(b => Value(b.Off, "x")), boxes.Min(b => Value(b.Off, "y")));
        var right = boxes.Max(b => Value(b.Off, "x") + Value(b.Ext, "cx"));
        if (right - left <= 0)
            return null;
        var sx = drawing.Width / (right - left);
        // The fitted boxes as high as their text at their new width.
        var heights = new Dictionary<XElement, double>();
        foreach (var (copy, original, text, body) in fits)
        {
            var width = Value(copy.Element(Drawings.Wps + "spPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext"), "cx") * sx;
            heights[copy] = FitToText(new PlacedDrawing(original, drawing.Part, drawing.X, drawing.Y, width, drawing.Height), text, body, original, page, blocks, settings, context.Theme).Height;
        }
        // Down, the scale at which the lowest bottom reaches the box's.
        var sy = double.PositiveInfinity;
        foreach (var (element, off, ext) in boxes)
        {
            var y = Value(off, "y") - top;
            var (units, points) = heights.TryGetValue(element, out var fitted) ? (y, fitted) : (y + Value(ext, "cy"), 0.0);
            if (units > 0)
                sy = Math.Min(sy, (drawing.Height - points) / units);
        }
        if (!(sy > 0) || double.IsInfinity(sy))
            return null;
        var span = (long)Math.Round(drawing.Height / sy);
        if (span <= 0)
            return null;
        // In whole units, as the renderer reads them.
        sy = drawing.Height / span;
        foreach (var (copy, fitted) in heights)
            copy.Element(Drawings.Wps + "spPr")!.Element(Ns.A + "xfrm")!.Element(Ns.A + "ext")!.SetAttributeValue("cy", (long)Math.Round(fitted / sy));
        chOff?.SetAttributeValue("x", (long)Math.Round(left));
        chOff?.SetAttributeValue("y", (long)Math.Round(top));
        chExt?.SetAttributeValue("cx", (long)Math.Round(right - left));
        chExt?.SetAttributeValue("cy", span);
        var (x, y0) = (drawing.X, drawing.Y);
        if (drawing.Drawing.Element(Drawings.Wp + "positionH")?.Element(Drawings.Wp + "posOffset") != null)
            x += (left - ox) * drawing.Width / cw;
        if (drawing.Drawing.Element(Drawings.Wp + "positionV")?.Element(Drawings.Wp + "posOffset") != null)
            y0 += (top - oy) * drawing.Height / ch;
        return drawing with { X = x, Y = y0 };
    }

    /// <summary>The fitting of <see cref="Fitted"/>, which the paginator applies too before text wraps around the box.</summary>
    /// <param name="settings">The settings the box's text is laid out under (see TextSettings).</param>
    public static PlacedDrawing FitToText(PlacedDrawing drawing, List<Block> text, XElement body, XElement? shape, PageBox page, TableLayout blocks,
        TextSettings settings, Drawing.Theme? theme) =>
        FitToText(drawing, text, body, shape, new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix }, blocks, settings, theme);

    /// <summary>The same for a box whose page is not known yet: one in a line that is being laid out.</summary>
    /// <param name="fields">What the page's fields in the box say.</param>
    public static PlacedDrawing FitToText(PlacedDrawing drawing, List<Block> text, XElement body, XElement? shape, PageFields fields, TableLayout blocks,
        TextSettings settings, Drawing.Theme? theme)
    {
        // Once: insets that grow with the shape are those of the size it had (see FitToTextIn). A shape on its side keeps
        // the size it was saved with where its text stands upright.
        if (drawing.FittedToText || Drawings.OnItsSide(shape, body))
            return drawing;
        // As the box lays its text out (see TextBox): its whole width, not whole cells of the character grid.
        return FitToTextIn(drawing, text, body, shape, fields, blocks, settings with { GridCell = null, Grid = null, Drawn = Whole(body) }, theme) with { FittedToText = true };
    }

    static PlacedDrawing FitToTextIn(PlacedDrawing drawing, List<Block> text, XElement body, XElement? shape, PageFields fields, TableLayout blocks,
        TextSettings settings, Drawing.Theme? theme)
    {
        var autofit = Grows(body);
        var unwrapped = (string?)body.Attribute("wrap") == "none";
        // Vertical text that fits its shape makes it as wide as its lines are thick, its insets and outline beside them,
        // its height and left edge kept (docx/external/libreoffice/extras-ooxmlimport/tdf124754: two lines down a box
        // 40 % of the margin wide, 38.8 pt wide in Word). Lines that do not wrap make it as high as the longest of them, its
        // top kept (measured in Word's PDF: boxes of 60 by 60 pt with a line of 114 pt down and up, letters turned or not).
        if (Vertical(body) && (autofit || unwrapped))
        {
            var (vl, vt, vr, vb) = Insets(body, shape, drawing.Width, drawing.Height, theme);
            // Laid out with vertical lines, as the box draws them (docx/external/libreoffice/core-layout/
            // textbox-autogrow-vertical: twelve lines of the vertical pitch).
            var vert = (string?)body.Attribute("vert");
            var (turned, _, _, thickness) = blocks.Blocks(text, unwrapped ? 1e5 : Math.Max(1, drawing.Height - vt - vb), settings, fields, unaligned: unwrapped,
                direction: (true, vert is "eaVert" or "mongolianVert" or "wordArtVert" or "wordArtVertRtl"), boxed: true);
            if (unwrapped && !Whole(body) && body.Attribute(Wml.Own + "least") == null && Longest(turned) is > 0 and var along)
                drawing = drawing with { Height = along + vt + vb };
            return autofit ? drawing with { Width = thickness + vl + vr } : drawing;
        }
        if (!autofit && !unwrapped)
            return drawing;
        var (l, t, r, b) = Insets(body, shape, drawing.Width, drawing.Height, theme);
        // Lines measured where they begin: a right aligned line's length is its text's, not its place in the unwrapped
        // width (docx/external/libreoffice/extras-ooxmlexport/testWordArtWithinDraingtool: WordArt right aligned in a
        // box that does not wrap stood 100,000 pt to the right).
        var (count, gap) = unwrapped ? (1, 0) : Columns(body);
        var (lines, _, _, height) = blocks.Blocks(text, unwrapped ? 1e5 : Math.Max(1, (drawing.Width - l - r - (count - 1) * gap) / count), settings, fields, unaligned: unwrapped, boxed: true);
        if (count > 1)
            height = Columned(lines, [], [], height, count, 0, Math.Max(0, Least(body) - t - b), grows: true).Height;
        // The shape is as wide as its longest line and the insets it had, narrower or wider than it was, its left kept,
        // whether or not it fits its height to the text (measured with docx/local/vws-*: "Hi" in a box 114 pt wide 9.4 pt
        // wide, a line of 132.1 pt 132.1 pt wide, VML's mso-wrap-style:none and DrawingML's wrap none alike; an ellipse
        // 140 pt wide around "Hi" 50.4 pt wide, its text rectangle's 41 pt of insets kept; LibreOffice's
        // extras-layout/shape-anchored-in-follow).
        if (unwrapped)
        {
            var longest = Longest(lines);
            var wide = longest > 0 ? longest + l + r : Math.Max(drawing.Width, l + r);
            // A shape of an OpenDocument text grows to both sides, or away from the one its words stand at, and gets narrower where it goes by its words (measured with LibreOffice).
            drawing = Whole(body) ? wide > drawing.Width || autofit && longest > 0 ? drawing with { X = drawing.X - (Pptx.TextRenderer.Across(body) ?? Pptx.TextRenderer.Wide(body) ?? 0.5) * (wide - drawing.Width), Width = wide } : drawing : drawing with { Width = Math.Max((body.OwnNumber("leastWidth") ?? 0) / 12700, wide) };
        }
        if (autofit)
        {
            var high = Math.Max(Least(body), height + t + b);
            // The part of a drawn shape its words stand in goes along with its height.
            for (var i = 0; i < 6 && Whole(body); i++)
            {
                var (_, top, _, bottom) = Insets(body, shape, drawing.Width, high, theme);
                high = Math.Max(Least(body), height + top + bottom);
            }
            // It grows down from its top, up from its bottom or both ways from its middle, as its words stand in it.
            var up = Whole(body) ? (string?)body.Attribute("anchor") switch { "ctr" => (high - drawing.Height) / 2, "b" => high - drawing.Height, _ => 0 } : 0;
            drawing = drawing with { Y = drawing.Y - up, Height = high };
        }
        return drawing;
    }

    /// <summary>How far the longest of some lines reaches.</summary>
    static double Longest(List<PlacedLine> lines) => lines.Select(p => p.Line.Pieces.Count > 0 ? p.Left + p.Line.Pieces[^1].X + p.Line.Pieces[^1].Width : 0).DefaultIfEmpty(0).Max();

    /// <summary>Whether a box is as high as its text: a:spAutoFit, or the box of an OpenDocument text that says how high it is at least.</summary>
    public static bool Grows(XElement body) => body.Element(Ns.A + "spAutoFit") != null || body.Attribute(Wml.Own + "least") != null;

    /// <summary>The columns of the text of a frame of an OpenDocument text and the distance between them; Word's boxes have none.</summary>
    static (int Count, double Gap) Columns(XElement? body) => body.OwnNumber("columns") is > 1 and var count ? ((int)Math.Min(count, 16), (body.OwnNumber("gap") ?? 0) / 12700) : (1, 0);

    /// <summary>
    /// The lines of a text as wide as a column set side by side, one column filled after the other (measured with LibreOffice).
    /// </summary>
    /// <param name="step">How far a column stands from the one before it.</param>
    /// <param name="room">How high the columns are.</param>
    /// <param name="grows">Whether they get higher, all alike, where the text needs more than there are.</param>
    static (List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, double Height) Columned(List<PlacedLine> lines, List<FillRect> fills, List<Stroke> strokes,
        double height, int count, double step, double room, bool grows)
    {
        var order = lines.OrderBy(p => p.Top).ToList();
        List<double> Begins(double high)
        {
            List<double> begins = [0];
            foreach (var p in order)
            {
                if (p.Top + p.Line.FitHeight > begins[^1] + high + 0.01 && p.Top > begins[^1] + 0.01)
                    begins.Add(p.Top);
            }
            return begins;
        }
        if (grows && Begins(room).Count > count)
        {
            var (low, high) = (room, Math.Max(room, height));
            for (var i = 0; i < 30 && high - low > 0.005; i++)
            {
                var middle = (low + high) / 2;
                (low, high) = Begins(middle).Count > count ? (middle, high) : (low, middle);
            }
            room = high;
        }
        var starts = Begins(room).Take(count).ToList();
        double End(int k) => k + 1 < starts.Count ? starts[k + 1] : double.MaxValue;
        int At(double y) => Math.Max(0, starts.FindLastIndex(s => y >= s - 0.01));
        var tall = order.Count == 0 ? height : Enumerable.Range(0, starts.Count).Max(k => (k + 1 < starts.Count ? order.Where(p => At(p.Top) == k).Select(p => p.Top + p.Line.Height).DefaultIfEmpty(starts[k]).Max() : height) - starts[k]);
        return (lines.Select(p => At(p.Top) is var k and > 0 ? p with { Left = p.Left + k * step, Top = p.Top - starts[k] } : p).ToList(),
            fills.SelectMany(f => Enumerable.Range(0, starts.Count).Select(k => (K: k, Top: Math.Max(f.Y, starts[k]), Bottom: Math.Min(f.Y + f.Height, End(k)))).Where(s => s.Bottom > s.Top + 0.001)
                .Select(s => f with { X = f.X + s.K * step, Y = s.Top - starts[s.K], Height = s.Bottom - s.Top })).ToList(),
            strokes.Select(s => At(Math.Min(s.Y1, s.Y2)) is var k and > 0 ? s with { X1 = s.X1 + k * step, X2 = s.X2 + k * step, Y1 = s.Y1 - starts[k], Y2 = s.Y2 - starts[k] } : s).ToList(), tall);
    }

    /// <summary>
    /// What stands behind the letters of a box of an OpenDocument text, whose automatic color goes by it (measured with LibreOffice): the
    /// fill, over white where it lets through, of several colors their mean, of lines on nothing the lines'; null for none, where what
    /// is behind the box counts.
    /// </summary>
    static RgbColor? Ground(XElement? properties, ColorContext colors)
    {
        RgbColor? Of(XElement? holder) => colors.ResolveChild(holder) is { } color
            ? new RgbColor(1 - color.A + color.A * color.R, 1 - color.A + color.A * color.G, 1 - color.A + color.A * color.B) : null;
        if (properties?.Element(Ns.A + "gradFill")?.Element(Ns.A + "gsLst") is { } stops)
        {
            var all = stops.Elements().Select(Of).OfType<RgbColor>().ToList();
            return all.Count == 0 ? null : new RgbColor(all.Average(c => c.R), all.Average(c => c.G), all.Average(c => c.B));
        }
        return Of(properties?.Element(Ns.A + "solidFill") ?? properties?.Element(Ns.A + "pattFill")?.Element(Ns.A + "fgClr"));
    }

    /// <summary>
    /// How wide the block of a drawn shape's text is, its lines standing where they begin: the widest line with the spaces that end it, where
    /// its paragraph ends or breaks there or it is spread, and what the paragraph keeps free on both sides, at the left of a first line
    /// without a label less its indent (measured with LibreOffice, as on slides: see TextLayout.PlaceBlock). Null for text that runs from
    /// right to left.
    /// </summary>
    static double? Extent(List<PlacedLine> lines, double width)
    {
        var widest = 0.0;
        foreach (var (line, left) in lines.Select(p => (p.Line, p.Left)))
        {
            if (line.Paragraph?.Format is not { } format || format.Bidi == true)
                return null;
            var ends = line.Last || line.EndBreak == "line" || format.Justification is "both" or "distribute";
            var end = line.Pieces.Count > 0 ? left + line.Pieces[^1].X + line.Pieces[^1].Width : left + (format.Left ?? 0);
            for (var p = line.Pieces.Count - 1; !ends && p >= 0 && line.Pieces[p] is { IsTab: false, Drawing: null } piece; p--)
            {
                var k = piece.Text.Length - 1;
                for (; k >= 0 && piece.Text[k] == ' '; k--)
                    end -= piece.Advances[k];
                if (k >= 0)
                    break;
            }
            // Where the first line begins: left of the others by its indent, at the edge at the least.
            if (line.First && line.Pieces.Count > 0 && !line.Pieces[0].IsLabel)
                end += Math.Max(0, (format.Left ?? 0) - (format.FirstLine ?? 0)) - left - line.Pieces[0].X;
            end += format.Right ?? 0;
            widest = Math.Max(widest, format.Justification is "both" or "distribute" ? Math.Min(end, width) : end);
        }
        return widest;
    }

    /// <summary>Whether it is one of the drawn shapes of an OpenDocument text, which show all of their words.</summary>
    static bool Whole(XElement? body) => (string?)body?.Attribute(Wml.Own + "whole") == "1";

    /// <summary>The height in points a growing box has at least.</summary>
    public static double Least(XElement body) => (body.OwnNumber("least") ?? 0) / 12700;

    /// <summary>
    /// A text box's text laid out in its shape's rectangle less its insets (catalog: drawing.textBoxes, measured with
    /// docx/local/textboxes), its lines placed from the rectangle's top inset; null where it has none. Linked text boxes
    /// (wps:txbx id, wps:linkedTxbx id and seq) show what does not fit the boxes before them, line by line: what a box
    /// has no room for is kept for the next, which must be laid out after it.
    /// </summary>
    /// <param name="outer">The settings the box's text is laid out under, before its own direction, grid and color.</param>
    /// <param name="storyPage">The page whose header or footer the box stands in, for its fields (PageFields.On).</param>
    public BoxText? Lay(List<Block>? text, XElement? body, XElement? shape, double w, double h, PageBox page, TextSettings outer, PageBox? storyPage)
    {
        var (l, t, r, b) = Insets(body, shape, w, h, context.Theme);
        var vert = Vertical(body) ? (string?)body!.Attribute("vert") : null;
        var (areaWidth, areaHeight) = vert != null ? (h - t - b, w - l - r) : (w - l - r, h - t - b);
        var fields = new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix, On = storyPage };
        List<PlacedLine> lines;
        List<FillRect> fills = [];
        List<Stroke> strokes = [];
        double height;
        TableLayout.LastBox? lastBox = null;
        // The settings and width the text is laid out under, for a cut through a table (see below).
        TextSettings settings;
        double width;
        (double Before, double Behind) free = default;
        var linked = shape?.Element(Drawings.Wps + "linkedTxbx");
        var story = (string?)shape?.Element(Drawings.Wps + "txbx")?.Attribute("id") ?? (string?)linked?.Attribute("id");
        var seq = linked != null && int.TryParse((string?)linked.Attribute("seq"), out var place) ? place : 0;
        // A linked box lays out the rest of its story at its own width (measured with docx/local/lke-sp: the rest of a
        // paragraph broken in a box 15.2 pt wide goes on as one line of a tab and a picture in the next, 135.6 pt wide;
        // lke-txt: "e one" of a word broken there on one line).
        if (text is not { Count: > 0 } && story != null && linked != null && continued.Remove((story, seq), out var rest))
            text = rest;
        if (text is { Count: > 0 })
        {
            // Vertical text has vertical lines; eaVert, mongolianVert and the WordArt kinds set East Asian characters
            // upright (measured with docx/local/vertical6).
            settings = outer with { Grid = null, Vertical = vert != null, TurnEastAsian = vert is "eaVert" or "mongolianVert" or "wordArtVert" or "wordArtVertRtl" };
            // A text box's lines keep its whole width before Word 2013 too, which the body's shrink to whole cells of the
            // character grid (measured with docx/local/gbx-both-14: right aligned text ends at the right inset of a box
            // 185.6 pt wide under cells of 20.265 pt, as in gbx-both-15).
            settings = settings with { GridCell = null };
            // Automatic text takes the color of the shape's style (fontRef; see TextSettings.TextColor).
            settings = settings with { TextColor = drawings?.Colors.ResolveChild(shape?.Element(Drawings.Wps + "style")?.Element(Ns.A + "fontRef")) };
            if (drawings != null && context.Profile.OpenDocument && Ground(shape?.Element(Drawings.Wps + "spPr"), drawings.Colors) is { } ground)
                settings = settings with { Background = ground };
            // Text that does not wrap aligns in the box all the same (docx/external/libreoffice/extras-ooxmlexport/
            // testWordArtWithinDraingtool: WordArt right aligned in its box, not 100,000 pt to the right).
            var unwrapped = (string?)body?.Attribute("wrap") == "none" || (string?)body?.Attribute(Wml.Own + "single") == "1";
            if (unwrapped)
                settings = settings with { AlignIn = (1e5, Math.Max(1, areaWidth)) };
            settings = settings with { Drawn = Whole(body) };
            var (count, gap) = unwrapped ? (1, 0) : Columns(body);
            width = unwrapped ? 1e5 : Math.Max(1, (areaWidth - (count - 1) * gap) / count);
            var aside = 0.0;
            // A block of lines that do not break has a place of its own where it is wider than the shape alone.
            var (block, beside) = (Pptx.TextRenderer.Across(body), unwrapped && vert == null ? Pptx.TextRenderer.Wide(body) : null);
            if (settings.Drawn && vert is null or "vert" or "vert270" or "eaVert" && count == 1 && (block ?? beside) is { } share
                && Extent(blocks.Blocks(text, width, settings with { AlignIn = null }, fields, unaligned: true, boxed: true).Lines, width) is { } wide
                && (block != null || wide > areaWidth + 0.01))
            {
                settings = settings with { AlignIn = (width, wide) };
                aside = share * (areaWidth - wide);
                free = (aside, areaWidth - wide - aside);
            }
            else if (vert == "vert270" && unwrapped && !settings.Drawn && context.Profile.OpenDocument
                && Extent(blocks.Blocks(text, width, settings with { AlignIn = null }, fields, unaligned: true, boxed: true).Lines, width) is { } tall && tall > areaWidth)
            {
                // Lines that run up in a frame of an OpenDocument text begin at its lower end, and it gets as high as they are long, down from its top (measured with LibreOffice).
                settings = settings with { AlignIn = (width, tall) };
                free = (areaWidth - tall, 0);
            }
            (lines, fills, strokes, height) = blocks.Blocks(text, width, settings, fields, boxed: true);
            if (Math.Abs(aside) > 0.005)
            {
                lines = [.. lines.Select(p => p with { Left = p.Left + aside })];
                fills = [.. fills.Select(f => f with { X = f.X + aside })];
                strokes = [.. strokes.Select(s => s with { X1 = s.X1 + aside, X2 = s.X2 + aside })];
            }
            lastBox = count > 1 ? null : blocks.Last;
            if (count > 1)
                (lines, fills, strokes, height) = Columned(lines, fills, strokes, height, count, width + gap, areaHeight, grows: false);
        }
        else
            return null;
        // Lines of a linked story beyond the box continue in the next one; a box keeps its first line, however far it
        // reaches past the box's room (measured with docx/local/lkb-1-*: a first line 0.5 to 5 pt taller than the room
        // stays, lkb-2-*: the second line 0.5 pt past the bottom inset goes on; docx/external/libreoffice/extras-layout/
        // tdf152983-1-min, found by agent BH).
        var firstTop = lines.Count > 0 ? lines.Min(p => p.Top) : 0;
        // A box without room inside its insets and outline loses its first line: no box shows it, the next goes on with
        // the line after it (measured with docx/local/lkc-*: boxes of a 0.5 pt outline 0.55 pt and more higher than their
        // insets keep "Line one", 0.5 pt and less lose it; lkd-pic-*: a line of a picture alike).
        var lost = story != null && lines.Count > 0 && areaHeight <= 0.01;
        // The last box of a chain shows the rest of its story, however far it reaches past the box (measured with
        // docx/local/lkf-1: a second box with room for one line shows three; extras-layout/tdf152983-1-min: a picture's
        // line 4.3 pt past the bottom inset).
        var last = story != null && shape?.Document is { } part && !part.Descendants(Drawings.Wps + "linkedTxbx").Any(l =>
            (string?)l.Attribute("id") == story && int.TryParse((string?)l.Attribute("seq"), out var later) && later > seq);
        var overflows = story != null && !last && (lost || lines.Any(p => p.Top + p.Line.FitHeight > areaHeight + 0.01 && p.Top > firstTop + 0.01));
        // A table of the story goes on in the next box from the row the box's end cuts, as a page cuts a table in the body:
        // the rows that fit stay, a row is cut at a line of each cell, the table's bottom line closes the part, and the next
        // box goes on with the rest of the row or the next one, at its top as on a new page, head rows not repeated
        // (measured in Word's PDFs of tables in two linked text boxes: 14 rows of one line, 5 in a box of 150 pt and 9 in the
        // next, also both boxes turned by 270°; a row of eight lines 4 and 4; text before and after the table going on with
        // it; a head row and 14 rows, the second box beginning with the sixth).
        // It is cut where its line is the first that does not fit, or, where no line reaches past the box, where its rows
        // with their margins and lines do.
        if (story != null && !last && !lost && text != null)
        {
            var first = overflows ? lines.Where(p => p.Top + p.Line.FitHeight > areaHeight + 0.01 && p.Top > firstTop + 0.01).MinBy(p => (Math.Round(p.Top, 2), p.Left)) : null;
            var tables = first != null ? (first.Nest > 0 && first.Nest <= text.Count && text[first.Nest - 1] is TableBlock ? [first.Nest - 1] : [])
                : height > areaHeight + 0.01 ? Enumerable.Range(0, text.Count).Where(k => text[k] is TableBlock).ToList() : [];
            foreach (var index in tables)
            {
                if (blocks.Cut(text, index, areaHeight, width, settings, fields) is not { } cut)
                    continue;
                continued[(story!, seq + 1)] = [((TableBlock)text[index]) with { Resume = cut.Resume }, .. text.Skip(index + 1)];
                (lines, fills, strokes) = (cut.Lines, cut.Fills, cut.Strokes);
                height = Math.Max(lines.Count > 0 ? lines.Max(p => p.Top + p.Line.Height) : 0, fills.Count > 0 ? fills.Max(f => f.Y + f.Height) : 0);
                (lastBox, overflows) = (null, false);
                break;
            }
        }
        if (overflows)
        {
            var kept = lost ? [] : lines.Where(p => p.Top + p.Line.FitHeight <= areaHeight + 0.01 || p.Top <= firstTop + 0.01).ToList();
            var over = lines.Except(kept).Where(p => !lost || p.Top > firstTop + 0.01).ToList();
            var shift = over.Count > 0 ? over.Min(p => p.Top) : double.MaxValue;
            if (over.Count > 0 && Resumed(text!, over.Where(p => p.Top <= shift + 0.01).MinBy(p => p.Left)!.Line) is { } resumed)
                continued[(story!, seq + 1)] = resumed;
            (lines, height) = (kept, kept.Count > 0 ? kept.Max(p => p.Top + p.Line.Height) : 0);
            fills = lost ? [] : fills.Where(f => f.Y < shift).ToList();
            strokes = lost ? [] : strokes.Where(s => s.Y1 < shift).ToList();
        }
        // Text taller than its box begins at its top, whatever its anchor (docx/external/libreoffice/extras-ooxmlexport/
        // tdf131922_LanguageInGroupShape: five lines centered in a box for four, from the top inset; fdo83057).
        // That of a drawn shape of OpenDocument stands out above it, where it does not say another (measured with LibreOffice).
        var left = Whole(body) && Pptx.TextRenderer.Beyond(body) == true ? areaHeight - height : Math.Max(0, areaHeight - height);
        var offset = (string?)body?.Attribute("anchor") switch { "ctr" => left / 2, "b" => left, _ => 0 };
        // The last paragraph's shading reaches down to the box's bottom inset where the text with its space after
        // leaves room below it (measured with docx/local/grr-h, grr-k, grr-l, grr-n: a shaded last paragraph, also with
        // 6 pt after, also alone in a box 27.5 pt high, shaded down to 3.6 pt above the box's bottom; grr-i, grr-o: one
        // before another paragraph not; grr-g, grr-m in a group; docx/external/libreoffice/extras-ooxmlexport/
        // testWPGZOrder: a line of 15.5 pt with 10 pt after in a box of 19.5 pt shaded 15.5 pt). So do its side lines, shaded or
        // not, and its bottom line goes down there (measured with VML boxes of 70 pt of room and one line).
        if (lastBox is { } box && left > 0.01 && areaHeight - offset - box.Bottom is > 0.01 and var down)
        {
            foreach (var rect in box.Rects)
            {
                if (rect.Y + rect.Height > box.Bottom - box.Line - 0.01 && fills.IndexOf(rect) is >= 0 and var at)
                    fills[at] = box.Line > 0 && rect.Y > box.Bottom - box.Line - 0.01 ? rect with { Y = rect.Y + down } : rect with { Height = rect.Height + down };
            }
        }
        return new BoxText(lines, fills, strokes, offset, vert, (l, t, r, b))
        {
            Clip = Clip(body, shape, w, h),
            Light = body?.Element(Ns.A + "scene3d")?.Element(Ns.A + "lightRig"),
            Free = free,
        };
    }

    /// <summary>
    /// Where Word cuts a text box's text that does not fit: at the shape's rectangle less its top and bottom insets (not
    /// its outline), across its whole width (measured in Word's PDFs: docx/local/bxc-boxes, three lines of Arial 20 pt in
    /// boxes 50 pt high, cut 0.04 to 0.07 pt from the shape's edges and 3.6 pt in where the insets are Word's own, inline
    /// and floating, anchored at the top, middle or bottom, with an outline of 0.25 pt or none; lkf-1: the last box of a
    /// linked chain shows the one line that fits of three; tbc-lines-12 and -15, a clip rectangle in the PDF around
    /// every box's text, also its first line where that alone is taller than the box, a table's rows, a group's box, a
    /// VML box and a box in the header, in compatibility modes 12 and 15; LibreOffice's multiple-group-shapes: "Fly2"
    /// its descender short). In other shapes at the text rectangle of their geometry, across it all (measured with probes:
    /// ellipses, rounded rectangles, triangles and outlines of their own, also with insets below zero, whose text begins beyond
    /// the rectangle and is cut there too).
    /// </summary>
    static (double Left, double Top, double Right, double Bottom)? Clip(XElement? body, XElement? shape, double width, double height)
    {
        // Shapes of OpenDocument texts show all of their text, however low they are.
        if (Drawings.OnItsSide(shape, body) || Whole(body))
            return null;
        double Inset(string name, double fallback) => Math.Max(0, double.TryParse((string?)body?.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / 12700 : fallback);
        var (left, top, right, bottom) = shape != null ? Drawings.ShapeTextRect(shape, width, height) : default;
        return (left, top + Inset("tIns", 3.6), right, bottom + Inset("bIns", 3.6));
    }

    /// <summary>
    /// A story's blocks from one of its lines on: the line's paragraph from the line's text, then the blocks after it;
    /// null where the line is not of one of the blocks' paragraphs (a table's).
    /// </summary>
    static List<Block>? Resumed(List<Block> blocks, Line line)
    {
        var index = blocks.FindIndex(b => ReferenceEquals(b, line.Paragraph));
        return index < 0 ? null : [((ParagraphBlock)blocks[index]) with { ResumeAt = line.TextStart }, .. blocks.Skip(index + 1)];
    }

    /// <summary>
    /// The insets of a text box from its shape's edges: wps:bodyPr's (from the geometry's text rectangle: rounded
    /// corners, ellipses) and half its outline's width, Word measuring them from the outline's inner edge, drawn or
    /// not: the width of a:ln, else of the theme's line its style refers to (measured with docx/local/textboxes: a 6 pt
    /// outline moves the text 3 pt in; fref-inset: theme lines of 1, 1.5 and 2 pt half as far, also unfilled, a:ln's
    /// own 0.5 pt over the theme's, 2 pt lines unfilled or without a fill 1 pt; docx/external/libreoffice/
    /// extras-ooxmlexport/textframe-in-shape). An upright text in a shape on its side has its room turned a quarter about
    /// its middle (measured with insets of 20 and 10 px in shapes turned by 30 to 330 degrees, alone and in turned groups).
    /// </summary>
    public static (double L, double T, double R, double B) Insets(XElement? body, XElement? shape, double w, double h, Drawing.Theme? theme)
    {
        // The box that Word needs around the words of an OpenDocument shape that do not break says where the shape's own room is in it.
        if (((string?)body?.Attribute(Wml.Own + "insets"))?.Split(' ') is { Length: 4 } sides && Array.TrueForAll(sides, s => long.TryParse(s, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out _)))
        {
            double Side(int k) => long.Parse(sides[k], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) / 12700.0;
            return (Side(0), Side(1), Side(2), Side(3));
        }
        double Inset(string name, double fallback) => double.TryParse((string?)body?.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / 12700 : fallback;
        static double? Width(XElement? ln) =>
            double.TryParse((string?)ln?.Attribute("w"), NumberStyles.Float, CultureInfo.InvariantCulture, out var lw) ? lw / 12700 : null;
        var (l, t, r, b) = (Inset("lIns", 7.2), Inset("tIns", 3.6), Inset("rIns", 7.2), Inset("bIns", 3.6));
        var (gl, gt, gr, gb) = shape != null ? Drawings.ShapeTextRect(shape, w, h) : default;
        var themed = shape?.Element(Drawings.Wps + "style")?.Element(Ns.A + "lnRef") is { } lnRef
            && int.TryParse((string?)lnRef.Attribute("idx"), out var idx) && idx > 0 ? theme?.LineStyle(idx) : null;
        var outline = (Width(shape?.Element(Drawings.Wps + "spPr")?.Element(Ns.A + "ln")) ?? Width(themed) ?? 0) / 2;
        (l, t, r, b) = (l + gl + outline, t + gt + outline, r + gr + outline, b + gb + outline);
        if (!Drawings.OnItsSide(shape, body))
            return (l, t, r, b);
        // An upright text in a shape on its side: its room turned a quarter about its middle.
        var more = (w - l - r - (h - t - b)) / 2;
        return (l + more, t - more, r + more, b - more);
    }

    /// <summary>Whether a text box's text runs vertically (wps:bodyPr/@vert): its lines turned a quarter.</summary>
    public static bool Vertical(XElement? body) => (string?)body?.Attribute("vert") is "vert" or "vert270" or "eaVert" or "mongolianVert" or "wordArtVert" or "wordArtVertRtl";
}
