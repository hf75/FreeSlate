using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The text of a control with its fonts: as the drawing keeps it (xdr:txBody), which Excel reads, and as the VML does,
/// in the manner of an old HTML page. Lines are apart by \n in the runs.
/// </summary>
static class ControlText
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = DrawingMarkup.DrawingNamespace;

    /// <summary>The font of a new control's text: the workbook's default font on a button, else Segoe UI at 8 points (measured).</summary>
    public static CellFont Font(Workbook book, ControlKind kind)
    {
        var usual = book.Styles.DefaultFont;
        return kind == ControlKind.Button ? new CellFont { Name = Printing.PrintMetrics.FamilyOf(usual, book.Styles), Size = usual.Size, Color = StyleColor.FromRgb(0) } : new CellFont { Name = "Segoe UI", Size = 8 };
    }

    /// <summary>The shape of a control's anchor; a control in a group is given by its shape.</summary>
    internal static XElement? ShapeOf(XElement anchor) => anchor.Name == Xdr + "sp" ? anchor : anchor.Elements(Xdr + "sp").FirstOrDefault();

    public static XElement? Body(XElement anchor) => ShapeOf(anchor)?.Element(Xdr + "txBody");

    // ---------------------------------------------------------------- the drawing

    /// <summary>The runs of a text in the drawing.</summary>
    public static List<RichTextRun> Read(XElement body, Workbook book)
    {
        var runs = new List<RichTextRun>();
        void Add(string text, CellFont? font)
        {
            if (runs.Count > 0 && (font == null || runs[^1].Font == font))
                runs[^1] = runs[^1] with { Text = runs[^1].Text + text };
            else
                runs.Add(new RichTextRun(text, font ?? new CellFont { Name = "Segoe UI", Size = 8 }));
        }
        var first = true;
        foreach (var paragraph in body.Elements(A + "p"))
        {
            if (!first)
                Add("\n", null);
            first = false;
            foreach (var piece in paragraph.Elements())
            {
                if (piece.Name == A + "br")
                    Add("\n", null);
                else if (piece.Element(A + "t") is { } text)
                    Add(text.Value, Read(piece.Element(A + "rPr"), paragraph.Element(A + "pPr")?.Element(A + "defRPr"), book));
            }
        }
        return runs;
    }

    static CellFont Read(XElement? look, XElement? usual, Workbook book)
    {
        double? Number(string name) => SheetSections.Number(look, name) ?? SheetSections.Number(usual, name);
        var name = (string?)(look?.Element(A + "latin") ?? usual?.Element(A + "latin"))?.Attribute("typeface");
        return new CellFont
        {
            Name = name switch { null or "" or "+mn-lt" => book.Styles.MinorFont ?? book.Styles.DefaultFont.Name, "+mj-lt" => book.Styles.MajorFont ?? book.Styles.DefaultFont.Name, _ => name },
            Size = Number("sz") is { } size and > 0 ? size / 100 : 10, Bold = SheetSections.Flag(look, "b", false), Italic = SheetSections.Flag(look, "i", false),
            Underline = (string?)look?.Attribute("u") switch { null or "none" => UnderlineStyle.None, "dbl" => UnderlineStyle.Double, _ => UnderlineStyle.Single },
            Strike = (string?)look?.Attribute("strike") is "sngStrike" or "dblStrike",
            VerticalAlign = Number("baseline") switch { > 0 => FontVerticalAlign.Superscript, < 0 => FontVerticalAlign.Subscript, _ => FontVerticalAlign.Baseline },
            Color = look?.Element(A + "solidFill") is { } fill && ShapeColors.Read(fill) is { } color && color != StyleColor.FromRgb(0) ? color : null,
        };
    }

    /// <summary>
    /// Gives a control's shape in the drawing a text, each line a paragraph in the look the first one had. A control without
    /// a text has none there (measured: a group box whose title was emptied).
    /// </summary>
    public static void Write(XElement anchor, IReadOnlyList<RichTextRun> runs, Workbook book, ControlKind kind)
    {
        var language = book.Culture.Name;
        if (ShapeOf(anchor) is not { } shape)
            return;
        var body = shape.Element(Xdr + "txBody");
        if (runs.Count == 0)
        {
            body?.Remove();
            return;
        }
        if (body == null)
            shape.Add(body = ControlMarkup.Text(kind));
        var look = body.Element(A + "p")?.Element(A + "pPr");
        if (body.Element(A + "bodyPr") is { } frame)
        {
            var (beside, above) = Margins(runs[0].Font, book);
            foreach (var (name, margin) in new[] { ("lIns", beside), ("tIns", above), ("rIns", beside), ("bIns", above) })
            {
                // A side the text does not stand at has none.
                if (SheetSections.Number(frame, name) is not 0)
                    frame.SetAttributeValue(name, margin.ToString(CultureInfo.InvariantCulture));
            }
        }
        body.Elements(A + "p").Remove();
        var paragraph = new XElement(A + "p", look);
        body.Add(paragraph);
        foreach (var run in runs)
        {
            var lines = run.Text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0)
                    body.Add(paragraph = new XElement(A + "p", look == null ? null : new XElement(look)));
                if (lines[i].Length > 0)
                    paragraph.Add(new XElement(A + "r", Look(run.Font, language), new XElement(A + "t", lines[i])));
            }
        }
    }

    static XElement Look(CellFont font, string language) => new(A + "rPr", new XAttribute("lang", language), new XAttribute("sz", ((int)Math.Round(font.Size * 100)).ToString(CultureInfo.InvariantCulture)),
        new XAttribute("b", font.Bold ? "1" : "0"), new XAttribute("i", font.Italic ? "1" : "0"),
        new XAttribute("u", font.Underline switch { UnderlineStyle.None => "none", UnderlineStyle.Double or UnderlineStyle.DoubleAccounting => "dbl", _ => "sng" }), new XAttribute("strike", font.Strike ? "sngStrike" : "noStrike"),
        new XAttribute("baseline", font.VerticalAlign switch { FontVerticalAlign.Superscript => "30000", FontVerticalAlign.Subscript => "-25000", _ => "0" }),
        ShapeColors.Fill(font.Color ?? StyleColor.FromRgb(0)), LinkedTexts.Named(font.Name));

    /// <summary>
    /// What a text in a font keeps from its control's sides, and from its top and bottom, in EMU. Measured in the files
    /// Excel writes of buttons in Segoe UI, Arial and Times New Roman at 17 sizes from 6 to 48 points, by the fonts'
    /// metrics in pixels at 96 to an inch: beside it, in hundredths of an inch, one more than a quarter of the widest digit
    /// rounded up, three at least; above it, in two hundredths, the descent or the white above the capitals, whichever is
    /// more (the internal leading), and two or the external leading, one below ten pixels, four at least: all but
    /// none of the 51.
    /// </summary>
    static (long Beside, long Above) Margins(CellFont font, Workbook book)
    {
        var pixels = TextMeasurer.PixelsPerEm(font.Size);
        var digit = book.TextMeasurer.Font(font.Name, font.Family, font.Size, font.Bold, font.Italic).DigitWidth;
        var (ascent, descent, leading) = Printing.PrintMetrics.Vertical(Printing.PrintMetrics.Font(font.Name, font.Family, font.Bold, font.Italic).Data, pixels);
        return (9144 * Math.Max(3, (digit + 3) / 4 + 1), 4572 * Math.Max(4, Math.Max(ascent + descent - pixels, descent) + (pixels < 10 ? 1 : Math.Max(2, leading))));
    }

    /// <summary>
    /// What a text keeps from the left, the top, the right and the bottom of its control, in pixels at 100 percent: as its
    /// shape in the drawing says it, where Excel writes what it uses.
    /// </summary>
    public static (double Left, double Top, double Right, double Bottom) Insets(XElement anchor)
    {
        var frame = Body(anchor)?.Element(A + "bodyPr");
        double Inset(string name) => Math.Clamp(SheetSections.Number(frame, name) ?? 0, 0, 9525 * 100) / 9525;
        return (Inset("lIns"), Inset("tIns"), Inset("rIns"), Inset("bIns"));
    }

    /// <summary>Where a control's text stands in it.</summary>
    public static (HorizontalAlignment Horizontal, VerticalAlignment Vertical) Alignment(XElement anchor)
    {
        var body = Body(anchor);
        return ((string?)body?.Element(A + "p")?.Element(A + "pPr")?.Attribute("algn") switch { "ctr" => HorizontalAlignment.Center, "r" => HorizontalAlignment.Right, "just" => HorizontalAlignment.Justify, "dist" => HorizontalAlignment.Distributed, _ => HorizontalAlignment.Left },
            (string?)body?.Element(A + "bodyPr")?.Attribute("anchor") switch { "ctr" => VerticalAlignment.Center, "b" => VerticalAlignment.Bottom, "just" => VerticalAlignment.Justify, "dist" => VerticalAlignment.Distributed, _ => VerticalAlignment.Top });
    }

    /// <summary>Sets where a control's text stands; it keeps away from the sides it stands at, and from both where it is centered.</summary>
    public static void Align(XElement anchor, HorizontalAlignment horizontal, VerticalAlignment vertical)
    {
        if (Body(anchor) is not { } body)
            return;
        if (body.Element(A + "bodyPr") is { } frame)
        {
            frame.SetAttributeValue("anchor", vertical switch { VerticalAlignment.Center => "ctr", VerticalAlignment.Bottom => "b", VerticalAlignment.Justify => "just", VerticalAlignment.Distributed => "dist", _ => "t" });
            foreach (var (first, last, atFirst, atLast) in new[] { ("lIns", "rIns", horizontal != HorizontalAlignment.Right, horizontal != HorizontalAlignment.Left), ("tIns", "bIns", vertical != VerticalAlignment.Bottom, vertical != VerticalAlignment.Top) })
            {
                var margin = Math.Max(SheetSections.Number(frame, first) ?? 0, SheetSections.Number(frame, last) ?? 0);
                foreach (var (name, on) in new[] { (first, atFirst), (last, atLast) })
                    frame.SetAttributeValue(name, on ? margin.ToString(CultureInfo.InvariantCulture) : "0");
            }
        }
        foreach (var paragraph in body.Elements(A + "p"))
        {
            var look = paragraph.Element(A + "pPr");
            if (look == null)
                paragraph.AddFirst(look = new XElement(A + "pPr"));
            look.SetAttributeValue("algn", horizontal switch { HorizontalAlignment.Center => "ctr", HorizontalAlignment.Right => "r", HorizontalAlignment.Justify => "just", HorizontalAlignment.Distributed => "dist", _ => "l" });
        }
    }

    // ---------------------------------------------------------------- the VML

    /// <summary>The runs of a text in the VML: the texts of its fonts, a line break where a br or another paragraph begins; a blank for any run of blanks.</summary>
    public static List<RichTextRun> Read(LegacyShape shape, Workbook book)
    {
        var runs = new List<RichTextRun>();
        if (shape.Element?.Elements(LegacyDrawing.V + "textbox").FirstOrDefault() is not { } box)
            return runs;
        var plain = new CellFont { Name = "Segoe UI", Size = 8 };
        var (begun, depth) = (false, 0);
        void Add(string text, CellFont font)
        {
            if (text.Length == 0)
                return;
            if (runs.Count > 0 && runs[^1].Font == font)
                runs[^1] = runs[^1] with { Text = runs[^1].Text + text };
            else
                runs.Add(new RichTextRun(text, font));
        }
        void Walk(XElement element, CellFont font)
        {
            if (++depth > 64)
            {
                depth--;
                return;
            }
            foreach (var node in element.Nodes())
            {
                if (node is XText text)
                {
                    // Blanks at the line's start and beside another blank are the page's, not the text's.
                    var words = Blanks(text.Value, runs.Count == 0 || runs[^1].Text is [.., ' ' or '\n']);
                    if (begun || words.Length > 0)
                        Add(words, font);
                    begun |= words.Length > 0;
                }
                else if (node is XElement inner)
                {
                    switch (inner.Name.LocalName.ToLowerInvariant())
                    {
                        case "br":
                            Add("\n", font);
                            break;
                        case "span" when ((string?)inner.Attribute("style"))?.Contains("mso-spacerun:yes", StringComparison.Ordinal) == true:
                            // Blanks that are the text's.
                            Add(inner.Value.Replace('\r', ' ').Replace('\n', ' '), font);
                            begun = true;
                            break;
                        case "div":
                            if (runs.Count > 0)
                                Add("\n", font);
                            Walk(inner, font);
                            break;
                        case "font":
                            Walk(inner, font with
                            {
                                Name = (string?)inner.Attribute("face") is { Length: > 0 } face ? face : font.Name, Size = SheetSections.Number(inner, "size") is { } size and > 0 ? size / 20 : font.Size,
                                Color = (string?)inner.Attribute("color") is { } color ? LegacyColors.Read(color, book) : font.Color,
                            });
                            break;
                        case "b":
                            Walk(inner, font with { Bold = true });
                            break;
                        case "i":
                            Walk(inner, font with { Italic = true });
                            break;
                        case "u":
                            Walk(inner, font with { Underline = (string?)inner.Attribute("class") is { Length: > 0 } ? UnderlineStyle.Double : UnderlineStyle.Single });
                            break;
                        case "s" or "strike":
                            Walk(inner, font with { Strike = true });
                            break;
                        case "sup":
                            Walk(inner, font with { VerticalAlign = FontVerticalAlign.Superscript });
                            break;
                        case "sub":
                            Walk(inner, font with { VerticalAlign = FontVerticalAlign.Subscript });
                            break;
                        default:
                            Walk(inner, font);
                            break;
                    }
                }
            }
            depth--;
        }
        Walk(box, plain);
        // The blanks before the box's end are the page's too.
        if (runs.Count > 0)
            runs[^1] = runs[^1] with { Text = runs[^1].Text.TrimEnd(' ') };
        return [.. runs.Where(r => r.Text.Length > 0).Select(r => r with { Text = r.Text.Replace('\u00A0', ' ') })];
    }

    static string Blanks(string text, bool after)
    {
        var made = new StringBuilder();
        foreach (var c in text)
        {
            var blank = c is ' ' or '\t' or '\r' or '\n';
            if (blank && after)
                continue;
            made.Append(blank ? ' ' : c);
            after = blank;
        }
        return made.ToString();
    }

    /// <summary>
    /// A text as the VML's text box has it. A letter without a color of its own is black on a button of a sheet, whose
    /// font is that of the cells, and in the color of the system's windows on all other controls (measured).
    /// </summary>
    public static string Legacy(IReadOnlyList<RichTextRun> runs, string align, bool black)
    {
        var made = new StringBuilder($"<div style='text-align:{align}'>");
        foreach (var run in runs)
        {
            var font = run.Font;
            var color = font.Color is { } c && ShapeColors.Color(c) is { } said && (string?)said.Attribute("val") is { Length: 6 } rgb && said.Name.LocalName == "srgbClr" ? "#" + rgb.ToLowerInvariant() : black ? "#000000" : "auto";
            made.Append(CultureInfo.InvariantCulture, $"<font face=\"{LegacyDrawing.Escaped(font.Name, true)}\" size=\"{(int)Math.Round(font.Size * 20)}\" color=\"{color}\">");
            var ends = new Stack<string>();
            foreach (var (on, tag) in new[] { (font.Bold, "b"), (font.Italic, "i"), (font.Underline != UnderlineStyle.None, "u"), (font.Strike, "s"), (font.VerticalAlign == FontVerticalAlign.Superscript, "sup"), (font.VerticalAlign == FontVerticalAlign.Subscript, "sub") })
            {
                if (!on)
                    continue;
                made.Append('<').Append(tag).Append(font.Underline is UnderlineStyle.Double or UnderlineStyle.DoubleAccounting && tag == "u" ? " class=\"font5\"" : "").Append('>');
                ends.Push(tag);
            }
            // Blanks beside each other, and one before all others, would be lost: Excel puts them in a span that keeps them.
            var text = run.Text.Replace("\r\n", "\n", StringComparison.Ordinal);
            for (var i = 0; i < text.Length;)
            {
                var end = i;
                while (end < text.Length && text[end] == ' ')
                    end++;
                if (end - i > 1 || end > i && (i == 0 || text[i - 1] == '\n'))
                    made.Append("<span style='mso-spacerun:yes'>").Append(' ', end - i).Append("</span>");
                else if (end > i)
                    made.Append(' ');
                else if (text[i] == '\n')
                {
                    made.Append("<br>\r\n    ");
                    end = i + 1;
                }
                else
                {
                    while (end < text.Length && text[end] is not (' ' or '\n'))
                        end++;
                    made.Append(LegacyDrawing.Escaped(text[i..end], false));
                }
                i = end;
            }
            while (ends.TryPop(out var tag))
                made.Append("</").Append(tag).Append('>');
            made.Append("</font>");
        }
        return made.Append("</div>").ToString();
    }

    /// <summary>Gives a control's shape in the VML a text.</summary>
    public static void Write(LegacyShape shape, IReadOnlyList<RichTextRun> runs, HorizontalAlignment horizontal, bool black)
    {
        if (shape.Element is not { } element || shape.Drawing.Parse($"<v:shape>{Legacy(runs, horizontal switch { HorizontalAlignment.Center => "center", HorizontalAlignment.Right => "right", HorizontalAlignment.Justify or HorizontalAlignment.Distributed => "justify", _ => "left" }, black)}</v:shape>") is not { } made)
            return;
        var box = element.Elements(LegacyDrawing.V + "textbox").FirstOrDefault();
        if (box == null)
        {
            box = new XElement(LegacyDrawing.V + "textbox", new XAttribute("style", "mso-direction-alt:auto"), new XAttribute(LegacyDrawing.O + "singleclick", "f"));
            if (shape.Client is { } client)
                client.AddBeforeSelf(box);
            else
                element.Add(box);
        }
        box.ReplaceNodes(made.Nodes());
        shape.Changed();
    }
}

/// <summary>
/// The colors of VML as Excel writes them: a name of HTML or #rgb with the number the workbook's palette has for it behind
/// ("buttonFace [67]", "#9cf [44]"), of which the number is the one that counts; a font's color may be the number alone.
/// </summary>
static class LegacyColors
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = DrawingMarkup.DrawingNamespace;

    public static StyleColor? Read(string text, Workbook book)
    {
        text = text.Trim();
        var bracket = text.IndexOf('[');
        if (int.TryParse(bracket >= 0 ? text.AsSpan(bracket + 1).TrimEnd(']') : text, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index is >= 0 and < 64)
            return book.Styles.Resolve(StyleColor.FromPalette(index)) is { } known ? StyleColor.FromRgb(known) : null;
        var name = (bracket >= 0 ? text[..bracket] : text).Trim();
        if (name is ['#', var r, var g, var b] && uint.TryParse(string.Concat(r, r, g, g, b, b), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var three))
            return StyleColor.FromRgb(three);
        if (name is ['#', _, _, _, _, _, _] && uint.TryParse(name.AsSpan(1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var six))
            return StyleColor.FromRgb(six);
        return name.ToLowerInvariant() switch
        {
            // The sixteen colors HTML 4 names (6.5).
            "black" => StyleColor.FromRgb(0), "white" => StyleColor.FromRgb(0xFFFFFF), "red" => StyleColor.FromRgb(0xFF0000), "lime" => StyleColor.FromRgb(0x00FF00), "blue" => StyleColor.FromRgb(0x0000FF),
            "yellow" => StyleColor.FromRgb(0xFFFF00), "fuchsia" => StyleColor.FromRgb(0xFF00FF), "aqua" => StyleColor.FromRgb(0x00FFFF), "maroon" => StyleColor.FromRgb(0x800000), "green" => StyleColor.FromRgb(0x008000),
            "navy" => StyleColor.FromRgb(0x000080), "olive" => StyleColor.FromRgb(0x808000), "purple" => StyleColor.FromRgb(0x800080), "teal" => StyleColor.FromRgb(0x008080), "silver" => StyleColor.FromRgb(0xC0C0C0), "gray" => StyleColor.FromRgb(0x808080),
            _ => null,
        };
    }

    /// <summary>
    /// Tells the VML the fill and the line a check box or an option button has in the drawing: Excel takes both from there
    /// (measured: one filled in the drawing alone shows no fill). False where it says them already.
    /// </summary>
    /// <param name="said">Whether the shape says that it has them too, as that of an embedded object does, whose type has neither.</param>
    public static bool Write(XElement anchor, LegacyShape shape, Workbook book, bool said = false)
    {
        if (ControlText.ShapeOf(anchor)?.Element(Xdr + "spPr") is not { } look)
            return false;
        var changed = false;
        void Put(string name, string? value)
        {
            if ((string?)shape.Element?.Attribute(name) == value)
                return;
            shape.Put(name, value);
            changed = true;
        }
        void Say(XElement? solid, string on, string color)
        {
            var given = solid != null && ShapeColors.Read(solid) is { } read ? book.Styles.Resolve(read) : null;
            Put(on, given == null ? "f" : said ? "t" : null);
            var had = (string?)shape.Element?.Attribute(color);
            // What the shape has by a name of Windows' colors is black and white, as the drawing has it.
            if (given is { } white && had == (color == "fillcolor" ? "window [65]" : "windowText [64]") && (white & 0xFFFFFF) == (color == "fillcolor" ? 0xFFFFFFu : 0))
                return;
            if (given is { } rgb && (had == null || Read(had, book) is not { } known || book.Styles.Resolve(known) is not { } old || (old & 0xFFFFFF) != (rgb & 0xFFFFFF)))
                Put(color, "#" + (rgb & 0xFFFFFF).ToString("x6", CultureInfo.InvariantCulture));
        }
        Say(look.Element(A + "solidFill"), "filled", "fillcolor");
        var line = look.Element(A + "ln");
        Say(line?.Element(A + "solidFill"), "stroked", "strokecolor");
        if (line?.Element(A + "solidFill") != null && SheetSections.Number(line, "w") is { } width && width > 1)
            Put("strokeweight", width == 9525 ? null : (width / 12700).ToString("0.##", CultureInfo.InvariantCulture) + "pt");
        var stroke = shape.Element?.Elements(LegacyDrawing.V + "stroke").FirstOrDefault();
        var dash = line?.Element(A + "solidFill") == null ? null : ObjectLook.LegacyDash((string?)line.Element(A + "prstDash")?.Attribute("val"));
        if (shape.Element is { } element && ObjectLook.DashName(dash) != ObjectLook.DashName((string?)stroke?.Attribute("dashstyle")))
        {
            if (stroke == null)
            {
                stroke = new XElement(LegacyDrawing.V + "stroke");
                if (element.Element(LegacyDrawing.V + "fill") is { } fill)
                    fill.AddAfterSelf(stroke);
                else
                    element.AddFirst(stroke);
            }
            stroke.SetAttributeValue("dashstyle", dash);
            if (!stroke.HasAttributes)
                stroke.Remove();
            shape.Changed();
            changed = true;
        }
        return changed;
    }

    /// <summary>Takes a check box's or option button's fill and line over from the VML, which says both by what is not switched off.</summary>
    public static void Look(XElement anchor, XElement shape)
    {
        if (ControlText.ShapeOf(anchor)?.Element(Xdr + "spPr") is not { } look)
            return;
        static bool On(XElement shape, string name, bool usual) => (string?)shape.Attribute(name) is { } said ? !said.StartsWith('f') : usual;
        static string? Rgb(string? said) => said == null ? null : said.IndexOf('[') is >= 0 and var at && int.TryParse(said.AsSpan(at + 1).TrimEnd(']'), NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < 64
            ? (Palette.Default[index] & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture) : said.Contains("windowText", StringComparison.OrdinalIgnoreCase) ? "000000" : said.Contains("window", StringComparison.OrdinalIgnoreCase) ? "FFFFFF"
            : said is ['#', _, _, _, _, _, _, ..] ? said[1..7].ToUpperInvariant() : null;
        XElement? Solid(string name) => Rgb((string?)shape.Attribute(name)) is { } rgb ? new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", rgb))) : null;
        if (On(shape, "filled", true) && Solid("fillcolor") is { } fill)
            look.Element(A + "noFill")?.ReplaceWith(fill);
        if (On(shape, "stroked", true) && Solid("strokecolor") is { } line)
            look.Element(A + "ln")?.ReplaceWith(new XElement(A + "ln", new XAttribute("w", "9525"), line));
    }
}
