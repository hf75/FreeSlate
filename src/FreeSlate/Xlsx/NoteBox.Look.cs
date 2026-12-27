using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

// The outline and the look of a note's box.
public sealed partial class NoteBox
{
    // ---- Its outline

    LegacyForm Form => Shape is var shape ? new LegacyForm(shape.Element!, shape.Drawing.TypeOf(shape.Element!)) : null!;

    /// <summary>
    /// The outline of the box, as DrawingML names it: "rect" at first, "roundRect", "ellipse", "cloudCallout" and so on. It can be one of the shapes Excel had before 2007; the later ones have no
    /// place in the old drawing notes stand in. Another one than the rectangle of a new note has its arrow from its middle, and its text in the rectangle the shape leaves it.
    /// </summary>
    /// <exception cref="ArgumentException">The name is none of a shape, or of one that came later.</exception>
    public string Outline
    {
        get => LegacyKinds.OfForm(Form.Number)?.Preset ?? "rect";
        set => SetKind(LegacyKinds.Of(value) ?? throw new ArgumentException($"The box of a note cannot be a \"{value}\".", nameof(value)));
    }

    /// <summary>The outline as macros number it.</summary>
    internal LegacyKinds.Kind? Kind => LegacyKinds.OfForm(Form.Number);

    internal void SetKind(LegacyKinds.Kind kind)
    {
        if (Kind == kind && (kind.Number != 1 || !Form.IsTextBox))
            return;
        var filled = Seen.Fill != null;
        Change(shape =>
        {
            var element = shape.Element!;
            // Three have elements of their own, the others name the type of their number.
            element.Name = V + (kind.Number switch { 1 => "rect", 5 => "roundrect", 9 => "oval", _ => "shape" });
            foreach (var name in new XName[] { "type", O + "spt", "adj", "arcsize", "path", "coordsize", "coordorigin" })
                shape.Put(name, null);
            shape.Changed();
            if (element.Name.LocalName == "shape")
            {
                shape.Drawing.AddType(LegacyKinds.TypeId(kind.Form), LegacyKinds.Type(kind));
                shape.Put("type", "#" + LegacyKinds.TypeId(kind.Form));
                // Excel takes a type for one of its own only where every word of it is the same, but the number of the form at the shape itself always (measured).
                shape.Put(O + "spt", kind.Form.ToString(CultureInfo.InvariantCulture));
            }
            else if (kind.Number == 5)
                shape.Put("arcsize", "10923f");
            shape.Put("filled", !filled ? "f" : Xls.ArtForms.IsOpen(kind.Form) ? "t" : null);
        });
        Refit();
    }

    /// <summary>The numbers that say the outline's proportions, as macros have them; those it does not have are not listed.</summary>
    internal IReadOnlyList<double> Adjustments
    {
        get
        {
            if (Form is var form && LegacyKinds.OfForm(form.Number) is not { } kind)
                return [];
            return [.. kind.Proportions.TakeWhile(p => p.IsTold).Select((p, i) => p.Told(i < form.Numbers.Count ? form.Numbers[i] : p.Usual))];
        }
    }

    /// <summary>Gives the outline another proportion, no further than its handle goes in Excel.</summary>
    internal void Adjust(int index, double value)
    {
        Change(shape =>
        {
            if (Form is var form && LegacyKinds.OfForm(form.Number) is not { } kind || index >= kind.Proportions.Count)
                return;
            var numbers = kind.Proportions.Select((p, i) => i == index ? p.Of(value) : i < form.Numbers.Count ? (int)Math.Round(form.Numbers[i]) : p.Usual).ToList();
            if (shape.Element!.Name.LocalName == "roundrect")
                shape.Put("arcsize", ((long)Math.Round(numbers[0] * 65536.0 / 21600)).ToString(CultureInfo.InvariantCulture) + "f");
            else
                shape.Put("adj", string.Join(",", numbers.Select(n => n.ToString(CultureInfo.InvariantCulture))));
        });
        Refit();
    }

    // ---- Its look

    SheetNotes.Look Seen => Shape is var shape ? SheetNotes.LookOf(shape.Element!, shape.Drawing.TypeOf(shape.Element!)) : null!;

    static string Hex(RgbColor color) => "#" + color.ToHex().TrimStart('#').ToLowerInvariant()[..6];

    /// <summary>A child of the shape with an attribute given or taken away; made where it says something new.</summary>
    static void Say(LegacyShape shape, string child, string attribute, string? value)
    {
        var element = shape.Element!.Elements(V + child).FirstOrDefault();
        if (element == null)
        {
            if (value == null)
                return;
            element = new XElement(V + child);
            if (child == "stroke" && shape.Element.Elements(V + "fill").LastOrDefault() is { } fill)
                fill.AddAfterSelf(element);
            else
                shape.Element.AddFirst(element);
        }
        if ((string?)element.Attribute(attribute) == value)
            return;
        element.SetAttributeValue(attribute, value);
        shape.Changed();
    }

    /// <summary>The look while it is changed: an element with the properties of a newer shape.</summary>
    XElement? held;

    /// <summary>Its fill, line and shadow as the markup of newer shapes says them.</summary>
    internal XElement Properties => (held ?? Told()).Elements().First();

    /// <summary>Does a change to the <see cref="Properties"/>, and takes over what became of them.</summary>
    internal void Alter(Action change)
    {
        if (held != null)
        {
            change();
            return;
        }
        var before = Told();
        held = new XElement(before);
        try
        {
            change();
            Take(before.Elements().First(), held.Elements().First());
        }
        finally
        {
            held = null;
        }
    }

    /// <summary>The part whose relationships name the pictures of fills.</summary>
    internal string Part => Shape.Drawing.Part;

    /// <summary>Whether its ground, or its line, still has the color Windows gives hints, as those of new notes.</summary>
    internal bool HasHintFill => HasHint("fillcolor", "[80]");

    /// <inheritdoc cref="HasHintFill"/>
    internal bool HasHintLine => HasHint("strokecolor", "[81]");

    // ---- Colors by number: behind the color its shape says the number it was given by, and how it was tinted since: "#ff8080 [10 lighten(127)]" (measured)

    /// <summary>Where the shape says a color: its fill's two, its line's and its shadow's.</summary>
    internal enum Painted { Ground, Behind, Line, Shade }

    [GeneratedRegex(@"\[\s*(?:(\d+)|rgb\((\d+),\s*(\d+),\s*(\d+)\))(?:\s+(lighten|darken)\((\d+)\))?\s*\]", RegexOptions.IgnoreCase)]
    private static partial Regex Origin();

    string? Said(Painted which) => which switch
    {
        Painted.Ground => (string?)Shape.Element!.Attribute("fillcolor"),
        Painted.Line => (string?)Shape.Element!.Attribute("strokecolor"),
        Painted.Behind => (string?)Shape.Element!.Element(V + "fill")?.Attribute("color2"),
        _ => (string?)Shape.Element!.Element(V + "shadow")?.Attribute("color"),
    };

    /// <summary>The number the color was given by; null for one that was not.</summary>
    internal int? NumberOf(Painted which) => Said(which) is { } said && Origin().Match(said) is { Success: true } match && int.TryParse(match.Groups[1].ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : null;

    /// <summary>How much lighter, or darker below 0, the color was made.</summary>
    internal double TintOf(Painted which)
    {
        if (Said(which) is not { } said || Origin().Match(said) is not { Success: true } match || !int.TryParse(match.Groups[6].ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture, out var part))
            return 0;
        return match.Groups[5].Value.StartsWith("l", StringComparison.OrdinalIgnoreCase) ? 1 - part / 255.0 : part / 255.0 - 1;
    }

    /// <summary>Gives a color by its number, or makes the one it has lighter or darker.</summary>
    /// <param name="number">The number; null for the color it has, as it was before it was tinted.</param>
    internal void Paint(Painted which, int? number, double tint = 0)
    {
        var match = Origin().Match(Said(which) ?? "");
        double Part(int group) => int.Parse(match.Groups[group].ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture) / 255.0;
        number ??= NumberOf(which);
        var own = number is { } palette ? Rgb(DrawingColors.Value(Sheet.Workbook.DrawingColors, DrawingColors.Scheme(Sheet.Workbook, palette, ofNote: true) ?? throw new ArgumentOutOfRangeException(nameof(number))))
            : match.Groups[2].Success ? new RgbColor(Part(2), Part(3), Part(4)) : SheetNotes.Color(Said(which)) ?? RgbColor.White;
        static int Byte(double part) => (int)Math.Round(part * 255);
        var part = (int)((1 - Math.Abs(tint)) * 255 + 1e-3);
        double Tinted(double value) => (tint > 0 ? 255 - (255 - Byte(value)) * part / 255 : Byte(value) * part / 255) / 255.0;
        var origin = number is { } given ? given.ToString(CultureInfo.InvariantCulture) : string.Create(CultureInfo.InvariantCulture, $"rgb({Byte(own.R)},{Byte(own.G)},{Byte(own.B)})");
        var said = tint != 0 ? Hex(new RgbColor(Tinted(own.R), Tinted(own.G), Tinted(own.B))) + string.Create(CultureInfo.InvariantCulture, $" [{origin} {(tint > 0 ? "lighten" : "darken")}({part})]")
            : Hex(own) + (number != null ? $" [{origin}]" : "");
        Change(shape =>
        {
            if (which == Painted.Ground)
                shape.Put("fillcolor", said);
            else if (which == Painted.Line)
                shape.Put("strokecolor", said);
            else
                Say(shape, which == Painted.Behind ? "fill" : "shadow", which == Painted.Behind ? "color2" : "color", said);
        });
    }

    /// <summary>Whether its ground has the color Windows gives paper, however that is painted.</summary>
    internal bool HasPaperFill => HasHint("fillcolor", "[65]");

    /// <summary>Gives the ground the color Windows gives paper.</summary>
    internal void PaintPaper() => Change(shape => shape.Put("fillcolor", "window [65]"));

    bool HasHint(string attribute, string number) => ((string?)Shape.Element!.Attribute(attribute))?.EndsWith(number, StringComparison.Ordinal) == true;

    /// <summary>
    /// Its fill and its line, with all the ways shapes have: gradients, patterns and pictures. The box keeps them in the older markup, which has gradients along a line and from a point, in colors
    /// that no longer follow the theme.
    /// </summary>
    public ShapeLook Look => new(() => held ?? Told(), "spPr", Alter, 9525, ["spPr"]) { Home = () => (Sheet.Workbook, Part) };

    XElement Told()
    {
        XNamespace a = Dml.A;
        static XElement Solid(XNamespace a, RgbColor? color) => color is { } own ? new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", own.ToHex().TrimStart('#')[..6]))) : new XElement(a + "noFill");
        var (shape, look) = (Shape, Seen);
        var properties = new XElement(a + "spPr",
            new XElement(a + "ln", new XAttribute("w", (long)Math.Round(look.Weight * 12700)), Solid(a, look.Line), look.Dash is { } dash ? new XElement(a + "prstDash", new XAttribute("val", dash)) : null));
        // Two points to the right and down where the box does not say it, as Excel tells it of a new note, whose shadow is not seen (measured).
        var (distance, direction) = (Math.Sqrt(look.Across * look.Across + look.Down * look.Down), Math.Atan2(look.Down, look.Across) * 180 / Math.PI);
        EffectFormat.Lay(properties, new XElement(a + "outerShdw", new XAttribute("dist", Dml.Text(distance * 12700)), new XAttribute("dir", Dml.Text((direction % 360 + 360) % 360 * 60000)),
            new XAttribute("algn", "ctr"), new XAttribute("rotWithShape", "0"),
            new XElement(a + "srgbClr", new XAttribute("val", look.Shade.ToHex().TrimStart('#')[..6]), look.Shade.A < 1 ? new XElement(a + "alpha", new XAttribute("val", Dml.Text(look.Shade.A * 100000))) : null)), look.Shadow != null,
            (string?)shape.Element!.Elements(V + "shadow").FirstOrDefault()?.Attribute("obscured") is "t" or "true");
        var package = Sheet.Workbook.Package;
        LegacyFill.Tell(properties, shape.Element!, shape.Drawing.TypeOf(shape.Element!),
            id => package.Relationship(shape.Drawing.Part, id) is { External: false } picture && package.Exists(picture.Target) ? package.ReadBytes(picture.Target) : null);
        return new XElement("box", properties);
    }

    void Take(XElement before, XElement now)
    {
        var weighed = false;
        Change(shape => weighed = Take(shape, before, now));
        if (weighed)
            Refit();
    }

    /// <summary>Gives the shape what was changed; whether its line got another width.</summary>
    bool Take(LegacyShape shape, XElement before, XElement now)
    {
        var weighed = false;
        Renew(shape);
        XNamespace a = Dml.A;
        static string Fill(XElement properties) => string.Concat((string?)properties.Attribute(FillFormat.ForeName), " ", (string?)properties.Attribute(FillFormat.BackName), " ", Dml.Fill(properties)?.ToString(), FillFormat.Unseen(properties)?.ToString());
        if (Fill(before) != Fill(now))
            LegacyFill.Give(shape, now, Sheet.Workbook, shape.Drawing.Part);
        var (old, line) = (before.Element(a + "ln"), now.Element(a + "ln"));
        if (!XNode.DeepEquals(old, line))
        {
            if (!XNode.DeepEquals(Dml.Fill(old), Dml.Fill(line)))
            {
                var color = Dml.Fill(line) is { Name.LocalName: not "noFill" } fill ? Dml.Color(fill) ?? fill.Descendants().FirstOrDefault(Dml.IsColor) : null;
                Stroke(shape, color == null ? null : Rgb(DrawingColors.Value(Sheet.Workbook.DrawingColors, color)));
            }
            if (Dml.Number(line, "w") is { } width && width != Dml.Number(old, "w"))
            {
                Weigh(shape, width / 12700);
                weighed = true;
            }
            string? Dash(XElement? line) => (string?)line?.Element(a + "prstDash")?.Attribute("val") is { } name and not "solid" ? name : null;
            if (Dash(line) != Dash(old))
                Say(shape, "stroke", "dashstyle", DashOf(Dash(line)));
        }
        var ((shadow, seen), (cast, wasSeen)) = (EffectFormat.Laid(now), EffectFormat.Laid(before));
        if (seen != wasSeen || !XNode.DeepEquals(cast, shadow))
        {
            Cast(shape, seen);
            var (distance, direction) = (Dml.Number(shadow, "dist", 0) / 12700, Dml.Number(shadow, "dir", 0) / 60000 * Math.PI / 180);
            var (across, down) = (Math.Round(distance * Math.Cos(direction), 2), Math.Round(distance * Math.Sin(direction), 2));
            Say(shape, "shadow", "offset", across == 2 && down == 2 ? null : Points(across) + "," + Points(down));
            var color = Dml.Color(shadow);
            Say(shape, "shadow", "opacity", DrawingColors.Alpha(color) is < 1 and var alpha ? ((long)Math.Round(alpha * 65536)).ToString(CultureInfo.InvariantCulture) + "f" : null);
            if (color != null && !XNode.DeepEquals(color, Dml.Color(cast)))
                Say(shape, "shadow", "color", Hex(Rgb(DrawingColors.Value(Sheet.Workbook.DrawingColors, color))));
        }
        if (EffectFormat.IsObscured(now) != EffectFormat.IsObscured(before))
            Say(shape, "shadow", "obscured", EffectFormat.IsObscured(now) ? "t" : null);
        return weighed;
    }

    static readonly string?[] Modes = [null, "grayScale", "lightGrayScale", "inverseGray", "grayOutline", "blackTextAndLines", "highContrast", "black", "white", "undrawn"];

    /// <summary>How the box is printed without colors, as macros number it from 1 on (MsoBlackWhiteMode).</summary>
    internal int BlackWhiteMode
    {
        get => (string?)Shape.Element!.Attribute(O + "bwmode") is { } mode ? Math.Max(0, Array.FindIndex(Modes, m => string.Equals(m, mode, StringComparison.OrdinalIgnoreCase))) + 1 : 1;
        set => Change(shape => shape.Put(O + "bwmode", Modes[value - 1]));
    }

    static RgbColor Rgb(int bgr) => new((bgr & 255) / 255.0, (bgr >> 8 & 255) / 255.0, (bgr >> 16 & 255) / 255.0);

    /// <summary>The color the box is filled with, the first of several; null for one that is not filled.</summary>
    public RgbColor? Fill
    {
        get => Seen.Fill;
        set => Alter(() =>
        {
            var fill = new FillFormat(new NotePlace(this));
            fill.Visible = value != null;
            if (value is not { } color)
                return;
            fill.MakeSolid();
            fill.Fore.Set(DrawingColors.Rgb((int)Math.Round(color.R * 255) | (int)Math.Round(color.G * 255) << 8 | (int)Math.Round(color.B * 255) << 16));
        });
    }

    /// <summary>How much of what lies below shows through the fill, from 0 to 1.</summary>
    public double FillTransparency
    {
        get => 1 - Seen.Opacity;
        set
        {
            if (value is not (>= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A part is between 0 and 1.");
            Change(shape => Say(shape, "fill", "opacity", value == 0 ? null : ((long)Math.Round((1 - value) * 65536)).ToString(CultureInfo.InvariantCulture) + "f"));
        }
    }

    /// <summary>The color of the outline; null for a box without one, to which no arrow leads either.</summary>
    public RgbColor? Line
    {
        get => Seen.Line;
        set => Change(shape => Stroke(shape, value));
    }

    /// <summary>
    /// Writes the colors of a box in the color older versions wrote as Excel does today: whatever is said of its line and its shadow, it gives such a box the usual ones, so that others would not hold.
    /// </summary>
    static void Renew(LegacyShape shape)
    {
        if (!((string?)shape.Element!.Attribute("fillcolor") ?? "").Equals(SheetNotes.Older, StringComparison.OrdinalIgnoreCase))
            return;
        shape.Put("fillcolor", "infoBackground [80]");
        shape.Put("strokecolor", "none [81]");
        Say(shape, "stroke", "color", null);
        if (shape.Element!.Elements(V + "shadow").Any())
            Say(shape, "shadow", "color", "none [81]");
    }

    static void Stroke(LegacyShape shape, RgbColor? value)
    {
        Renew(shape);
        shape.Put("stroked", value == null ? "f" : null);
        Say(shape, "stroke", "on", null);
        if (value is not { } color)
            return;
        shape.Put("strokecolor", Hex(color));
        Say(shape, "stroke", "color", null);
    }

    /// <summary>How wide the outline is.</summary>
    public double LineWidth
    {
        get => Seen.Weight;
        set
        {
            if (value is not (>= 0 and <= 1584))
                throw new ArgumentOutOfRangeException(nameof(value), value, "An outline is up to 1584 points wide.");
            Change(shape => Weigh(shape, value));
            Refit();
        }
    }

    static void Weigh(LegacyShape shape, double points)
    {
        shape.Put("strokeweight", Points(points));
        Say(shape, "stroke", "weight", null);
    }

    /// <summary>How the outline is broken, as DrawingML names it ("dash", "sysDot"); null for a solid one.</summary>
    public string? LineDash
    {
        get => Seen.Dash;
        set => Change(shape => Say(shape, "stroke", "dashstyle", DashOf(value)));
    }

    static string? DashOf(string? name) => name switch
    {
        null or "solid" => null,
        "sysDash" => "shortdash",
        "sysDot" => "shortdot",
        "sysDashDot" => "shortdashdot",
        "sysDashDotDot" => "shortdashdotdot",
        "dot" => "dot",
        "dashDot" => "dashdot",
        "lgDash" => "longdash",
        "lgDashDot" => "longdashdot",
        "lgDashDotDot" => "longdashdotdot",
        _ => "dash",
    };

    public bool HasShadow
    {
        get => Seen.Shadow != null;
        set => Change(shape => Cast(shape, value));
    }

    static void Cast(LegacyShape shape, bool on)
    {
        Renew(shape);
        var without = !shape.Element!.Elements(V + "shadow").Any();
        Say(shape, "shadow", "on", on ? "t" : null);
        if (on && without)
            Say(shape, "shadow", "color", "none [81]");
    }
}

/// <summary>The look of a note's box, for those who read and change looks at their places.</summary>
sealed class NotePlace(NoteBox box) : FormatPlace(box.Sheet.Workbook, () => box.Properties, () => box.Properties, box.Alter, Dml.ShapeOrder)
{
    public override bool IsNote => true;

    public NoteBox Box => box;

    public override string PicturePart => box.Part;
}
