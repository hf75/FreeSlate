using System.Xml.Linq;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>The line at a place: around a shape, along a connector, around letters. What was measured of Excel stands in questions/vba/vbaexcel3/02-fills.</summary>
sealed class LineFormat(FormatPlace place)
{
    static readonly XNamespace A = Dml.A;
    const string HiddenLine = "{91240B29-F687-4F45-9708-019B960494DF}";

    /// <summary>The dashes by their numbers for macros (MsoLineDashStyle), from 1 on; the second and third are the same dots with square and round ends.</summary>
    static readonly string[] Dashes = ["solid", "dot", "dot", "dash", "dashDot", "sysDashDotDot", "lgDash", "lgDashDot", "lgDashDotDot", "sysDash", "sysDot", "sysDashDot"];

    /// <summary>How the line is made up (MsoLineStyle), from 1 on.</summary>
    static readonly string[] Compounds = ["sng", "dbl", "thinThick", "thickThin", "tri"];

    /// <summary>The ends (MsoArrowheadStyle), from 1 on, and their lengths and widths (MsoArrowheadLength, MsoArrowheadWidth).</summary>
    static readonly string[] Heads = ["none", "triangle", "arrow", "stealth", "diamond", "oval"], Sizes = ["sm", "med", "lg"];

    public FormatPlace Place => place;

    XElement? Own => place.Properties?.Element(A + "ln");

    XElement? Hidden => Dml.Extension(place.Properties, HiddenLine);

    bool IsHidden => Dml.Fill(Own)?.Name.LocalName == "noFill";

    /// <summary>Whether it would be the line between the points of a chart whose kind has none.</summary>
    bool IsBetween => place.Properties?.Ancestors().FirstOrDefault(e => e.Name.LocalName is "scatterChart" or "stockChart" or "marker")?.Name.LocalName is "scatterChart" or "stockChart";

    /// <summary>Whether a piece of a chart has no line, and none is remembered.</summary>
    public bool IsNone => place.IsOfChart && IsHidden && Hidden == null;

    /// <summary>What the line is with all the style gives: as Excel tells it, and keeps it while it is not seen. Null where there is no line at all.</summary>
    public XElement? Said
    {
        get
        {
            if (IsHidden)
                return Hidden is { } kept ? new XElement(A + "ln", kept.Attributes().Where(a => !a.IsNamespaceDeclaration), kept.Elements()) : null;
            var (own, styled) = (Own, place.StyledLine);
            if (own == null)
                return styled is { } given && Dml.Fill(given)?.Name.LocalName != "noFill" ? given : null;
            if (styled == null)
                return Dml.Fill(own) == null ? null : new XElement(own);
            var made = new XElement(styled);
            foreach (var attribute in own.Attributes())
                made.SetAttributeValue(attribute.Name, attribute.Value);
            foreach (var child in own.Elements().Where(e => e.Name.LocalName != "extLst"))
            {
                if (Dml.IsFill(child))
                    made.Elements().Where(Dml.IsFill).Remove();
                else if (child.Name.LocalName is "prstDash" or "custDash")
                    made.Elements().Where(e => e.Name.LocalName is "prstDash" or "custDash").Remove();
                else if (child.Name.LocalName is "round" or "bevel" or "miter")
                    made.Elements().Where(e => e.Name.LocalName is "round" or "bevel" or "miter").Remove();
                Dml.Put(made, new XElement(child), Dml.LineOrder);
            }
            return made;
        }
    }

    public bool Visible
    {
        get => !IsHidden && Said != null;
        set
        {
            // One the style of a chart leaves out does not come by that alone (measured).
            if (value == Visible || value && IsNone)
                return;
            place.Change(() =>
            {
                var said = Said;
                var properties = place.Made;
                var own = Own is { } there && Dml.Fill(there) == null ? new XElement(there) : null;
                if (value)
                {
                    properties.Elements(A + "ln").Remove();
                    Dml.Extend(properties, HiddenLine, null, place.Order);
                    // Where there never was one the line is black, and as wide as was said (measured on a label).
                    var line = said ?? own ?? new XElement(A + "ln");
                    if (said == null)
                        line.AddFirst(new XElement(A + "solidFill", new XElement(A + "prstClr", new XAttribute("val", "black"))));
                    Dml.Put(properties, line, place.Order);
                }
                else
                {
                    var line = said != null ? new XElement(said) : new XElement(A + "ln");
                    line.Elements().Where(Dml.IsFill).Remove();
                    line.AddFirst(new XElement(A + "noFill"));
                    properties.Elements(A + "ln").Remove();
                    Dml.Put(properties, line, place.Order);
                    if (said != null && !place.IsText)
                        Dml.Extend(properties, HiddenLine, new XElement(Dml.A14 + "hiddenLine", new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), said.Attributes(), said.Elements()), place.Order);
                }
            });
        }
    }

    /// <summary>Changes one thing of the line, whether it is seen or not.</summary>
    void Alter(Action<XElement> change) => place.Change(() =>
    {
        if (IsHidden && Hidden is { } kept)
        {
            change(kept);
            return;
        }
        if (IsHidden && !IsNone)
            return;
        change(Dml.Child(place.Made, "ln", place.Order));
    });

    public ColorSlot Fore => new(place, () => Said is { } line && Dml.Fill(line) is { } fill
        ? fill.Name.LocalName switch { "solidFill" => Dml.Color(fill), "pattFill" => Dml.Color(fill.Element(A + "fgClr")), "gradFill" => Dml.Color(fill.Element(A + "gsLst")?.Element(A + "gs")), _ => null } : null, color => Fill(old =>
    {
        if (old is { Name.LocalName: "pattFill" })
        {
            var made = new XElement(old);
            Dml.Child(made, "fgClr", ["fgClr", "bgClr"]).ReplaceNodes(color);
            return made;
        }
        return new XElement(A + "solidFill", color);
    }));

    /// <summary>The color behind a pattern of the line: white where there is none.</summary>
    public ColorSlot Back => new(place, () => Said is { } line && Dml.Fill(line) is { Name.LocalName: "pattFill" } fill ? Dml.Color(fill.Element(A + "bgClr")) : null, color => Fill(old =>
    {
        if (old is not { Name.LocalName: "pattFill" })
            return old;
        var made = new XElement(old);
        Dml.Child(made, "bgClr", ["fgClr", "bgClr"]).ReplaceNodes(color);
        return made;
    }));

    /// <summary>Gives the line another fill; one that is not seen stays so (measured).</summary>
    void Fill(Func<XElement?, XElement?> change)
    {
        if (Said == null)
        {
            // A color for a line that is not there does not draw one (measured on a label).
            var none = Dml.Child(place.Made, "ln", place.Order);
            if (place.IsOfChart && !IsBetween && change(null) is { } shown)
            {
                Dml.Fill(none)?.Remove();
                none.AddFirst(shown);
            }
            else if (Dml.Fill(none) == null)
                none.AddFirst(new XElement(A + "noFill"));
            return;
        }
        var made = change(Dml.Fill(Said));
        if (made == null)
            return;
        var line = IsHidden && Hidden is { } kept ? kept : Dml.Child(place.Made, "ln", place.Order);
        line.Elements().Where(Dml.IsFill).Remove();
        Dml.Put(line, new XElement(made), Dml.LineOrder);
    }

    /// <summary>The width in points; null where there is no line.</summary>
    public double? Weight
    {
        get => Said is { } line ? Dml.Number(line, "w", 9525) / 12700 : null;
        set => Alter(line => line.SetAttributeValue("w", Dml.Text(value!.Value * 12700)));
    }

    /// <summary>The number of the dash (MsoLineDashStyle); null where there is no line.</summary>
    public int? Dash
    {
        get
        {
            if (Said is not { } line)
                return null;
            var name = (string?)line.Element(A + "prstDash")?.Attribute("val") ?? "solid";
            return name == "dot" ? (string?)line.Attribute("cap") == "rnd" ? 3 : 2 : Array.IndexOf(Dashes, name) + 1;
        }
        set => Alter(line =>
        {
            line.Elements(A + "custDash").Remove();
            Dml.Child(line, "prstDash", Dml.LineOrder).SetAttributeValue("val", Dashes[value!.Value - 1]);
            if (value is 2 or 3)
                line.SetAttributeValue("cap", value == 2 ? "sq" : "rnd");
        });
    }

    public static int DashCount => Dashes.Length;

    /// <summary>How the line is made up of thin and thick ones (MsoLineStyle); null where there is no line.</summary>
    public int? Compound
    {
        get => Said is { } line ? Array.IndexOf(Compounds, (string?)line.Attribute("cmpd") ?? "sng") + 1 : null;
        set => Alter(line => line.SetAttributeValue("cmpd", Compounds[value!.Value - 1]));
    }

    public static int CompoundCount => Compounds.Length;

    /// <summary>Whether the line lies within the shape's edge, not upon it.</summary>
    public bool Inset
    {
        get => (string?)Said?.Attribute("algn") == "in";
        set => Alter(line => line.SetAttributeValue("algn", value ? "in" : "ctr"));
    }

    public double Transparency
    {
        get => Fore.Element is { } color ? 1 - DrawingColors.Alpha(color) : 0;
        set => place.Change(() =>
        {
            if (Said is not { } line)
                return;
            // Excel writes out the whole line then.
            foreach (var color in (Dml.Fill(line)?.Descendants() ?? []).Where(Dml.IsColor))
                DrawingColors.SetAlpha(color, 1 - value);
            foreach (var end in new[] { "headEnd", "tailEnd" })
            {
                if (line.Element(A + end) == null)
                    Dml.Put(line, new XElement(A + end, new XAttribute("type", "none"), new XAttribute("w", "med"), new XAttribute("len", "med")), Dml.LineOrder);
            }
            if (IsHidden && Hidden is { } kept)
                kept.ReplaceNodes(line.Elements());
            else
            {
                place.Made.Elements(A + "ln").Remove();
                Dml.Put(place.Made, line, place.Order);
            }
        });
    }

    /// <summary>The number of a pattern the line is drawn in, 0 for none.</summary>
    public int Pattern
    {
        get => Said is { } line && Dml.Fill(line) is { Name.LocalName: "pattFill" } fill ? FillFormat.PatternNumber((string?)fill.Attribute("prst")) : 0;
        set => place.Change(() => Fill(old => new XElement(A + "pattFill", new XAttribute("prst", FillFormat.PatternName(value)!))));
    }

    static string End(bool begins) => begins ? "headEnd" : "tailEnd";

    static int Index(string[] names, string? name, int usual) => Array.IndexOf(names, name) is >= 0 and var at ? at + 1 : usual;

    /// <summary>What the line begins or ends with (MsoArrowheadStyle).</summary>
    public int Head(bool begins) => Index(Heads, (string?)Said?.Element(A + End(begins))?.Attribute("type"), 1);

    public void SetHead(bool begins, int style) => Alter(line => Dml.Child(line, End(begins), Dml.LineOrder).SetAttributeValue("type", Heads[style - 1]));

    public static int HeadCount => Heads.Length;

    /// <summary>How long or wide what the line begins or ends with is, from 1 to 3.</summary>
    public int HeadSize(bool begins, bool length) => Index(Sizes, (string?)Said?.Element(A + End(begins))?.Attribute(length ? "len" : "w"), 2);

    public void SetHeadSize(bool begins, bool length, int size) => Alter(line => Dml.Child(line, End(begins), Dml.LineOrder).SetAttributeValue(length ? "len" : "w", Sizes[size - 1]));
}
