using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>How the texts of a piece of a chart look: a title, a legend, the labels of an axis or of a series, or all texts of the chart.</summary>
public sealed class ChartText
{
    static readonly string[] Letters = ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"];

    readonly Func<XElement> owner;
    readonly Action<Action> change;
    readonly string[] order;

    internal ChartText(Func<XElement> owner, Action<Action> change, string[] order)
    {
        this.owner = owner;
        this.change = change;
        this.order = order;
    }

    /// <summary>Whether the pieces of a text written out are to say each how their letters are, as those of a single label do.</summary>
    internal bool Written { get; init; }

    /// <summary>The pieces that take these letters over, too, and how much larger theirs are: all of a chart take those of the chart.</summary>
    internal Func<IEnumerable<(XElement Piece, double Size)>>? Pieces { get; init; }

    /// <summary>The looks that say how the letters are: of the texts to come, and of those written out in a title.</summary>
    IEnumerable<XElement> Looks(XElement element, bool make)
    {
        // The newer kinds of charts say the same in a namespace of their own.
        var ns = element.Name.Namespace;
        var newer = ns == Charts.ExtendedXml.Cx;
        var body = element.Element(ns + "txPr");
        // Those write the letters of a title out beside its text, too.
        foreach (var written in new[] { element.Element(ns + "tx")?.Element(ns + "rich"), newer ? body : null })
        {
            foreach (var paragraph in written?.Elements(A + "p") ?? [])
            {
                if (make && !newer && paragraph.Element(A + "pPr")?.Element(A + "defRPr") == null)
                {
                    if (paragraph.Element(A + "pPr") == null)
                        paragraph.AddFirst(new XElement(A + "pPr"));
                    paragraph.Element(A + "pPr")!.Add(new XElement(A + "defRPr"));
                }
                foreach (var run in paragraph.Elements(A + "r"))
                {
                    if (run.Element(A + "rPr") == null && make && (newer || Written))
                        run.AddFirst(new XElement(A + "rPr"));
                    // Of the classic kinds the paragraph says it; a piece that says something else has to be told, too.
                    if (run.Element(A + "rPr") is { } look && (newer || Written || look.HasElements || look.Attributes().Any(a => a.Name.LocalName is not ("lang" or "altLang" or "dirty" or "err"))))
                        yield return look;
                }
                if (paragraph.Element(A + "pPr")?.Element(A + "defRPr") is { } usual && written != body)
                    yield return usual;
            }
        }
        if (body == null && make && (element.Element(ns + "tx")?.Element(ns + "rich") == null))
        {
            body = new XElement(ns + "txPr", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XElement(A + "defRPr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));
            Put(element, body, order);
        }
        if (body?.Element(A + "p") is not { } first)
            yield break;
        if (make && first.Element(A + "pPr")?.Element(A + "defRPr") == null)
            SheetSections.Child(SheetSections.Child(first, "pPr", "pPr"), "defRPr", "defRPr");
        if (first.Element(A + "pPr")?.Element(A + "defRPr") is { } own)
            yield return own;
    }

    /// <summary>What the letters say of themselves: the first piece of the text that says it, else the text to come.</summary>
    T? Said<T>(Func<XElement, T?> read) => Looks(owner(), false).Select(read).FirstOrDefault(said => said != null);

    void Each(Action<XElement> set) => Each((look, _) => set(look));

    void Each(Action<XElement, double> set) => change(() =>
    {
        foreach (var (piece, size) in (Pieces?.Invoke() ?? []).Prepend((owner(), 1)).ToList())
        {
            foreach (var look in Looks(piece, true).ToList())
                set(look, size);
            // Labels that take over the letters of the whole chart no longer have a box fitted to them (measured: the insets of
            // 38100 and 19050 and the fitting go).
            if (Pieces != null && piece.Name == C + "dLbls" && piece.Element(C + "txPr")?.Element(A + "bodyPr") is { } box)
            {
                box.RemoveNodes();
                box.Attributes().Where(a => a.Name.LocalName is "lIns" or "tIns" or "rIns" or "bIns").Remove();
            }
        }
    });

    /// <summary>The name of the font; null for the theme's, or the chart's own.</summary>
    public string? FontName
    {
        get => Said(look => (string?)look.Element(A + "latin")?.Attribute("typeface")) is { } name && !name.StartsWith('+') ? name : null;
        set => Each(look =>
        {
            // The classic kinds name it for the letters of eastern Asia, too.
            foreach (var (script, usual) in new[] { ("latin", "+mn-lt"), ("ea", "+mn-ea"), ("cs", "+mn-cs") })
            {
                if (script != "ea" || !look.Ancestors().Any(e => e.Name.Namespace == Charts.ExtendedXml.Cx))
                    SheetSections.Child(look, script, Letters).ReplaceAttributes(new XAttribute("typeface", value ?? usual));
            }
        });
    }

    /// <summary>The size of the letters in points; null for the chart's own.</summary>
    public double? FontSize
    {
        get => Said(look => SheetSections.Number(look, "sz")) / 100;
        set
        {
            if (value is < 1 or > 409)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Letters are 1 to 409 points large.");
            Each((look, scale) => look.SetAttributeValue("sz", value is { } size ? ((int)Math.Round(size * scale * 100)).ToString(CultureInfo.InvariantCulture) : null));
        }
    }

    public bool Bold { get => Said(look => (string?)look.Attribute("b")) is "1" or "true"; set => Each(look => look.SetAttributeValue("b", value ? "1" : "0")); }

    public bool Italic { get => Said(look => (string?)look.Attribute("i")) is "1" or "true"; set => Each(look => look.SetAttributeValue("i", value ? "1" : "0")); }

    /// <summary>The color of the letters; null for the chart's own.</summary>
    public StyleColor? Color
    {
        get => Said(look => look.Element(A + "solidFill")) is { } fill ? ShapeColors.Read(fill) : null;
        set => Each(look =>
        {
            look.Elements().Where(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill").Remove();
            if (value is { } color)
                Put(look, ShapeColors.Fill(color), Letters);
        });
    }

    /// <summary>Whether the letters stand one beneath the other.</summary>
    public bool Stacked
    {
        get
        {
            var element = owner();
            var ns = element.Name.Namespace;
            return (string?)(element.Element(ns + "tx")?.Element(ns + "rich") ?? element.Element(ns + "txPr"))?.Element(A + "bodyPr")?.Attribute("vert") is "wordArtVert";
        }
        set
        {
            if (value != Stacked)
                Turn(value ? 0 : null, value ? "wordArtVert" : "horz");
        }
    }

    void Turn(int? rotation, string way) => change(() =>
    {
        var element = owner();
        var ns = element.Name.Namespace;
        _ = Looks(element, true).Count();
        foreach (var body in new[] { element.Element(ns + "tx")?.Element(ns + "rich"), element.Element(ns + "txPr") })
        {
            body?.Element(A + "bodyPr")?.SetAttributeValue("rot", (rotation is { } degrees ? -degrees * 60000L : -60000000).ToString(CultureInfo.InvariantCulture));
            if (body?.Element(A + "bodyPr") is { } said && (way != "horz" || said.Attribute("vert") != null))
                said.SetAttributeValue("vert", way);
        }
    });

    /// <summary>How far the texts are turned, counterclockwise in degrees from -90 to 90; null where Excel turns them as the room asks.</summary>
    public int? Rotation
    {
        get
        {
            var element = owner();
            var ns = element.Name.Namespace;
            var body = (element.Element(ns + "tx")?.Element(ns + "rich") ?? element.Element(ns + "txPr"))?.Element(A + "bodyPr");
            return SheetSections.Number(body, "rot") is { } turned && Math.Abs(turned) <= 5400000 ? (int)Math.Round(-turned / 60000) : null;
        }
        set
        {
            if (value is < -90 or > 90)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Texts of a chart are turned by -90 to 90 degrees.");
            Turn(value, "horz");
        }
    }
}
