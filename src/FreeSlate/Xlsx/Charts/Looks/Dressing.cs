using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts.Looks;

using static ChartXml;

/// <summary>What a piece looked like when it was made: what is changed of it before it gets the looks of the chart's style stays.</summary>
sealed class FreshLooks
{
    /// <summary>A sign, or a size of signs, that was asked for.</summary>
    public const string Own = "own";

    public XElement? Shape, Letters;

    public string? Symbol, Size;

    /// <summary>Notes the looks of new markup.</summary>
    /// <param name="made">The markup.</param>
    /// <param name="all">Whether all pieces in it are new, not it alone.</param>
    public static void Mark(XElement made, bool all = true)
    {
        foreach (var piece in (all ? made.DescendantsAndSelf() : [made]).Where(e => e.Name.LocalName is not ("spPr" or "txPr" or "rich" or "tx") && (e.Element(C + "spPr") ?? e.Element(C + "txPr")) != null).ToList())
        {
            piece.RemoveAnnotations<FreshLooks>();
            piece.AddAnnotation(new FreshLooks
            {
                Shape = piece.Element(C + "spPr") is { } shape ? new XElement(shape) : null,
                Letters = Dressing.BodiesOf(piece).SelectMany(b => b.Descendants(A + "defRPr")).FirstOrDefault() is { } letters ? new XElement(letters) : null,
                Symbol = Val(piece, "symbol"), Size = Val(piece, "size"),
            });
        }
    }
}

/// <summary>
/// Gives pieces of a chart other looks as Excel does (measured): each setting by itself, those that somebody changed stay. Changed is what looks otherwise than the look the piece had from its style; where that
/// is not known, everything that is said.
/// </summary>
static class Dressing
{
    static bool IsFill(XElement element) => element.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" && element.Name.Namespace == A;

    static XElement? FillOf(XElement? properties) => properties?.Elements().FirstOrDefault(IsFill);

    /// <summary>Markup as text to compare: attributes in one order, without what says nothing.</summary>
    static string Said(XElement? element) => element == null ? "" : $"<{element.Name.LocalName} {string.Join(' ', element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("rotWithShape" or "flip"))
        .OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => $"{a.Name.LocalName}={a.Value}"))}>{string.Concat(element.Elements().Where(e => e.Name.LocalName is not ("extLst" or "tileRect")).Select(Said))}</>";

    public static bool Same(XElement? a, XElement? b) => Said(a) == Said(b);

    /// <summary>What a piece has then: what it says itself where that is its own, else what the new look says.</summary>
    static XElement? Choose(XElement? said, XElement? was, bool known, XElement? now) => said != null && !(known && Same(said, was)) ? said : now;

    static XElement? Copy(XElement? element) => element == null ? null : new XElement(element);

    static bool IsOff(XElement? line) => line?.Element(A + "noFill") != null;

    /// <summary>The usual values of the settings of lines, where nothing is said of them.</summary>
    static string? Usual(string name) => name switch { "cap" => "flat", "cmpd" => "sng", "algn" => "ctr", _ => null };

    static readonly string[] lineSettings = ["w", "cap", "cmpd", "algn"];

    /// <summary>Whether a line that is not seen has a width Excel gave it by itself.</summary>
    static bool IsChosen(XElement line, string setting) => setting == "w" && IsOff(line) && (string?)line.Attribute("w") is "19050" or "25400" or "28575" or "38100";

    /// <summary>A line of the new look with what was changed of the one there is.</summary>
    static XElement? Line(XElement? said, XElement? was, bool known, XElement? now)
    {
        if (said == null || now == null)
            return Copy(said ?? now);
        // One that was switched off stays so, whole.
        if (IsOff(said) && !(known && IsOff(was)))
            return Copy(said);
        var made = new XElement(A + "ln");
        foreach (var name in lineSettings)
        {
            var (own, old) = ((string?)said.Attribute(name), (string?)was?.Attribute(name));
            var kept = own != null && !(known && (own == old || own == (old ?? Usual(name)) || IsChosen(said, name)));
            made.SetAttributeValue(name, kept ? own : (string?)now.Attribute(name));
        }
        foreach (var other in said.Attributes().Where(a => !a.IsNamespaceDeclaration && !lineSettings.Contains(a.Name.LocalName)))
            made.SetAttributeValue(other.Name, other.Value);
        made.Add(Copy(Choose(FillOf(said), FillOf(was), known, FillOf(now))));
        foreach (var names in new[] { new[] { "prstDash", "custDash" }, ["round", "bevel", "miter"], ["headEnd"], ["tailEnd"] })
        {
            XElement? Part(XElement? line) => line?.Elements().FirstOrDefault(e => names.Contains(e.Name.LocalName));
            made.Add(Copy(Choose(Part(said), Part(was), known, Part(now))));
        }
        return made;
    }

    /// <summary>What is said of a shape (c:spPr) that its style does not say: what somebody changed; null for nothing.</summary>
    /// <param name="said">What is said.</param>
    /// <param name="was">What the style says.</param>
    /// <param name="fill">Whether to tell of the fill.</param>
    /// <param name="line">Whether to tell of the line.</param>
    public static XElement? Own(XElement? said, XElement? was, bool fill, bool line)
    {
        if (said == null || was == null)
            return Copy(said);
        static XElement? Mine(XElement? mine, XElement? old) => mine == null || Same(mine, old) ? null : new XElement(mine);
        // The edges of a body in space follow its line.
        static XElement? Form(XElement? shape)
        {
            var form = Copy(shape?.Element(A + "sp3d"));
            form?.SetAttributeValue("contourW", null);
            form?.Elements(A + "contourClr").Remove();
            return form is { HasElements: false, HasAttributes: false } ? null : form;
        }
        var made = new XElement(C + "spPr", fill ? Mine(FillOf(said), FillOf(was)) : null, line ? OwnLine(said.Element(A + "ln"), was.Element(A + "ln")) : null,
            Mine(said.Element(A + "effectLst"), was.Element(A + "effectLst") ?? new XElement(A + "effectLst")), Mine(said.Element(A + "scene3d"), was.Element(A + "scene3d")), Mine(Form(said), Form(was)));
        return made.HasElements ? made : null;
    }

    /// <summary>What somebody changed of a line.</summary>
    static XElement? OwnLine(XElement? said, XElement? was)
    {
        if (said == null)
            return null;
        if (IsOff(said) && !IsOff(was))
            return new XElement(said);
        var made = new XElement(A + "ln");
        foreach (var name in lineSettings)
        {
            if ((string?)said.Attribute(name) is { } own && own != ((string?)was?.Attribute(name) ?? Usual(name)) && !IsChosen(said, name))
                made.SetAttributeValue(name, own);
        }
        foreach (var part in said.Elements())
        {
            var old = was?.Elements().FirstOrDefault(e => IsFill(part) ? IsFill(e) : e.Name == part.Name);
            if (!Same(part, old))
                made.Add(new XElement(part));
        }
        return made.HasElements || made.HasAttributes ? made : null;
    }

    /// <summary>Gives a piece the shape of a look.</summary>
    /// <param name="holder">The piece.</param>
    /// <param name="was">The look it had from its style; null where that is not known.</param>
    /// <param name="now">The look it is to have (c:spPr).</param>
    /// <param name="solid">Whether its edges in space follow its line.</param>
    public static void Shape(XElement holder, XElement? was, XElement now, bool solid)
    {
        var known = was != null;
        if (holder.Element(C + "spPr") is not { } said)
        {
            Put(holder, new XElement(now), LookSource.OrderOf(holder));
            return;
        }
        var (had, line) = (said.Element(A + "ln"), Line(said.Element(A + "ln"), was?.Element(A + "ln"), known, now.Element(A + "ln")));
        var fill = Copy(Choose(FillOf(said), FillOf(was), known, FillOf(now)));
        // A line that was switched off gets no shadow either.
        var off = IsOff(had) && !(known && IsOff(was!.Element(A + "ln"))) && FillOf(now) == null;
        XElement? Part(XElement? shape, string name) => shape?.Element(A + name);
        // Nothing said of effects is as much as none.
        var plain = new XElement(A + "effectLst");
        var effects = off ? Copy(Part(said, "effectLst")) : Copy(Choose(Part(said, "effectLst"), Part(was, "effectLst") ?? plain, known, Part(now, "effectLst")));
        var (scene, form) = (Copy(Choose(Part(said, "scene3d"), Part(was, "scene3d"), known, Part(now, "scene3d"))), Copy(Choose(Part(said, "sp3d"), Part(was, "sp3d"), known, Part(now, "sp3d"))));
        if (solid && form != null && line != null && !Same(line, now.Element(A + "ln")) && form.Element(A + "contourClr") is { } edge && line.Element(A + "solidFill")?.Elements().FirstOrDefault() is { } color)
        {
            edge.ReplaceNodes(new XElement(color));
            form.SetAttributeValue("contourW", (string?)line.Attribute("w"));
        }
        var before = said.Elements().Where(e => e.Name.LocalName is "xfrm" or "custGeom" or "prstGeom").ToList();
        var after = said.Elements().Where(e => !IsFill(e) && e.Name.LocalName is not ("xfrm" or "custGeom" or "prstGeom" or "ln" or "effectLst" or "scene3d" or "sp3d")).ToList();
        said.ReplaceNodes(before, fill, line, effects, scene, form, after);
    }

    /// <summary>Tells the points of a series that have looks of their own what was changed of all: the shape, and the form, the size and the shape of their signs.</summary>
    /// <param name="series">The series.</param>
    /// <param name="was">The shape it had (c:spPr); null for none.</param>
    /// <param name="sign">The sign it had (c:marker); null for none.</param>
    public static void Tell(XElement series, XElement? was, XElement? sign)
    {
        var (shape, marker) = (Own(series.Element(C + "spPr"), was, true, true), series.Element(C + "marker"));
        var look = marker == null ? null : Own(marker.Element(C + "spPr"), sign?.Element(C + "spPr"), true, true);
        foreach (var point in series.Elements(C + "dPt").ToList())
        {
            Take(point, shape);
            if (point.Element(C + "marker") is not { } own || marker == null)
                continue;
            foreach (var name in new[] { "symbol", "size" })
            {
                if (Val(marker, name) is { } value && value != Val(sign, name))
                    Set(own, name, value, Marker);
            }
            if (Val(own, "symbol") == "none")
                own.Elements().Where(e => e.Name.LocalName != "symbol").Remove();
            Take(own, look);
        }

        static void Take(XElement piece, XElement? changes)
        {
            if (changes == null || piece.Element(C + "spPr") is not { } said)
                return;
            said.ReplaceWith(new XElement(changes));
            Shape(piece, null, said, LookSource.PieceOf(piece) is { } name && LookSource.IsSolid(name));
        }
    }

    // --- Letters --------------------------------------------------------------------------------------------------------

    /// <summary>The texts of a piece: the one it shows, and what is said of those to come.</summary>
    public static IEnumerable<XElement> BodiesOf(XElement piece) => new[] { piece.Element(C + "tx")?.Element(C + "rich"), piece.Element(C + "txPr") }.OfType<XElement>();

    static string Meant(string name, string? value) => value switch
    {
        "true" => "1", "false" => "0", null => name switch { "sz" => "", "u" or "cap" => "none", "strike" => "noStrike", _ => "0" }, _ => value,
    };

    static readonly string[] letterOrder = ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym"];

    /// <summary>Gives letters (a:defRPr) those of a look.</summary>
    static void Letters(XElement said, XElement? was, XElement now)
    {
        var known = was != null;
        var settings = new List<XAttribute>();
        foreach (var name in LookWords.Order)
        {
            var own = (string?)said.Attribute(name);
            var kept = own != null && !(known && Meant(name, own) == Meant(name, (string?)was!.Attribute(name)));
            if ((kept ? own : (string?)now.Attribute(name)) is { } value)
                settings.Add(new XAttribute(name, value));
        }
        var others = said.Attributes().Where(a => !a.IsNamespaceDeclaration && !LookWords.Order.Contains(a.Name.LocalName)).ToList();
        var pieces = said.Elements().Where(e => !IsFill(e) && e.Name.LocalName is not ("effectLst" or "latin" or "ea" or "cs")).ToList();
        if (Copy(Choose(FillOf(said), FillOf(was), known, FillOf(now))) is { } fill)
            pieces.Add(fill);
        foreach (var name in new[] { "effectLst", "latin", "ea", "cs" })
        {
            if (Copy(Choose(said.Element(A + name), was?.Element(A + name), known, now.Element(A + name))) is { } piece)
                pieces.Add(piece);
        }
        int Rank(XElement e) => Array.IndexOf(letterOrder, e.Name.LocalName) is >= 0 and var at ? at : letterOrder.Length;
        said.ReplaceAll(settings, others, pieces.OrderBy(Rank));
    }

    /// <summary>Gives a piece the letters of a look, where it shows texts of its own and where it says how others look.</summary>
    /// <param name="holder">The piece.</param>
    /// <param name="was">The letters it had from its style; null where they are not known.</param>
    /// <param name="now">Those it is to have.</param>
    /// <param name="rotation">How the texts of a piece that says nothing of them stand.</param>
    public static void Letters(XElement holder, (XElement Letters, bool Upright, bool Clipped)? was, (XElement Letters, bool Upright, bool Clipped) now, string rotation)
    {
        var label = holder.Name.LocalName is "dLbls" or "dLbl";
        if (!BodiesOf(holder).Any())
        {
            Put(holder, new XElement(C + "txPr", BodyOf(rotation, label), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XElement(now.Letters)), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))),
                LookSource.OrderOf(holder));
            if (label)
                Stand(BodiesOf(holder).First(), was, now);
            return;
        }
        foreach (var body in BodiesOf(holder))
        {
            if (label)
                Stand(body, was, now);
            foreach (var paragraph in body.Elements(A + "p"))
            {
                if (paragraph.Element(A + "pPr") is not { } settings)
                    paragraph.AddFirst(settings = new XElement(A + "pPr"));
                if (settings.Element(A + "defRPr") is not { } letters)
                    settings.Add(letters = new XElement(A + "defRPr"));
                Letters(letters, was?.Letters, now.Letters);
            }
        }
    }

    /// <summary>The body of a text nothing was said of yet.</summary>
    static XElement BodyOf(string rotation, bool label) => new(A + "bodyPr", new XAttribute("rot", rotation), new XAttribute("spcFirstLastPara", "1"), new XAttribute("vertOverflow", "ellipsis"), new XAttribute("vert", "horz"),
        new XAttribute("wrap", "square"), label ? new[] { new XAttribute("lIns", "38100"), new XAttribute("tIns", "19050"), new XAttribute("rIns", "38100"), new XAttribute("bIns", "19050") } : null, new XAttribute("anchor", "ctr"),
        new XAttribute("anchorCtr", "1"), label ? new XElement(A + "spAutoFit") : null);

    /// <summary>Has labels stand upright, and be cut off, as a look says.</summary>
    static void Stand(XElement body, (XElement Letters, bool Upright, bool Clipped)? was, (XElement Letters, bool Upright, bool Clipped) now)
    {
        if (body.Element(A + "bodyPr") is not { } said)
            body.AddFirst(said = new XElement(A + "bodyPr"));
        foreach (var (name, old, fresh, usual) in new[]
                 {
                     ("rot", was is { } w1 ? w1.Upright ? "-5400000" : "0" : null, now.Upright ? "-5400000" : "0", "0"), ("vertOverflow", was is { } w2 ? w2.Clipped ? "clip" : "ellipsis" : null, now.Clipped ? "clip" : "ellipsis", "overflow"),
                     ("horzOverflow", was is { } w3 ? w3.Clipped ? "clip" : "overflow" : null, now.Clipped ? "clip" : null, "overflow"),
                 })
        {
            var own = (string?)said.Attribute(name);
            if (own == null || (own ?? usual) == old)
                said.SetAttributeValue(name, fresh);
        }
        // In the order the file has them.
        var settings = said.Attributes().ToList();
        said.RemoveAttributes();
        foreach (var setting in settings.OrderBy(a => Array.IndexOf(bodyOrder, a.Name.LocalName) is >= 0 and var at ? at : bodyOrder.Length))
            said.SetAttributeValue(setting.Name, setting.Value);
    }

    static readonly string[] bodyOrder = ["rot", "spcFirstLastPara", "vertOverflow", "horzOverflow", "vert", "wrap", "lIns", "tIns", "rIns", "bIns", "numCol", "spcCol", "rtlCol", "fromWordArt", "anchor", "anchorCtr", "forceAA", "upright", "compatLnSpc"];
}
