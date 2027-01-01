using System.Xml.Linq;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Pptx;

/// <summary>
/// The text of a shape or a table's cell written as a whole (catalog: text.runs), and what it takes from its layout and master written out, for a copy that has these no more. Measured with PowerPoint 365's
/// object model: a text set anew has the look of the first paragraph and of its first letters throughout.
/// </summary>
static class SlideWords
{
    static readonly XNamespace A = Ns.A, P = Ns.P;

    /// <summary>Gives a shape a text: a paragraph for each line, a line break as "\v".</summary>
    public static void Write(XElement shape, string text)
    {
        var body = shape.Element(P + "txBody");
        if (body == null)
        {
            body = new XElement(P + "txBody", new XElement(A + "bodyPr", new XAttribute("rtlCol", "0"), new XAttribute("anchor", "ctr")), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "pPr", new XAttribute("algn", "ctr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));
            var before = shape.Element(P + "style") ?? shape.Element(P + "spPr");
            if (before != null)
                before.AddAfterSelf(body);
            else
                shape.Add(body);
        }
        WriteBody(body, text);
    }

    /// <summary>Gives a text body a text (see Write).</summary>
    public static void WriteBody(XElement body, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');
        if (text.Any(c => c < ' ' && c is not ('\t' or '\n' or '\r' or '\v') || c is '\uFFFE' or '\uFFFF'))
            throw new ArgumentException("A text holds no control characters but tabs, line breaks (\\v) and the ends of paragraphs (\\n).", nameof(text));
        var paragraphs = body.Elements(A + "p").ToList();
        var first = paragraphs.FirstOrDefault();
        var usual = first?.Element(A + "pPr");
        var letters = first?.Elements().Where(e => e.Name.LocalName is "r" or "fld").Select(r => r.Element(A + "rPr")).FirstOrDefault(r => r != null) ?? first?.Element(A + "endParaRPr");
        XElement? Look(string name) => letters == null ? null : new XElement(A + name, letters.Attributes().Where(a => a.Name.LocalName is not ("dirty" or "err" or "smtClean")), letters.Elements());
        for (var i = lines.Length; i < paragraphs.Count; i++)
            paragraphs[i].Remove();
        for (var i = 0; i < lines.Length; i++)
        {
            // Paragraphs that stay are the ones they were.
            var made = new List<XElement>();
            if (usual != null)
                made.Add(new XElement(usual));
            var pieces = lines[i].Split('\v');
            for (var k = 0; k < pieces.Length; k++)
            {
                if (k > 0)
                    made.Add(new XElement(A + "br", Look("rPr")));
                if (pieces[k].Length > 0)
                    made.Add(new XElement(A + "r", Look("rPr") ?? new XElement(A + "rPr", new XAttribute("lang", "en-US")), new XElement(A + "t", pieces[k])));
            }
            if (pieces[^1].Length == 0 && Look("endParaRPr") is { } end)
                made.Add(end);
            if (i < paragraphs.Count)
                paragraphs[i].ReplaceNodes(made);
            else
                body.Add(new XElement(A + "p", made));
        }
    }

    /// <summary>The text of a body, its paragraphs' lines with "\n" between them, line breaks as "\v", fields as they read: a date the one of today, any other as it was written.</summary>
    public static string Read(XElement? body) => body == null ? "" : string.Join('\n', body.Elements(A + "p").Select(p => p.Elements(A + "fld").Any() ? string.Concat(p.Elements().Select(Piece)) : SlideText.Of(p)));

    static string Piece(XElement element) => element.Name.LocalName switch
    {
        "fld" => element.Str("type")?.StartsWith("datetime", StringComparison.Ordinal) == true ? TextRenderer.DateText(element) : element.Element(A + "t")?.Value ?? "",
        "r" => element.Element(A + "t")?.Value ?? "",
        "br" => "\v",
        _ => SlideText.Length(element) > 0 ? "\uFFFC" : "",
    };

    /// <summary>What stands in one place in the schemas: of these only one is said.</summary>
    static string Slot(string name) => name switch
    {
        "buNone" or "buAutoNum" or "buChar" or "buBlip" => "bullet",
        "buClrTx" or "buClr" => "bullet color",
        "buSzTx" or "buSzPct" or "buSzPts" => "bullet size",
        "buFontTx" or "buFont" => "bullet font",
        "noAutofit" or "normAutofit" or "spAutoFit" => "fit",
        "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" => "fill",
        "prstGeom" or "custGeom" => "geometry",
        "effectLst" or "effectDag" => "effects",
        "prstDash" or "custDash" => "dash",
        "round" or "bevel" or "miter" => "join",
        _ => name,
    };

    static readonly string[] ParagraphOrder =
        ["lnSpc", "spcBef", "spcAft", "bullet color", "bullet size", "bullet font", "bullet", "tabLst", "defRPr", "extLst"];

    /// <summary>What an element says together with what lies under it: its own attributes and children, and those of the other it does not say.</summary>
    /// <param name="order">The order of the children, by the places they have.</param>
    static XElement Over(XElement under, XElement over, string[] order)
    {
        var made = new XElement(over.Name, under.Attributes().Where(a => !a.IsNamespaceDeclaration));
        foreach (var attribute in over.Attributes().Where(a => !a.IsNamespaceDeclaration))
            made.SetAttributeValue(attribute.Name, attribute.Value);
        var own = over.Elements().GroupBy(e => Slot(e.Name.LocalName)).ToDictionary(g => g.Key, g => g.First());
        var children = new List<(string Slot, XElement Element)>();
        foreach (var child in under.Elements())
        {
            var slot = Slot(child.Name.LocalName);
            if (!own.Remove(slot, out var said))
                children.Add((slot, new XElement(child)));
            else
                children.Add((slot, slot == "defRPr" ? Over(child, said, LetterSlots) : slot == "ln" && child.Name == said.Name ? Over(child, said, LineSlots) : new XElement(said)));
        }
        children.AddRange(own.Select(o => (o.Key, new XElement(o.Value))));
        made.Add(children.Where(c => c.Slot != "extLst").OrderBy(c => Array.IndexOf(order, c.Slot) is >= 0 and var at ? at : order.Length).Select(c => c.Element));
        return made;
    }

    static readonly string[] LetterSlots = [.. Dml.LetterOrder.Select(Slot).Distinct()], BodySlots = [.. Dml.BodyOrder.Select(Slot).Distinct()], ShapeSlots = [.. Dml.ShapeOrder.Select(Slot).Distinct()],
        LineSlots = [.. Dml.LineOrder.Select(Slot).Distinct()];

    /// <summary>The properties of a text as a whole with all that its layout and master say of them, the shape's own first in the chain.</summary>
    public static XElement Frame(IEnumerable<XElement> chain) =>
        chain.Select(e => e.Element(P + "txBody")?.Element(A + "bodyPr")).OfType<XElement>().Reverse().Aggregate(new XElement(A + "bodyPr"), (under, over) => Over(under, over, BodySlots));

    /// <summary>
    /// Makes a shape that was a placeholder one of its own that looks as it did: what its layout, its master and the master's text styles say of it is written out, as PowerPoint writes a copy of one that finds
    /// no place (measured: a title duplicated on its slide).
    /// </summary>
    /// <param name="chain">The placeholders it took its look from, the nearest first.</param>
    /// <param name="usual">The master's style of its text (p:titleStyle, p:bodyStyle or p:otherStyle); null for none.</param>
    public static void Free(XElement shape, IReadOnlyList<XElement> chain, XElement? usual)
    {
        var said = shape.Elements().First();
        said.Element(P + "nvPr")?.Elements(P + "ph").Remove();
        said.Elements().SelectMany(e => e.Elements()).Where(e => e.Name.LocalName is "spLocks" or "picLocks").Attributes("noGrp").Remove();
        if (shape.Element(P + "spPr") is not { } properties)
            return;
        var looks = chain.Select(e => e.Element(P + "spPr")).OfType<XElement>().Reverse().Select(e => new XElement(e.Name, e.Elements().Where(c => c.Name.LocalName is not ("xfrm" or "extLst")))).ToList();
        var whole = looks.Append(properties).Aggregate(new XElement(P + "spPr"), (under, over) => Over(under, over, ShapeSlots));
        if (whole.Element(A + "prstGeom") == null && whole.Element(A + "custGeom") == null)
            Dml.Put(whole, new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")), Dml.ShapeOrder);
        properties.ReplaceWith(whole);
        if (shape.Element(P + "style") == null && chain.Select(e => e.Element(P + "style")).FirstOrDefault(s => s != null) is { } style)
            whole.AddAfterSelf(new XElement(style));
        if (shape.Name.LocalName != "sp" || shape.Element(P + "txBody") is not { } body)
            return;
        said.Element(P + "cNvSpPr")?.SetAttributeValue("txBox", "1");
        body.Element(A + "bodyPr")?.ReplaceWith(Frame([shape, .. chain]));
        var lists = chain.Select(e => e.Element(P + "txBody")?.Element(A + "lstStyle")).OfType<XElement>().Reverse().ToList();
        if (usual != null)
            lists.Insert(0, usual);
        var own = body.Element(A + "lstStyle");
        if (own != null)
            lists.Add(own);
        var made = new XElement(A + "lstStyle");
        foreach (var level in Enumerable.Range(0, 10).Select(i => i == 0 ? "defPPr" : $"lvl{i}pPr"))
        {
            var levels = lists.Select(l => l.Element(A + level)).OfType<XElement>().ToList();
            if (levels.Count > 0)
                made.Add(levels.Skip(1).Aggregate(new XElement(levels[0].Name, levels[0].Attributes(), levels[0].Elements()), (under, over) => Over(under, over, ParagraphOrder)));
        }
        if (own != null)
            own.ReplaceWith(made);
        else
            body.Element(A + "bodyPr")?.AddAfterSelf(made);
    }
}
