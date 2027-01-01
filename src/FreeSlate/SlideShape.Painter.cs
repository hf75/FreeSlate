using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

// The look of one object given to others, as the format painter gives it. What goes along and what stays was measured with PickUp and Apply of PowerPoint 365's object model.
public sealed partial class SlideShape
{
    /// <summary>
    /// Gives other objects the look of this one, as PowerPoint's Format Painter does: its fill, line, effects and 3D look, its style, and between shapes how the text looks, its letters, its paragraphs with their
    /// bullets and its room. Each paragraph gets the look of the first one here of its level, whatever look of their own its letters had. Words, outlines, places and sizes stay, and links. The look of a picture goes
    /// to pictures only: its border, the outline it is cut to, its brightness and colors. A group hands the look on to its members; tables, charts and diagrams take nothing of it.
    /// </summary>
    /// <param name="others">The objects that get it, of this slide or others, of another presentation too.</param>
    /// <exception cref="InvalidOperationException">This is a group, a table, a chart or a diagram, whose pieces have looks; or it is a picture and another is none.</exception>
    public void CopyLookTo(params IEnumerable<SlideShape> others)
    {
        ArgumentNullException.ThrowIfNull(others);
        if (Element.Name.LocalName is not ("sp" or "cxnSp" or "pic"))
            throw new InvalidOperationException("The looks of a group, a table, a chart and a diagram are those of their pieces.");
        var targets = new List<SlideShape>();
        void Gather(SlideShape shape)
        {
            if (shape.Kind == SlideShapeKind.Group)
                shape.Members.ToList().ForEach(Gather);
            else if (shape.Element.Name.LocalName is "sp" or "cxnSp" or "pic" && !(shape.deck == deck && shape.Slide == Slide && shape.Id == Id))
                targets.Add(shape);
        }
        others.ToList().ForEach(Gather);
        if (Element.Name.LocalName == "pic" && targets.Any(t => t.Element.Name.LocalName != "pic"))
            throw new InvalidOperationException("The look of a picture goes to pictures only.");
        foreach (var home in targets.GroupBy(t => t.deck))
        {
            home.Key.Edited(edit =>
            {
                foreach (var target in home)
                    target.Painted(edit, this);
            });
        }
    }

    static readonly string[] Filled = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    static readonly string[][] ShapePieces = [Filled, ["ln"], ["effectLst", "effectDag"], ["scene3d"], ["sp3d"]];

    /// <summary>What a look says of letters, of paragraphs and of a text's room.</summary>
    static readonly string[] LetterSays = ["sz", "b", "i", "u", "strike", "cap", "spc", "baseline", "kern"], ParagraphSays = ["marL", "marR", "indent", "algn", "rtl", "defTabSz", "fontAlgn", "eaLnBrk", "latinLnBrk", "hangingPunct"],
        RoomSays = ["rot", "vert", "wrap", "lIns", "tIns", "rIns", "bIns", "numCol", "spcCol", "rtlCol", "anchor", "anchorCtr", "upright", "horzOverflow", "vertOverflow"];

    static readonly string[][] LetterPieces = [["ln"], Filled, ["effectLst", "effectDag"], ["highlight"], ["uLnTx", "uLn"], ["uFillTx", "uFill"], ["latin"], ["ea"], ["cs"], ["sym"]],
        ParagraphPieces = [["lnSpc"], ["spcBef"], ["spcAft"], ["buClrTx", "buClr"], ["buSzTx", "buSzPct", "buSzPts"], ["buFontTx", "buFont"], ["buNone", "buAutoNum", "buChar", "buBlip"], ["tabLst"]],
        RoomPieces = [["prstTxWarp"], ["noAutofit", "normAutofit", "spAutoFit"], ["scene3d"], ["sp3d", "flatTx"]];

    /// <summary>What letters keep that is not their look.</summary>
    static readonly string[] KeptByLetters = ["lang", "altLang", "noProof", "hlinkClick", "hlinkMouseOver"];

    void Painted(PresentationDocument.Edit edit, SlideShape from)
    {
        foreach (var twin in Twins)
        {
            var (had, given) = (twin.Element(Ns.P + "spPr") ?? throw new NotSupportedException("The object has no properties."), from.Element.Element(Ns.P + "spPr"));
            foreach (var piece in ShapePieces)
            {
                XElement? Of(XElement? properties) => properties?.Elements().FirstOrDefault(e => piece.Contains(e.Name.LocalName));
                had.Elements().Where(e => piece.Contains(e.Name.LocalName)).Remove();
                if ((Of(given) ?? from.Chain.Select(c => Of(c.Element(Ns.P + "spPr"))).FirstOrDefault(e => e != null)) is { } said)
                    Dml.Put(had, Copied(edit, from, said), Dml.ShapeOrder);
                else if (Chain.Any(c => Of(c.Element(Ns.P + "spPr")) != null) && from.Element.Element(Ns.P + "style") == null)
                    Dml.Put(had, piece[0] switch { "noFill" => new XElement(Ns.A + "noFill"), "ln" => new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")), var name => new XElement(Ns.A + name) }, Dml.ShapeOrder);
            }
            if (twin.Name.LocalName == "pic")
            {
                if (from.Element.Name.LocalName == "pic")
                    Framed(edit, twin, from);
                continue;
            }
            twin.Elements(Ns.P + "style").Remove();
            if (from.Element.Element(Ns.P + "style") is { } style)
                had.AddAfterSelf(new XElement(style));
        }
        if (Element.Name.LocalName == "sp" && from.Element is { Name.LocalName: "sp" } source && source.Element(Ns.P + "txBody") != null)
            Written(edit, from);
        deck.Fit(edit, Slide, Element);
    }

    /// <summary>A copy of a piece of a look with the pictures it names.</summary>
    XElement Copied(PresentationDocument.Edit edit, SlideShape from, XElement piece)
    {
        var copy = new XElement(piece);
        if (PresentationDocument.Edit.Named(copy).Count > 0)
            PresentationDocument.Linked(edit, from.deck, from.deck.HolderOf(piece) ?? from.deck.PartOf(from.Slide), deck.PartOf(Slide), copy);
        return copy;
    }

    /// <summary>The outline a picture is cut to, and how its colors are changed.</summary>
    void Framed(PresentationDocument.Edit edit, XElement picture, SlideShape from)
    {
        var properties = picture.Element(Ns.P + "spPr")!;
        if (from.Geometry is { } outline)
        {
            properties.Elements().Where(e => e.Name.LocalName is "prstGeom" or "custGeom").Remove();
            Dml.Put(properties, new XElement(outline), Dml.ShapeOrder);
        }
        static XElement? Blip(XElement it) => it.Element(Ns.P + "blipFill")?.Element(Ns.A + "blip");
        if (Blip(picture) is not { } blip || Blip(from.Element) is not { } looks)
            return;
        blip.Elements().Where(e => e.Name.LocalName != "extLst").Remove();
        blip.AddFirst(looks.Elements().Where(e => e.Name.LocalName != "extLst").Select(e => Copied(edit, from, e)));
    }

    /// <summary>
    /// Gives the text the look of another: its room, and to each paragraph with its letters what the first paragraph there of its level has, or a level none there has. What nothing says there, neither the text nor
    /// what it takes over, stays as the place of this one has it: bullets stay where the look of a plain text comes to a list.
    /// </summary>
    void Written(PresentationDocument.Edit edit, SlideShape from)
    {
        var theirs = from.deck.LooksOf(from.Slide, from.Element)!;
        var body = Element.Element(Ns.P + "txBody");
        if (body == null)
        {
            SlideWords.Write(Element, "");
            body = Element.Element(Ns.P + "txBody")!;
        }
        // First what the other says itself, then what it has of its layout and this one has not.
        body.Elements(Ns.A + "lstStyle").Elements().Remove();
        var room = new XElement(Ns.A + "bodyPr", from.Element.Element(Ns.P + "txBody")!.Element(Ns.A + "bodyPr") is { } own ? [own.Attributes(), .. own.Elements().Where(e => e.Name.LocalName != "extLst")] : Array.Empty<object>());
        body.Elements(Ns.A + "bodyPr").Remove();
        body.AddFirst(room);
        var mine = deck.LooksOf(Slide, Element)!;
        foreach (var name in RoomSays)
            Say(room, name, theirs.Attribute(name), mine.Attribute(name));
        foreach (var names in RoomPieces)
            Say(edit, from, room, theirs.Element(names), mine.Element(names), Dml.BodyOrder);

        var said = theirs.Holder.Elements(Ns.A + "p").ToList();
        foreach (var paragraph in body.Elements(Ns.A + "p").ToList())
        {
            var level = paragraph.Element(Ns.A + "pPr").Str("lvl");
            var look = said.FirstOrDefault(p => (p.Element(Ns.A + "pPr").Str("lvl") ?? "0") == (level ?? "0")) is { } model ? theirs.Paragraph(model) : theirs.Level(int.TryParse(level, out var at) ? Math.Clamp(at, 0, 8) : 0);
            var (had, first) = (look.Holder.Element(Ns.A + "pPr"), look.Holder.Elements().FirstOrDefault(e => e.Name.LocalName is "r" or "fld")?.Element(Ns.A + "rPr") ?? look.Holder.Element(Ns.A + "endParaRPr"));

            var form = new XElement(Ns.A + "pPr", level == null ? null : new XAttribute("lvl", level), had?.Attributes().Where(a => a.Name.LocalName != "lvl"));
            paragraph.Elements(Ns.A + "pPr").Remove();
            paragraph.AddFirst(form);
            form.Add(had?.Elements().Where(e => e.Name.LocalName is not ("defRPr" or "extLst")).Select(e => Copied(edit, from, e)));
            var letters = paragraph.Elements().Where(e => e.Name.LocalName is "r" or "fld" or "br").Select(e => e.Element(Ns.A + "rPr") ?? Led(e)).Concat(paragraph.Elements(Ns.A + "endParaRPr")).ToList();
            foreach (var one in letters)
            {
                one.Attributes().Where(a => !KeptByLetters.Contains(a.Name.LocalName)).Remove();
                one.Elements().Where(e => !KeptByLetters.Contains(e.Name.LocalName)).Remove();
                foreach (var attribute in first?.Attributes().Where(a => LetterSays.Contains(a.Name.LocalName)) ?? [])
                    one.SetAttributeValue(attribute.Name, attribute.Value);
                foreach (var piece in first?.Elements().Where(e => LetterPieces.Any(names => names.Contains(e.Name.LocalName))) ?? [])
                    Dml.Put(one, Copied(edit, from, piece), Dml.LetterOrder);
            }

            var now = mine.Paragraph(paragraph);
            foreach (var name in ParagraphSays)
                Say(form, name, look.Attribute(name), now.Attribute(name));
            foreach (var names in ParagraphPieces)
                Say(edit, from, form, look.Element(names), now.Element(names), SlideEdits.ParagraphOrder);
            var wanted = look.Run(first);
            foreach (var one in letters)
            {
                var has = mine.Paragraph(paragraph).Run(one);
                foreach (var name in LetterSays)
                    Say(one, name, wanted.Attribute(name), has.Attribute(name));
                foreach (var names in LetterPieces)
                    Say(edit, from, one, wanted.Element(names), has.Element(names), Dml.LetterOrder);
            }
            if (!form.HasAttributes && !form.HasElements)
                form.Remove();
        }
    }

    static XElement Led(XElement run)
    {
        var letters = new XElement(Ns.A + "rPr");
        run.AddFirst(letters);
        return letters;
    }

    /// <summary>Has an element say a part of a look where it does not come to have it by itself.</summary>
    static void Say(XElement holder, string name, string? wanted, string? has)
    {
        if (wanted != null && wanted != has)
            holder.SetAttributeValue(name, wanted);
    }

    void Say(PresentationDocument.Edit edit, SlideShape from, XElement holder, XElement? wanted, XElement? has, string[] order)
    {
        if (wanted == null || has?.Parent == holder || has != null && XNode.DeepEquals(has, wanted) && PresentationDocument.Edit.Named(wanted).Count == 0)
            return;
        Dml.Put(holder, Copied(edit, from, wanted), order);
    }
}
