using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

// A text that becomes a SmartArt diagram, and a diagram that becomes shapes. Measured with PowerPoint (Convert to SmartArt, Convert to Shapes): either stands in the box the other had, or about its shapes, and at
// its place in the order; it is a new object, and what animated the other is gone.
public sealed partial class SlideShape
{
    /// <summary>
    /// Makes a SmartArt diagram of the object's text, as PowerPoint's Convert to SmartArt does: a point for each paragraph that says something, at the paragraph's level, in the box the text had. Bold, italic,
    /// underlined, raised and lowered letters stay so, and links to the web; sizes, fonts and colors are the diagram's from then on. The text's object is gone afterwards, a placeholder too, and what animated it.
    /// </summary>
    /// <param name="layout">The layout by its short name (see <see cref="PresentationDocument.AddSmartArt"/>).</param>
    /// <returns>The diagram.</returns>
    /// <exception cref="ArgumentException">There is no such layout.</exception>
    /// <exception cref="InvalidOperationException">The object has no text.</exception>
    public SlideShape ConvertToSmartArt(string layout)
    {
        PresentationDocument.Arranged(layout);
        return deck.Edited(edit =>
        {
            var part = deck.PartOf(Slide);
            var root = edit.Root(part);
            var (element, frame) = (Element, Frame);
            var said = (element.Name.LocalName == "sp" ? element.Element(Ns.P + "txBody")?.Elements(Ns.A + "p").Where(p => SlideText.Of(p).Any(c => !char.IsWhiteSpace(c) && c != '\uFFFC')).ToList() : null) ?? [];
            if (said.Count == 0)
                throw new InvalidOperationException("The object has no text to make a diagram of.");
            var (width, height) = (Math.Max(frame.Width / Units.EmuPerPoint, 1), Math.Max(frame.Height / Units.EmuPerPoint, 1));
            var names = deck.NewDiagram(edit, Slide, layout, width, height, desk =>
            {
                string? Lead(XElement link) => edit.Relationship(part, link.Attribute(Ns.R + "id")?.Value) is { External: true } there ? desk.Lead(there.Target) : null;
                desk.Diagram.Change(diagram =>
                {
                    // A level that leaves one out stands right below the one before it (measured).
                    diagram.Write(said.Select(p => ((int)Math.Clamp(p.Element(Ns.A + "pPr").Long("lvl") ?? 0, 0, 8) + 1, "x")));
                    foreach (var (point, paragraph) in diagram.Points.All.Zip(said).ToList())
                        point.Element.Element(Pptx.SmartArt.DataModel.Dgm + "t")?.Element(Ns.A + "p")?.ReplaceWith(DiagramMembers.Words(paragraph, Lead));
                });
            });
            var id = PresentationDocument.NextId(root);
            var own = element.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm") != null ? ObjectFrame.Of(element) : frame;
            var made = PresentationDocument.Frame(id, $"Diagram {(id - 1).ToString(CultureInfo.InvariantCulture)}", ((long)Math.Round(own.X), (long)Math.Round(own.Y), (long)Math.Round(own.Width), (long)Math.Round(own.Height)),
                new XElement(Ns.P + "nvPr"), names, PresentationDocument.DiagramUri);
            made.Descendants(Ns.A + "graphicFrameLocks").Remove();
            PresentationDocument.Unit(element).AddAfterSelf(made);
            deck.Take(edit, Slide, element);
            return new SlideShape(deck, Slide, id);
        });
    }

    /// <summary>
    /// Makes shapes of a SmartArt diagram, as PowerPoint's Convert to Shapes does: they look as the diagram shows them, each with its words, held together as a group that <see cref="Ungroup"/> takes apart. The
    /// group has the diagram's description; what animated the diagram is gone. A shape keeps its geometry where its text has room in it, while PowerPoint makes a freeform of each that has words; those it stood
    /// upright in a turned shape become freeforms here too.
    /// </summary>
    /// <returns>The group; the shape itself where the diagram shows a single one.</returns>
    /// <exception cref="InvalidOperationException">The object is no SmartArt diagram, or one that shows nothing.</exception>
    public SlideShape ConvertToShapes()
    {
        if (Kind != SlideShapeKind.SmartArt)
            throw new InvalidOperationException("The object is no SmartArt diagram.");
        return deck.Edited(edit =>
        {
            var part = deck.PartOf(Slide);
            var root = edit.Root(part);
            var element = Element;
            var shown = new SlideRenderer(deck.At(Slide), new SvgPaint()).DiagramOf(element, part);
            var members = shown?.Group.Elements().Where(e => e.Name.LocalName is "sp" or "cxnSp" or "pic" or "grpSp").Select(e => new XElement(e)).ToList();
            if (members is not { Count: > 0 })
                throw new InvalidOperationException("The diagram shows no shapes.");
            var (place, id) = (ObjectFrame.Of(element), PresentationDocument.NextId(root));
            var group = new XElement(Ns.P + "grpSp", new XElement(Ns.P + "nvGrpSpPr", DiagramMembers.Named(id, "Group"), new XElement(Ns.P + "cNvGrpSpPr"), new XElement(Ns.P + "nvPr")),
                new XElement(Ns.P + "grpSpPr", new XElement(Ns.A + "xfrm", new[] { ("off", "x", "y"), ("ext", "cx", "cy"), ("chOff", "x", "y"), ("chExt", "cx", "cy") }
                    .Select(p => new XElement(Ns.A + p.Item1, new XAttribute(p.Item2, 0), new XAttribute(p.Item3, 0))))));
            var next = members.Count > 1 ? id + 1 : id;
            foreach (var member in members)
            {
                DiagramMembers.Free(member, ref next, (long)Math.Round(place.X), (long)Math.Round(place.Y));
                // Pictures and links are named by the slide from now on.
                foreach (var named in member.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R).ToList())
                {
                    if (deck.LinkNow(shown!.Value.Part, named.Value) is { } link && (link.External || edit.Exists(link.Target)))
                        named.Value = edit.Relate(part, link.Type, link.Target, link.External);
                    else if (named.Parent!.Name.LocalName is "hlinkClick" or "hlinkHover" or "hlinkMouseOver")
                        named.Parent.Remove();
                    else
                        named.Remove();
                }
                group.Add(member);
            }
            if (members.Count > 1)
            {
                var box = ObjectFrame.Around([.. members.Select(ObjectFrame.Of)]);
                PresentationDocument.Write(group, new ObjectFrame(box.X, box.Y, box.Width, box.Height), box);
            }
            else
            {
                members[0].Remove();
                group = members[0];
            }
            // What tells those who do not see the diagram of it tells them of the group (measured).
            foreach (var words in Named(element).Attributes().Where(a => a.Name.LocalName is "descr" or "title"))
                Named(group).SetAttributeValue(words.Name, words.Value);
            PresentationDocument.Unit(element).AddAfterSelf(group);
            deck.Take(edit, Slide, element);
            return new SlideShape(deck, Slide, id);
        });
    }
}
