using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // SmartArt.
    sealed partial class SheetArt
    {
        /// <summary>Whether the shapes being written are those of a diagram, whose package has all of them.</summary>
        bool within;

        /// <summary>
        /// SmartArt, which the format does not know: a group of the shapes the workbook keeps of the diagram as it was drawn
        /// last, and with it the diagram itself as a package, which Excel 2007 and later take. (Excel writes a picture of the
        /// diagram and the same package.) A diagram without such shapes, as Excel 2007 and other programs write it, is an empty
        /// picture there: of a group that has none Excel does not take the diagram either (measured).
        /// </summary>
        /// <param name="names">The names of the diagram's parts.</param>
        void DiagramOf(XElement element, XElement names, in Stand stand)
        {
            // The part of the shapes is not named by the drawing but by the diagram's data.
            var package = owner.book.Package;
            string? Part(string? id) => id != null && package.Relationship(part, id) is { External: false } relationship && owner.Exists(relationship.Target) ? relationship.Target : null;
            var data = Part(names.Attributes().FirstOrDefault(a => a.Name.LocalName == "dm")?.Value) is { } facts ? owner.Markup(facts) : null;
            var drawn = Text(data?.Descendants().FirstOrDefault(e => e.Name.LocalName == "dataModelExt"), "relId");
            var saved = Part(drawn);
            var shapes = saved != null ? owner.Markup(saved) : null;
            if (shapes != null)
                Choose(shapes);
            if (Child(shapes, "spTree")?.Elements().Any(IsObjectElement) != true)
            {
                var id = NewShape();
                var properties = new ShapeProperties();
                properties.Marks(Protection, 0x01FF_0000);
                Named(properties, Facts(element), null, stand, null);
                Keep(properties, element, stand, drawn);
                Remember(Facts(element), id);
                Add(id, ShapeForms.Picture, Typed, properties, stand.Spot, Known(8, FlagsOf(element, stand), o => o.U16(0x07).U16(2).U16(0xFFFF).U16(0x08).U16(2).U16(0)));
                return;
            }

            XNamespace xdr = element.Name.Namespace, a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var (width, height) = ((long)Math.Round(stand.Width), (long)Math.Round(stand.Height));
            XElement Pair(string name, string first, string second, long one, long two) => new(a + name, new XAttribute(first, one), new XAttribute(second, two));
            var group = new XElement(xdr + "grpSp",
                new XElement(xdr + "nvGrpSpPr", Facts(element), new XElement(xdr + "cNvGrpSpPr")),
                new XElement(xdr + "grpSpPr", new XElement(a + "xfrm", Pair("off", "x", "y", 0, 0), Pair("ext", "cx", "cy", width, height), Pair("chOff", "x", "y", 0, 0), Pair("chExt", "cx", "cy", width, height))),
                Child(shapes, "spTree")?.Elements().Where(IsObjectElement));
            GroupOf(group, stand, new Diagram(element, saved, drawn));
        }

        /// <summary>The diagram a group of shapes stands for.</summary>
        /// <param name="Element">Its frame.</param>
        /// <param name="Part">The part its shapes come from, which names their pictures.</param>
        /// <param name="Drawn">The name its data has for that part.</param>
        sealed record Diagram(XElement Element, string? Part, string? Drawn);
    }
}
