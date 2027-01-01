using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>How many diagrams the workbook has, and how many bytes their parts.</summary>
    int diagrams;
    long diagramBytes;

    sealed partial class ShapeMarkup
    {
        /// <summary>The name of the part that holds the frame of a diagram; charts have it too, whose own records say how they look.</summary>
        const string DiagramPart = "e2oDoc";

        /// <summary>The most bytes a part of a diagram may have, and those of all diagrams of a workbook.</summary>
        const int LargestPart = 1 << 25, LargestParts = 1 << 28;

        static readonly XNamespace Diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

        static bool IsDiagram(XElement root) => root.Descendants(Diagram + "relIds").Any();

        /// <summary>The kinds of parts a diagram has, by the ends of their relationships: what they are called and what is in them.</summary>
        static (string Name, string Type)? KindOf(string relationship) => relationship[(relationship.LastIndexOf('/') + 1)..] switch
        {
            "diagramData" => ("data", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"),
            "diagramLayout" => ("layout", "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"),
            "diagramQuickStyle" => ("quickStyle", "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"),
            "diagramColors" => ("colors", "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"),
            "diagramDrawing" => ("drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
            _ => null,
        };

        /// <summary>
        /// SmartArt, which the format does not know: for older versions there is a picture of it (Excel's files) or a group of
        /// its shapes (ours), and the diagram itself is kept as a package with all its parts, from which Excel 2007 and later
        /// take it (measured with files Excel saved).
        /// </summary>
        /// <param name="book">The workbook it comes into.</param>
        /// <param name="relate">Gives the drawing a relationship.</param>
        /// <param name="zip">The package.</param>
        /// <param name="targets">What the names in its frame lead to.</param>
        sealed class KeptDiagram(XlsxParts book, Func<string, string, bool, string> relate, ZipArchive zip, Dictionary<string, (string Type, string Target, bool External)> targets)
        {
            int number;

            /// <summary>Brings a part of the diagram into the workbook; the drawing's relationship to it, or null where it is none or is missing.</summary>
            public string? Take((string Type, string Target, bool External) to)
            {
                if (to.External || KindOf(to.Type) is not { } kind || Part(zip, "drs/" + to.Target, LargestPart) is not { } data)
                    return null;
                if ((book.diagramBytes += data.Length) > LargestParts)
                    return null;
                if (number == 0)
                    number = ++book.diagrams;
                if (kind.Name == "data")
                {
                    // The part of the shapes drawn last is named by the diagram's data, by the name of the drawing's relationship to it.
                    var document = Document(data);
                    if (document.Descendants().FirstOrDefault(e => e.Name.LocalName == "dataModelExt")?.Attribute("relId") is { } drawn && targets.TryGetValue(drawn.Value, out var shapes)
                        && KindOf(shapes.Type)?.Name == "drawing" && Take(shapes) is { } id)
                    {
                        drawn.Value = id;
                        data = Encoding.UTF8.GetBytes(XmlOut.Declaration + document.Root!.ToString(SaveOptions.DisableFormatting));
                    }
                }
                var name = kind.Name + number.ToString(CultureInfo.InvariantCulture) + ".xml";
                book.Entry("xl/diagrams/" + name, data);
                book.Override("/xl/diagrams/" + name, kind.Type);
                var place = to.Target.LastIndexOf('/') + 1;
                if (Targets(zip, "drs/" + to.Target[..place] + "_rels/" + to.Target[place..] + ".rels") is { Count: > 0 } own)
                    book.Entry("xl/diagrams/_rels/" + name + ".rels", Related(own));
                return relate(to.Type, "../diagrams/" + name, false);
            }

            /// <summary>The relationships of a part of the diagram: its pictures and its links.</summary>
            string Related(Dictionary<string, (string Type, string Target, bool External)> own)
            {
                var markup = new StringBuilder(XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships + "\">");
                foreach (var (id, to) in own)
                {
                    if ((to.External ? to.Target : Picture(zip, to) is { } picture ? book.Media(picture) : null) is { } target)
                        markup.Append("<Relationship Id=\"").Append(XmlOut.Escape(id, attribute: true)).Append("\" Type=\"").Append(XmlOut.Escape(to.Type, attribute: true)).Append("\" Target=\"")
                            .Append(XmlOut.Escape(target, attribute: true)).Append(to.External ? "\" TargetMode=\"External\"/>" : "\"/>");
                }
                return markup.Append("</Relationships>").ToString();
            }
        }
    }
}
