using System.Xml.Linq;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// The SmartArt diagrams that take their size from the cells beneath them, while rows and columns change: one that has
/// another size afterwards is laid out anew for it (measured with lists, processes and blocks: a column made wider, a row
/// made higher, columns put in, taken out, hidden and shown, another standard width). One that only moves with its cells,
/// or stays where it is, keeps its shapes as they are; so does one that is left without room, whose shapes come back with its cells.
/// </summary>
sealed class SizedDiagrams
{
    readonly Worksheet sheet;
    readonly string part;
    readonly List<(XElement Anchor, XElement Frame, long Width, long Height)> had = [];

    SizedDiagrams(Worksheet sheet, string part) => (this.sheet, this.part) = (sheet, part);

    /// <summary>The frame of the diagram an anchor holds that sizes it with its cells; null for any other anchor.</summary>
    public static XElement? Frame(XElement anchor) =>
        anchor.Name.LocalName == "twoCellAnchor" && (string?)anchor.Attribute("editAs") is null or "twoCell" && anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "graphicFrame") is { } frame && DiagramParts.Names(frame) != null ? frame : null;

    /// <summary>Takes down the sizes of some diagrams before a change; null where there are none.</summary>
    public static SizedDiagrams? Of(Worksheet sheet, string part, IEnumerable<(XElement Anchor, long Width, long Height)> diagrams)
    {
        var made = new SizedDiagrams(sheet, part);
        foreach (var (anchor, width, height) in diagrams)
        {
            if (Frame(anchor) is { } frame)
                made.had.Add((anchor, frame, width, height));
        }
        return made.had.Count > 0 ? made : null;
    }

    /// <summary>Lays those out anew whose size is another one now.</summary>
    public void Fit(DrawingEdits.Geometry geometry)
    {
        foreach (var (anchor, frame, width, height) in had)
        {
            if (anchor.Parent == null || DrawingEdits.Marker(anchor, "from") is not { } from || DrawingEdits.Marker(anchor, "to") is not { } to)
                continue;
            var ((left, top), (right, bottom)) = (geometry.Place(from), geometry.Place(to));
            var (wide, high) = (right - left, bottom - top);
            if ((wide, high) != (width, height) && DiagramParts.Read(sheet.Workbook, part, frame) is { } diagram)
                diagram.Fit((width, height), (wide, high));
        }
    }
}
