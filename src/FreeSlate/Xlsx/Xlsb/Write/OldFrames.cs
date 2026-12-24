using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What the drawing of a binary workbook has in the place of a control or an embedded file: a frame that names the shape of the old drawing, where that of an .xlsx file
/// has a hidden shape. Of a binary workbook with the hidden shapes Excel shows each such object twice (measured with form controls, ActiveX controls and embedded files).
/// </summary>
static class OldFrames
{
    const string DrawingType = "application/vnd.openxmlformats-officedocument.drawing+xml", Compatible = "http://schemas.microsoft.com/office/drawing/2010/compatibility";

    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", A = "http://schemas.openxmlformats.org/drawingml/2006/main", Com = Compatible;

    /// <summary>Gives a drawing the frames; another part, and one without such objects, stays as it is.</summary>
    public static void Put(OpcPackage package, string name, string type)
    {
        if (!type.Equals(DrawingType, StringComparison.OrdinalIgnoreCase) || package.ReadBytes(name).AsSpan().IndexOf("compatExt"u8) < 0)
            return;
        try
        {
            var document = package.ReadXml(name);
            var changed = false;
            foreach (var shape in document.Descendants(Xdr + "sp").ToList())
            {
                if (shape.Element(Xdr + "nvSpPr")?.Element(Xdr + "cNvPr") is not { } named || (string?)named.Descendants().FirstOrDefault(e => e.Name.LocalName == "compatExt")?.Attribute("spid") is not { } spid)
                    continue;
                named = new XElement(named);
                named.SetAttributeValue("hidden", null);
                var place = shape.Element(Xdr + "spPr")?.Element(A + "xfrm");
                shape.ReplaceWith(new XElement(Xdr + "graphicFrame", new XAttribute("macro", (string?)shape.Attribute("macro") ?? ""),
                    new XElement(Xdr + "nvGraphicFramePr", named, new XElement(Xdr + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks"))),
                    new XElement(Xdr + "xfrm", place != null ? place.Nodes() : [new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))]),
                    new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", Compatible), new XElement(Com + "compatSp", new XAttribute(XNamespace.Xmlns + "com14", Compatible), new XAttribute("spid", spid))))));
                changed = true;
            }
            if (changed)
                package.Replace(name, PackageParts.Bytes(document));
        }
        catch (XmlException)
        {
            // What is no markup stays what it is.
        }
    }
}
