using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Opc;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Handwriting on a sheet: a part of ink (InkML) that the drawing names for versions of Excel since 2010, beside a picture
/// of it for older ones. Excel draws the ink itself (measured: an ink and a picture that differ show the ink).
/// </summary>
static class DrawingInk
{
    /// <summary>The namespace of what Excel 2010 added to the drawings of sheets ([MS-ODRAWXML] 2.3.2).</summary>
    public static readonly XNamespace Xdr14 = "http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing";

    static readonly XName Alternate = MarkupCompatibility.Mc + "AlternateContent", Choice = MarkupCompatibility.Mc + "Choice", ContentPart = XName.Get("contentPart", DrawingMarkup.DrawingNamespace);

    /// <summary>Whether an element names a part with ink. On the sheet it is one of the drawing's own namespace, in a group one of the newer (measured: Excel leaves out the other).</summary>
    static bool Names(XElement shape) => shape.Name == ContentPart || shape.Name == Xdr14 + "contentPart";

    /// <summary>Has ink that is put into a group, or taken out of one, named as it is there.</summary>
    public static void Name(XElement held, bool grouped)
    {
        foreach (var ink in held.DescendantsAndSelf().Where(Names))
            ink.Name = grouped ? Xdr14 + "contentPart" : ContentPart;
    }

    /// <summary>The part with the ink a drawing's element names; null for another element, and where the part is missing or no ink.</summary>
    public static string? PartOf(Workbook book, string drawing, XElement shape)
    {
        if (!Names(shape) || (string?)shape.Attribute(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")) is not { } id
            || book.Package.Relationship(drawing, id) is not { External: false } link || !book.Package.Exists(link.Target))
            return null;
        try
        {
            return Pptx.Ink.IsInk(book.Parts.Read(link.Target)) ? link.Target : null;
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>Puts the ink of a drawing that is about to be painted in the place of its alternatives; where there is none to draw, the picture for older versions stays.</summary>
    public static void Settle(Workbook book, string drawing, XElement root)
    {
        foreach (var alternate in root.Descendants(Alternate).ToList())
        {
            if (alternate.Parent == null || alternate.Elements(Choice).Elements().FirstOrDefault(Names) is not { } ink || PartOf(book, drawing, ink) == null)
                continue;
            ink.Remove();
            alternate.ReplaceWith(ink);
        }
    }

    /// <summary>The alternative a drawing has for new ink: the part with the ink, and a picture of it for older versions.</summary>
    /// <param name="size">The ink's natural size in pixels.</param>
    public static XElement Make(Workbook book, string drawing, byte[] ink, XDocument read, (double Width, double Height) size, int id, string name, (long X, long Y, long Width, long Height) box)
    {
        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var package = book.Package;
        var part = SheetParts.Free(package, "/xl/ink/ink", ".xml");
        // Excel names such a part by the relationship of any XML in a workbook.
        var link = SheetParts.Add(package, drawing, part, ink, Relationships + "/customXml", "application/inkml+xml");
        var picture = MetafileWriter.Write([new TransformItem(Matrix.Scale(0.75, 0.75), Pptx.Ink.Render(read, size.Width, size.Height))], size.Width * 0.75, size.Height * 0.75);
        var older = DrawingMarkup.Picture(id, name, DrawingMarkup.AddPicture(package, drawing, picture), box);
        string Of(long value) => value.ToString(CultureInfo.InvariantCulture);
        const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        return new XElement(Alternate, new XAttribute(XNamespace.Xmlns + "mc", MarkupCompatibility.Mc.NamespaceName),
            new XElement(Choice, new XAttribute(XNamespace.Xmlns + "xdr14", Xdr14.NamespaceName), new XAttribute("Requires", "xdr14"),
                new XElement(ContentPart, new XAttribute(XName.Get("id", Relationships), link),
                    new XElement(Xdr14 + "nvContentPartPr", new XElement(Xdr14 + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)), new XElement(Xdr14 + "cNvContentPartPr")),
                    new XElement(Xdr14 + "nvPr", new XAttribute("macro", "")),
                    new XElement(Xdr14 + "xfrm", new XElement(XName.Get("off", A), new XAttribute("x", Of(box.X)), new XAttribute("y", Of(box.Y))), new XElement(XName.Get("ext", A), new XAttribute("cx", Of(box.Width)), new XAttribute("cy", Of(box.Height)))))),
            new XElement(MarkupCompatibility.Mc + "Fallback", older));
    }

    /// <summary>What an alternative shows for ink in versions of Excel before 2010: its picture; null for an object that is no alternative's.</summary>
    public static XElement? Older(XElement shape) =>
        shape.Parent is { Parent: { } alternate } branch && branch.Name == Choice ? alternate.Elements(MarkupCompatibility.Mc + "Fallback").Elements().FirstOrDefault(e => e.Name.Namespace == ContentPart.Namespace) : null;
}
