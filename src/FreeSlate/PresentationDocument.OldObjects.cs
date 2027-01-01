using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

// Embedded objects whose pictures stand in a drawing of old shapes beside their slide (p:oleObj/@spid, ECMA-376 Part 4, 14.3.3), as PowerPoint wrote them until 2016.
public sealed partial class PresentationDocument
{
    static readonly XNamespace V = "urn:schemas-microsoft-com:vml", Vo = "urn:schemas-microsoft-com:office:office";

    static List<XElement> Olds(XElement? root) => [.. (root?.DescendantsAndSelf(Ns.P + "oleObj") ?? []).Where(o => o.Attribute("spid") != null)];

    /// <summary>
    /// Where such an object moved or went, its old picture goes, and the object holds its picture itself, as PowerPoint writes it today. Measured of PowerPoint 365: an old picture that does not stand where its object does is
    /// shown as a shape of its own.
    /// </summary>
    void Renew(Edit edit, string part, XElement now)
    {
        if (!package.Exists(part) || !package.Relationships(part).Any(r => r.Is("vmlDrawing") && !r.External))
            return;
        // Where it stands: what its own frame says and the groups round it.
        static string Place(XElement ole) => string.Join(' ', ole.Ancestors().Select(a => a.Name.LocalName == "graphicFrame" ? a.Element(Ns.P + "xfrm") : a.Name.LocalName == "grpSp" ? a.Element(Ns.P + "grpSpPr")?.Element(Ns.A + "xfrm") : null)
            .OfType<XElement>().SelectMany(x => x.DescendantsAndSelf().Attributes()).Select(a => a.Name.LocalName + a.Value));
        var stand = Olds(now).ToLookup(o => o.Str("spid")!, StringComparer.Ordinal);
        foreach (var had in Olds(package.ReadXml(part).Root).DistinctBy(o => o.Str("spid")))
        {
            var (spid, place) = (had.Str("spid")!, Place(had));
            if (stand.Contains(spid) && stand[spid].All(o => Place(o) == place))
                continue;
            foreach (var ole in stand[spid].ToList())
                Renewed(edit, this, part, part, ole);
            foreach (var link in edit.Relationships(part).Where(r => r.Is("vmlDrawing") && !r.External && edit.Exists(r.Target)).ToList())
                Forget(edit, part, link, spid);
        }
    }

    /// <summary>Has an object hold its picture itself, and no longer name an old shape.</summary>
    /// <param name="source">The slide of the presentation whose drawing has the picture.</param>
    static void Renewed(Edit edit, PresentationDocument from, string source, string target, XElement ole)
    {
        var spid = ole.Str("spid");
        ole.SetAttributeValue("spid", null);
        // Where there is an alternative that holds its picture, this is the one of those who know no old shapes.
        if (ole.Element(Ns.P + "pic") != null || ole.Ancestors(Mc + "AlternateContent").FirstOrDefault()?.Descendants(Ns.P + "pic").Any() == true)
            return;
        if (LegacyDrawing.Find(from.context, source, spid) is not { } picture || from.package.Relationship(picture.Part, picture.ImageId) is not { External: false } image || !from.package.Exists(image.Target))
            return;
        string id;
        try { id = edit.Picture(target, from.package.ReadBytes(image.Target)); }
        catch (ArgumentException) { return; }
        var frame = ole.Ancestors(Ns.P + "graphicFrame").FirstOrDefault()?.Element(Ns.P + "xfrm");
        double Number(string name, string attribute) => frame?.Element(Ns.A + name).Long(attribute) ?? 0;
        ole.Add(LegacyDrawing.Element(picture with { ImageId = id }, "0", "", (Number("off", "x"), Number("off", "y"), Number("ext", "cx"), Number("ext", "cy"))));
    }

    /// <summary>Takes an old shape out of a drawing, and the drawing with its last.</summary>
    static void Forget(Edit edit, string part, Relationship drawing, string spid)
    {
        XElement root;
        // Some of these drawings are no XML (an open br), and stay.
        try { root = edit.Root(drawing.Target); }
        catch (XmlException) { return; }
        static bool IsOld(XElement e) => e.Name.Namespace == V && e.Name.LocalName is not "shapetype" && e.Attribute("id") != null;
        foreach (var old in root.Descendants().Where(e => IsOld(e) && ((string?)e.Attribute("id") == spid || (string?)e.Attribute(Vo + "spid") == spid)).ToList())
        {
            var pictures = old.Descendants(V + "imagedata").Select(i => (string?)i.Attribute(Vo + "relid")).OfType<string>().ToList();
            old.Remove();
            foreach (var id in pictures.Where(id => !root.Descendants(V + "imagedata").Any(i => (string?)i.Attribute(Vo + "relid") == id)))
                edit.Unrelate(drawing.Target, id);
        }
        if (!root.Descendants().Any(IsOld))
            edit.Unrelate(part, drawing.Id);
    }
}
