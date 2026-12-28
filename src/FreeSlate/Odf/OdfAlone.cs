using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// Files that hold one object and nothing around it: a chart (.odc), a picture (.odi), a formula (.odf). They are taken out of the
/// drawing or the text that shows the object alone; what makes one of such a file on reading is <see cref="OdfDocument.Shown"/>.
/// </summary>
static class OdfAlone
{
    /// <summary>The object a document shows, as a file by itself.</summary>
    /// <param name="document">The document in OpenDocument, not encrypted.</param>
    /// <exception cref="NotSupportedException">The document holds something else, too, or no such object at all.</exception>
    public static byte[] Of(byte[] document, OdfKind kind, bool template, string? password)
    {
        using var package = OdfPackage.Open(document);
        var content = OdfPackage.Xml(package.Read("content.xml")).Root!;
        var body = content.Element(OdfNs.Office + "body")!.Elements().First();
        // What is said beside the page or stands outside of what is seen is no part of it.
        body.Descendants().Where(e => e.Name == OdfNs.Presentation + "notes" || e.Name == OdfNs.Office + "forms" || e.Name == OdfNs.Office + "event-listeners" || e.Name == OdfNs.Text + "sequence-decls"
            || e.Name == OdfNs.Svg + "title" || e.Name == OdfNs.Svg + "desc" || (string?)e.Attribute(OdfNs.Presentation + "placeholder") == "true").ToList().ForEach(e => e.Remove());
        var frames = body.Descendants(OdfNs.Draw + "frame").Where(f => !f.Ancestors(OdfNs.Draw + "frame").Any()).ToList();
        var words = body.DescendantNodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value) && !t.Ancestors(OdfNs.Draw + "frame").Any());
        var others = body.Descendants().Any(e => (e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is not ("frame" or "page" or "a" or "g") || e.Name == OdfNs.Table + "table") && !e.Ancestors(OdfNs.Draw + "frame").Any());
        NotSupportedException Refused() => new(kind switch
        {
            OdfKind.Chart => "A chart of OpenDocument (.odc) holds one chart and nothing else: only a document whose one slide or page shows a chart alone is saved as one.",
            OdfKind.Image => "A picture of OpenDocument (.odi) holds one picture and nothing else: only a document whose one slide or page shows a picture alone is saved as one.",
            _ => "A formula of OpenDocument (.odf) holds one formula and nothing else: only a document that holds a formula alone is saved as one.",
        });
        if (frames is not [var frame] || words || others || body.Elements(OdfNs.Draw + "page").Count() > 1)
            throw Refused();
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument." + (kind == OdfKind.Chart ? "chart" : kind == OdfKind.Image ? "image" : "formula") + (template ? "-template" : ""));
        void Meta()
        {
            // What the document says of itself is said of its object.
            if (package.TryRead("meta.xml") is not { } bytes)
                return;
            var meta = OdfPackage.Xml(bytes).Root!;
            meta.Descendants(OdfNs.Meta + "document-statistic").Remove();
            writer.Add("meta.xml", meta);
        }
        if (kind == OdfKind.Image)
        {
            if (frame.Elements(OdfNs.Draw + "image").ToList() is not { Count: > 0 } images || frame.Elements(OdfNs.Draw + "object").Any() || frame.Elements(OdfNs.Draw + "object-ole").Any() || frame.Elements(OdfNs.Draw + "plugin").Any())
                throw Refused();
            var own = new XElement(frame);
            // It lies on nothing but itself.
            foreach (var name in new[] { OdfNs.Svg + "x", OdfNs.Svg + "y", OdfNs.Draw + "transform", OdfNs.Draw + "layer", OdfNs.Draw + "z-index", OdfNs.Text + "anchor-type", OdfNs.Text + "anchor-page-number", OdfNs.Presentation + "style-name", OdfNs.Presentation + "class" })
                own.SetAttributeValue(name, null);
            var styles = content.Element(OdfNs.Office + "automatic-styles");
            var named = own.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName.EndsWith("style-name", StringComparison.Ordinal)).Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
            // The frame's look is said within the file: there are no styles of a presentation it could lean on.
            var looks = styles?.Elements().Where(s => (string?)s.Attribute(OdfNs.Style + "name") is { } name && named.Contains(name)).Select(s => new XElement(s)).ToList() ?? [];
            foreach (var look in looks)
                look.SetAttributeValue(OdfNs.Style + "parent-style-name", null);
            writer.Add("content.xml", OdfOutput.Root("document-content", looks.Count > 0 ? new XElement(OdfNs.Office + "automatic-styles", looks) : null, new XElement(OdfNs.Office + "body", new XElement(OdfNs.Office + "image", own))));
            foreach (var name in images.Select(i => (string?)i.Attribute(OdfNs.XLink + "href")).OfType<string>().Select(h => h.StartsWith("./", StringComparison.Ordinal) ? h[2..] : h).Where(package.Exists).Distinct(StringComparer.Ordinal).ToList())
                writer.Add(name, package.TypeOf(name), package.Read(name));
            Meta();
            return writer.ToArray(password);
        }
        if (frame.Element(OdfNs.Draw + "object") is not { } held || ((string?)held.Attribute(OdfNs.XLink + "href"))?.TrimStart('.', '/').TrimEnd('/') is not { Length: > 0 } place
            || OdfPackage.KindOf(package.TypeOf(place + "/")) != kind)
            throw Refused();
        foreach (var name in package.Names.Where(n => n.StartsWith(place + "/", StringComparison.Ordinal) && !n.EndsWith('/')).ToList())
        {
            if (name[(place.Length + 1)..] is not "meta.xml" and var own)
                writer.Add(own, package.TypeOf(name), package.Read(name));
        }
        foreach (var folder in package.Folders.Where(f => f.Length > place.Length + 1 && f.StartsWith(place + "/", StringComparison.Ordinal)).ToList())
            writer.Folder(folder[(place.Length + 1)..], package.TypeOf(folder));
        Meta();
        return writer.ToArray(password);
    }
}
