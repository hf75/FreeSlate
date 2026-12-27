using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>A document of OpenDocument as one XML file: the parts of its package in one root, its pictures and objects within what shows them.</summary>
static class OdfFlat
{
    /// <summary>The flat document of a package.</summary>
    public static byte[] Write(byte[] file)
    {
        using var package = OdfPackage.Open(file);
        return OdfPackageWriter.Bytes(Document(package, ""));
    }

    static XElement Document(OdfPackage package, string folder)
    {
        XElement? Part(string name) => package.TryRead(folder + name) is { Length: > 0 } bytes ? OdfPackage.Xml(bytes).Root : null;
        var (content, styles, meta, settings) = (Part("content.xml")!, Part("styles.xml"), Part("meta.xml"), Part("settings.xml"));
        // An object that is no document of its own kind, as a formula, is its content alone.
        if (content.Name != OdfNs.Office + "document-content")
            return Filled(content, package, folder);
        IEnumerable<XElement> Held(string name) => (styles?.Element(OdfNs.Office + name)?.Elements() ?? []).Concat(content.Element(OdfNs.Office + name)?.Elements() ?? []);
        XElement? Whole(string name, IEnumerable<XElement> held) => held.ToList() is { Count: > 0 } all ? new XElement(OdfNs.Office + name, all) : null;
        var root = new XElement(OdfNs.Office + "document");
        foreach (var part in new[] { content, styles, meta, settings })
        {
            foreach (var prefix in part?.Attributes().Where(a => a.IsNamespaceDeclaration) ?? [])
            {
                if (root.Attribute(prefix.Name) == null)
                    root.Add(new XAttribute(prefix));
            }
        }
        root.SetAttributeValue(OdfNs.Office + "version", (string?)content.Attribute(OdfNs.Office + "version") ?? OdfPackageWriter.Version);
        root.SetAttributeValue(OdfNs.Office + "mimetype", folder.Length == 0 ? package.MediaType : package.TypeOf(folder));
        root.Add(meta?.Elements(), settings?.Elements(), content.Element(OdfNs.Office + "scripts"),
            Whole("font-face-decls", Held("font-face-decls").DistinctBy(f => (string?)f.Attribute(OdfNs.Style + "name"))), Whole("styles", styles?.Element(OdfNs.Office + "styles")?.Elements() ?? []),
            Whole("automatic-styles", Held("automatic-styles")), styles?.Element(OdfNs.Office + "master-styles"), content.Element(OdfNs.Office + "body"));
        return Filled(root, package, folder);
    }

    /// <summary>What an element names of the package, written within it.</summary>
    static XElement Filled(XElement root, OdfPackage package, string folder)
    {
        foreach (var element in root.Descendants().Where(e => e.Attribute(OdfNs.XLink + "href") != null).ToList())
        {
            var href = element.Attribute(OdfNs.XLink + "href")!;
            if (href.Value.StartsWith('#') || href.Value.Contains(':', StringComparison.Ordinal))
                continue;
            var name = folder + (href.Value.StartsWith("./", StringComparison.Ordinal) ? href.Value[2..] : href.Value);
            var within = package.Exists(name.TrimEnd('/') + "/content.xml");
            if (!within && !package.Exists(name))
                continue;
            element.Attributes().Where(a => a.Name.Namespace == OdfNs.XLink).Remove();
            element.AddFirst(within ? Document(package, name.TrimEnd('/') + "/") : new XElement(OdfNs.Office + "binary-data", Convert.ToBase64String(package.Read(name))));
        }
        return root;
    }
}
