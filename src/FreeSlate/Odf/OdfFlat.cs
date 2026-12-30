using System.Globalization;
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

    /// <summary>Bytes written in base 64, also without the signs that fill up their end, as LibreOffice reads them; null for something else.</summary>
    internal static byte[]? Decoded(string text)
    {
        try
        {
            var signs = text.Count(c => !char.IsWhiteSpace(c));
            return Convert.FromBase64String(signs % 4 == 0 ? text : text + new string('=', 4 - signs % 4));
        }
        catch (FormatException)
        {
            return null;
        }
    }

    static XElement Document(OdfPackage package, string folder)
    {
        XElement? Part(string name) => package.TryRead(folder + name) is { Length: > 0 } bytes ? OdfPackage.Xml(bytes).Root : null;
        var (content, styles, meta, settings) = (Part("content.xml")!, Part("styles.xml"), Part("meta.xml"), Part("settings.xml"));
        // An object that is no document of its own kind, as a formula, is its content alone.
        if (content.Name != OdfNs.Office + "document-content")
            return Filled(content, package, folder);
        Apart(styles, content);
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
            Whole("automatic-styles", Held("automatic-styles").DistinctBy(s => (s.Name, (string?)s.Attribute(OdfNs.Style + "family"), (string?)s.Attribute(OdfNs.Style + "name")))), styles?.Element(OdfNs.Office + "master-styles"), content.Element(OdfNs.Office + "body"));
        return Filled(root, package, folder);
    }

    /// <summary>
    /// In one file the automatic styles of the pages and those of the text stand together: where both have one of a name that says
    /// something else, that of the pages gets another name.
    /// </summary>
    static void Apart(XElement? styles, XElement content)
    {
        static (XName, string?, string?) Key(XElement e) => (e.Name, (string?)e.Attribute(OdfNs.Style + "family"), (string?)e.Attribute(OdfNs.Style + "name"));
        var automatic = OdfNs.Office + "automatic-styles";
        if (styles?.Element(automatic) is not { } pages || content.Element(automatic) is not { } texts)
            return;
        var known = texts.Elements().GroupBy(Key).ToDictionary(g => g.Key, g => g.First());
        var names = texts.Elements().Concat(pages.Elements()).Select(e => (string?)e.Attribute(OdfNs.Style + "name") ?? "").ToHashSet(StringComparer.Ordinal);
        var others = new Dictionary<(string Kind, string Family, string Name), string>();
        foreach (var style in pages.Elements())
        {
            if (Key(style) is var (kind, family, name) && name != null && known.TryGetValue(Key(style), out var same) && !XNode.DeepEquals(style, same))
            {
                var free = "M" + name;
                while (!names.Add(free))
                    free = "M" + free;
                others[(OdfMerge.KindOf(style) ?? "", family ?? "", name)] = free;
                style.SetAttributeValue(OdfNs.Style + "name", free);
            }
        }
        if (others.Count == 0)
            return;
        foreach (var element in pages.Descendants().Concat(styles.Element(OdfNs.Office + "master-styles")?.Descendants() ?? []))
        {
            foreach (var attribute in element.Attributes())
            {
                if (OdfMerge.Reference(element, attribute.Name) is var (kind, family) && others.TryGetValue((kind + family, kind == OdfMerge.Look ? family : "", attribute.Value), out var name))
                    attribute.Value = name;
            }
        }
    }

    /// <summary>The package of a flat document, for what goes by a document's parts: the way back of <see cref="Write"/>.</summary>
    public static byte[] Package(byte[] flat)
    {
        XElement? root;
        try
        {
            root = OdfPackage.Xml(flat).Root;
        }
        catch (System.Xml.XmlException e)
        {
            throw new InvalidDataException("The OpenDocument file's markup cannot be read: " + e.Message, e);
        }
        if (root?.Name != OdfNs.Office + "document")
            throw new InvalidDataException("The file is no OpenDocument file: it holds no document.");
        Inward(root);
        static string Named(XElement document) => OdfPackageWriter.For((string?)document.Attribute(OdfNs.Office + "version"));
        var writer = new OdfPackageWriter((string?)root.Attribute(OdfNs.Office + "mimetype") ?? "") { Named = Named(root) };
        var (pictures, objects) = (0, 0);
        Apart(root, "");
        return writer.ToArray();

        void Apart(XElement document, string folder)
        {
            // The objects first: what is in them is theirs.
            foreach (var shown in document.Descendants().Where(e => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is "object" or "object-ole" or "image" or "plugin" or "fill-image").ToList())
            {
                // One within an object is in its document already, and gone from this one.
                if (!shown.Ancestors().Contains(document) || shown.Elements().FirstOrDefault(e => e.Name.Namespace != OdfNs.Text && e.Name.Namespace != OdfNs.Svg && e.Name.Namespace != OdfNs.Loext) is not { } held)
                    continue;
                if (held.Name == OdfNs.Office + "binary-data")
                {
                    if (Decoded(held.Value) is not { } bytes)
                        continue;
                    var name = $"{(shown.Name.LocalName == "object-ole" ? "Ole" : "Pictures")}/{(++pictures).ToString(CultureInfo.InvariantCulture)}";
                    held.Remove();
                    writer.Add(folder + name, "", bytes);
                    shown.SetAttributeValue(OdfNs.XLink + "href", name);
                }
                else if (shown.Name.LocalName == "object")
                {
                    var name = "Object " + (++objects).ToString(CultureInfo.InvariantCulture);
                    held.Remove();
                    writer.Folder(folder + name + "/", (string?)held.Attribute(OdfNs.Office + "mimetype") ?? "application/vnd.oasis.opendocument.formula", Named(held));
                    if (held.Name == OdfNs.Office + "document")
                        Apart(held, folder + name + "/");
                    else
                        writer.Add(folder + name + "/content.xml", held);
                    shown.SetAttributeValue(OdfNs.XLink + "href", "./" + name);
                }
            }
            XElement Part(string name, params string[] of)
            {
                var part = new XElement(OdfNs.Office + name, document.Attributes().Where(a => a.IsNamespaceDeclaration || a.Name == OdfNs.Office + "version"));
                part.Add(document.Elements().Where(e => e.Name.Namespace == OdfNs.Office && of.Contains(e.Name.LocalName)).Select(e => new XElement(e)));
                return part;
            }
            writer.Add(folder + "content.xml", Part("document-content", "scripts", "font-face-decls", "automatic-styles", "body"));
            writer.Add(folder + "styles.xml", Part("document-styles", "font-face-decls", "styles", "automatic-styles", "master-styles"));
            if (document.Element(OdfNs.Office + "meta") != null)
                writer.Add(folder + "meta.xml", Part("document-meta", "meta"));
            if (document.Element(OdfNs.Office + "settings") != null)
                writer.Add(folder + "settings.xml", Part("document-settings", "settings"));
        }
    }

    /// <summary>
    /// Has the relative addresses in a flat document count from within a package, as all that read them take them: there one step up leads out of the package,
    /// and another one out of each object. In a flat document they count from the file itself, also in the objects within it.
    /// </summary>
    public static XElement Inward(XElement root)
    {
        foreach (var element in root.Descendants())
        {
            if (element.Attribute(OdfNs.XLink + "href") is { } href && Relative(href.Value))
                href.Value = string.Concat(Enumerable.Repeat("../", element.Ancestors(OdfNs.Office + "document").Count())) + href.Value;
        }
        return root;
    }

    /// <summary>Whether an address leads to another file from where this one lies: no scheme, no root, no place, nothing of the package.</summary>
    static bool Relative(string href) => href.Length > 0 && href[0] is not ('#' or '/') && href is not ("." or "..") && !href.StartsWith("./", StringComparison.Ordinal)
        && !href.AsSpan(0, href.IndexOf('/') is >= 0 and var end ? end : href.Length).Contains(':');

    /// <summary>Whether an element may have what it names within it.</summary>
    static bool Holding(XElement e) => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is "image" or "object-ole" or "fill-image" || e.Name == OdfNs.Style + "background-image" || e.Name == OdfNs.Text + "list-level-style-image";

    /// <summary>What an element names of the package, written within it.</summary>
    static XElement Filled(XElement root, OdfPackage package, string folder)
    {
        foreach (var element in root.Descendants().Where(e => e.Attribute(OdfNs.XLink + "href") != null).ToList())
        {
            var href = element.Attribute(OdfNs.XLink + "href")!;
            if (href.Value.StartsWith('#') || href.Value.Contains(':', StringComparison.Ordinal))
                continue;
            var name = folder + (href.Value.StartsWith("./", StringComparison.Ordinal) ? href.Value[2..] : href.Value);
            // An object may name itself, or what it stands in.
            if (folder.StartsWith(name.TrimEnd('/') + "/", StringComparison.Ordinal) || name == folder)
                continue;
            var within = element.Name.Namespace == OdfNs.Draw && element.Name.LocalName is "object" or "object-ole" && package.Exists(name.TrimEnd('/') + "/content.xml");
            if (!within && (!package.Exists(name) || !Holding(element)))
            {
                var steps = string.Concat(Enumerable.Repeat("../", folder.Count(c => c == '/') + 1));
                if (href.Value.StartsWith(steps, StringComparison.Ordinal) && Relative(href.Value))
                    href.Value = href.Value[steps.Length..];
                continue;
            }
            element.Attributes().Where(a => a.Name.Namespace == OdfNs.XLink).Remove();
            element.AddFirst(within ? Document(package, name.TrimEnd('/') + "/") : new XElement(OdfNs.Office + "binary-data", Convert.ToBase64String(package.Read(name))));
        }
        return root;
    }
}
